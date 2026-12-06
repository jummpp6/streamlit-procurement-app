"""อ่าน/เขียนข้อมูลร้านค้า, รายชื่อครู และ "ข้อมูลงานล่าสุด" (ไฟล์ Excel + JSON)"""
import datetime
import json
import os

import pandas as pd
import streamlit as st

from excel_data import (  # noqa: F401  (ส่งต่อให้โมดูลอื่นใช้)
    SHOP_COLUMNS, SHOPS_SHEET, clean_text_val, has_sheet, parse_teachers, parse_teachers_values, read_shops,
    shops_from_values, shops_to_values, teacher_values, write_teachers_sheet,
)
import storage

SHOPS_FILE = "shops.xlsx"
TEACHERS_FILE = "teachers.xlsx"
APP_DATA_DIR = "app_data"


# ------------------------------------------------------------------ ร้านค้า
def _try_save(df):
    try:
        df.to_excel(SHOPS_FILE, index=False)
    except Exception:
        pass


def load_shops_data():
    """DataFrame คอลัมน์ shop_name, address, phone, tax_id

    ลำดับการหาข้อมูล: shops.xlsx -> ชีต "Shops" ในไฟล์ teachers.xlsx (คัดลอกไปเป็น shops.xlsx ครั้งแรก
    หลังจากนั้นใช้ shops.xlsx เป็นหลัก ไม่แก้ไฟล์ teachers.xlsx) -> สร้างไฟล์ตัวอย่าง"""
    if storage.sheets_enabled():
        try:
            return shops_from_values(storage.read_values(storage.SHEET_SHOPS))
        except Exception as exc:
            st.error(f"อ่านชีต Shops จาก Google Sheets ไม่ได้: {exc}")
            return pd.DataFrame(columns=SHOP_COLUMNS)
    if os.path.exists(SHOPS_FILE):
        df, converted = read_shops(SHOPS_FILE)
        if converted:
            _try_save(df)
        return df
    if os.path.exists(TEACHERS_FILE) and has_sheet(TEACHERS_FILE, SHOPS_SHEET):
        sheet = next(n for n in pd.ExcelFile(TEACHERS_FILE).sheet_names if n.strip().lower() == SHOPS_SHEET.lower())
        df, _ = read_shops(TEACHERS_FILE, sheet)
        _try_save(df)
        return df
    df = pd.DataFrame(
        [{
            "shop_name": "บริษัท มานิตวิทยา จำกัด",
            "address": "76,77,78-79 ซอยศรีสุริโยทัย 1 ต.ทะเลชุบศร อ.เมือง จ.ลพบุรี 15000",
            "phone": "0817000767",
            "tax_id": "0165533000070",
        }]
    )
    _try_save(df)
    return df


def save_shops_data(df):
    if storage.sheets_enabled():
        try:
            storage.write_values(storage.SHEET_SHOPS, shops_to_values(df))
            return True
        except Exception as exc:
            st.error(f"⚠️ บันทึกร้านค้าลง Google Sheets ไม่สำเร็จ: {exc}")
            return False
    try:
        df.to_excel(SHOPS_FILE, index=False)
        return True
    except PermissionError:
        st.error("⚠️ บันทึกไม่ได้ เพราะไฟล์ 'shops.xlsx' เปิดค้างอยู่ใน Excel — ปิดไฟล์แล้วลองใหม่")
        return False


def upsert_shop(name, address, phone, tax_id):
    """เพิ่มร้านใหม่ หรืออัปเดตร้านเดิม (ชื่อตรงกัน) แล้วบันทึกลงไฟล์"""
    name = clean_text_val(name)
    row = {"shop_name": name, "address": (address or "").strip(),
           "phone": clean_text_val(phone), "tax_id": clean_text_val(tax_id)}
    df = load_shops_data()
    hit = df.index[df["shop_name"] == name]
    if len(hit):
        for col in ("address", "phone", "tax_id"):
            df.loc[hit[0], col] = row[col]
    else:
        df = pd.concat([df, pd.DataFrame([row])], ignore_index=True)
    return save_shops_data(df)


def shop_names(df):
    return [s for s in df["shop_name"].astype(str).str.strip().unique() if s and s.lower() not in ("nan", "none")]


def shop_details(df, name):
    """-> (ที่อยู่, เบอร์โทร, เลขภาษี) ของร้านที่ชื่อ name ไม่พบให้ว่างทั้งหมด"""
    if df.empty or not name:
        return "", "", ""
    hit = df[df["shop_name"].astype(str).str.strip() == str(name).strip()]
    if hit.empty:
        return "", "", ""
    r = hit.iloc[0]
    return clean_text_val(r["address"]), clean_text_val(r["phone"]), clean_text_val(r["tax_id"])


# ------------------------------------------------------------------ รายชื่อครู
@st.cache_data(show_spinner=False)
def _load_teachers_cached(path, mtime):
    try:
        opts, acad = parse_teachers(path)
        return opts, acad, ""
    except Exception as exc:  # ไฟล์เสีย/เปิดไม่ได้
        return [""], {}, f"อ่านไฟล์ {path} ไม่ได้: {exc}"


def load_teacher_data(path=TEACHERS_FILE):
    """-> (รายชื่อ ['', ...], {ชื่อ: วิทยฐานะ}) ใช้ร่วมทั้งกรรมการและผู้รับพัสดุ"""
    if storage.sheets_enabled():
        try:
            return parse_teachers_values(storage.read_values(storage.SHEET_TEACHERS))
        except Exception as exc:
            st.warning(f"⚠️ อ่านชีต Teachers จาก Google Sheets ไม่ได้: {exc}")
            return [""], {}
    if not os.path.exists(path):
        return [""], {}
    options, acad, err = _load_teachers_cached(path, os.path.getmtime(path))
    if err:
        st.warning(f"⚠️ {err}")
    return options, acad


def save_teachers_rows(rows):
    """เขียนรายชื่อครู [(ชื่อ, วิทยฐานะ)] ลง Google Sheets (ชีต Teachers) หรือไฟล์ teachers.xlsx"""
    if storage.sheets_enabled():
        storage.write_values(storage.SHEET_TEACHERS, teacher_values(rows))
    else:
        write_teachers_sheet(TEACHERS_FILE, rows)


def _backup_local(path):
    """สำรองไฟล์ในเครื่องไว้ app_data/backups (เก็บล่าสุด 10 ไฟล์)"""
    if not os.path.exists(path):
        return None
    import shutil
    folder = os.path.join(APP_DATA_DIR, "backups")
    os.makedirs(folder, exist_ok=True)
    base = os.path.splitext(os.path.basename(path))[0]
    dest = os.path.join(folder, f"{base}_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
    shutil.copy2(path, dest)
    for name in sorted(f for f in os.listdir(folder) if f.startswith(base + "_"))[:-10]:
        try:
            os.remove(os.path.join(folder, name))
        except OSError:
            pass
    return dest


def backup_teachers():
    return storage.backup_worksheet(storage.SHEET_TEACHERS) if storage.sheets_enabled() else _backup_local(TEACHERS_FILE)


def backup_shops():
    return storage.backup_worksheet(storage.SHEET_SHOPS) if storage.sheets_enabled() else _backup_local(SHOPS_FILE)


# ------------------------------------------------------------------ ข้อมูลงานล่าสุด
# ใช้ Google Sheets (โฮสต์ให้หลายคนใช้) -> เก็บในหน่วยความจำของเซสชันเท่านั้น คนละเบราว์เซอร์ไม่เห็นกัน
# ใช้ไฟล์ในเครื่อง (รันคนเดียว) -> เก็บเป็นไฟล์ JSON ใน app_data/ จำข้ามการเปิดปิดโปรแกรมได้
_JOB_SPECIFIC = {"parcel_no", "doc_no", "doc_save", "submit_no"}  # เลขที่เอกสารไม่คัดลอกข้ามงาน
_NOT_FIELDS = ("btn_", "reset_btn", "submit_btn", "load_btn", "items_", "result", "scan_")


def _job_path(mode_key):
    return os.path.join(APP_DATA_DIR, f"last_job_{mode_key}.json")


def _session_jobs():
    return st.session_state.setdefault("_last_job_store", {})


def last_job_exists(mode_key):
    if storage.sheets_enabled():
        return mode_key in _session_jobs()
    return os.path.exists(_job_path(mode_key))


def load_last_job(mode_key):
    if storage.sheets_enabled():
        return dict(_session_jobs().get(mode_key, {}))
    try:
        with open(_job_path(mode_key), encoding="utf-8") as fh:
            return json.load(fh).get("values", {})
    except Exception:
        return {}


def _collect_job_values(mode_key, session_state):
    prefix = f"{mode_key}_"
    values = {}
    for k, v in session_state.items():
        if not isinstance(k, str) or not k.startswith(prefix) or k.startswith(f"{mode_key}__"):
            continue
        name = k[len(prefix):]
        if name in _JOB_SPECIFIC or name.startswith(_NOT_FIELDS):
            continue
        if isinstance(v, (str, int, float, bool)):
            values[k] = v
    return values


def save_last_job(mode_key, session_state):
    values = _collect_job_values(mode_key, session_state)
    if storage.sheets_enabled():
        _session_jobs()[mode_key] = values
        return True
    try:
        os.makedirs(APP_DATA_DIR, exist_ok=True)
        tmp = _job_path(mode_key) + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump({"saved_at": datetime.datetime.now().isoformat(timespec="seconds"), "values": values},
                      fh, ensure_ascii=False, indent=1)
        os.replace(tmp, _job_path(mode_key))
        return True
    except Exception:
        return False
