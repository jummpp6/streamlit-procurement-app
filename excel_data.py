"""อ่านไฟล์ Excel รายชื่อครู / ร้านค้า (ฟังก์ชันล้วน ไม่ใช้ Streamlit จึงทดสอบได้ง่าย)

รองรับรูปแบบรายชื่อครู 3 แบบ (ตรวจจากหัวตารางอัตโนมัติ):
  1. ชื่อ-สกุลรวมคอลัมน์เดียว:  ลำดับที่ | ชื่อ - สกุล | วิทยฐานะ        (ไฟล์ปัจจุบัน ชีต Teachers)
  2. แยกคอลัมน์:                 ลำดับ | ชื่อ | นามสกุล | วิทยฐานะ
  3. ไม่มีหัวตาราง (แบบเดิม):    คอลัมน์ที่ 2 = ชื่อ, 3 = นามสกุล, 4 = วิทยฐานะ
"""
import io
import os
import re

import pandas as pd

SHOP_COLUMNS = ["shop_name", "address", "phone", "tax_id"]
SHOPS_SHEET = "Shops"
TEACHERS_SHEET = "Teachers"
SKIP_TEACHER_SHEETS = {"สรุป", "สรุปคศ.", "Sheet1", "คำอธิบาย", "วิธีใช้"}
_HEADER_PREFIXES = ("ข้อมูล", "ลำดับ", "ชื่อ")
_EMPTY = ("", "nan", "None")


def clean_text_val(val):
    """ตัด .0 ท้ายตัวเลขที่ Excel แปลงให้ และคืน '' เมื่อว่าง"""
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    return s[:-2] if s.endswith(".0") else s


def fix_tax_id(value):
    """เลขผู้เสียภาษีมี 13 หลัก ถ้าเหลือ 12 หลัก (Excel ตัดเลข 0 นำหน้า) ให้เติม 0 กลับ"""
    v = clean_text_val(value)
    return "0" + v if v.isdigit() and len(v) == 12 else v


# ------------------------------------------------------------------ รายชื่อครู
def _cell(row, idx):
    if idx is None or idx >= len(row):
        return ""
    val = row[idx]
    return "" if pd.isna(val) else str(val).strip()


def _detect_layout(raw):
    """-> dict(header_row, name_col, last_col, acad_col) ; ไม่พบหัวตาราง -> แบบเดิมตามตำแหน่งคอลัมน์"""
    for i in range(min(len(raw), 6)):
        cells = [("" if pd.isna(x) else re.sub(r"\s+", "", str(x))) for x in raw.iloc[i].tolist()]
        name_col = last_col = None
        for j, c in enumerate(cells):
            if "ชื่อ" in c and "สกุล" in c:
                name_col = j
            elif c == "ชื่อ":
                name_col = j
            elif "สกุล" in c and "ชื่อ" not in c:
                last_col = j
        if name_col is None:
            continue
        acad_col = next((j for j, c in enumerate(cells) if "วิทยฐานะ" in c), None)
        if acad_col is None:
            acad_col = (last_col if last_col is not None else name_col) + 1
        return dict(header_row=i, name_col=name_col, last_col=last_col, acad_col=acad_col)
    return dict(header_row=0, name_col=1, last_col=2, acad_col=3)


def _teacher_sheets(xls):
    """ชีตที่ใช้อ่านรายชื่อครู: ถ้ามีชีตชื่อ Teachers ใช้ชีตนั้นชีตเดียว
    ไม่มีก็อ่านทุกชีตแบบเดิม (ยกเว้นชีตสรุป/คำอธิบาย/ร้านค้า)"""
    for n in xls.sheet_names:
        if n.strip().lower() == TEACHERS_SHEET.lower():
            return [n]
    return [n for n in xls.sheet_names
            if n not in SKIP_TEACHER_SHEETS and n.strip().lower() != SHOPS_SHEET.lower()]


def _parse_raw_teachers(raw, options, acad_by_name):
    """อ่านรายชื่อจากตารางดิบ 1 ชีต (DataFrame header=None) เพิ่มเข้า options / acad_by_name"""
    lay = _detect_layout(raw)
    for k in range(lay["header_row"] + 1, len(raw)):
        row = raw.iloc[k].tolist()
        first = _cell(row, lay["name_col"])
        if lay["last_col"] is not None:
            last = _cell(row, lay["last_col"])
            full = f"{first} {last}".strip() if (first and last) else ""
        else:
            full = first
        if full in _EMPTY or any(first.startswith(p) for p in _HEADER_PREFIXES):
            continue
        acad = _cell(row, lay["acad_col"])
        if acad in _EMPTY:
            acad = ""
        if full not in acad_by_name:
            options.append(full)
            acad_by_name[full] = acad


def parse_teachers(path):
    """-> (['', ชื่อ1, ชื่อ2, ...], {ชื่อ: วิทยฐานะ})  path เป็นชื่อไฟล์หรือ BytesIO ก็ได้"""
    options, acad_by_name = [""], {}
    xls = pd.ExcelFile(path)
    for sheet in _teacher_sheets(xls):
        _parse_raw_teachers(xls.parse(sheet, header=None), options, acad_by_name)
    return options, acad_by_name


def parse_teachers_values(values):
    """รายชื่อครูจากค่าในชีต Google Sheets (list ของแถว, แถวแรกเป็นหัวตาราง) -> (options, {ชื่อ: วิทยฐานะ})"""
    options, acad_by_name = [""], {}
    if values:
        width = max(len(r) for r in values)
        _parse_raw_teachers(pd.DataFrame([list(r) + [""] * (width - len(r)) for r in values]), options, acad_by_name)
    return options, acad_by_name


TEACHER_HEADER = ["ลำดับที่", "ชื่อ  -  สกุล", "วิทยฐานะ"]


def teacher_values(rows):
    """[(ชื่อ, วิทยฐานะ)] -> ค่าสำหรับเขียนลงชีต Teachers (มีหัวตาราง)"""
    return [list(TEACHER_HEADER)] + [[i, name, acad] for i, (name, acad) in enumerate(rows, 1)]


def shops_from_values(values):
    """ร้านค้าจากค่าในชีต Shops (แถวแรกเป็นหัวตาราง shop_name, address, phone, tax_id) -> DataFrame ที่จัดระเบียบแล้ว"""
    if not values or len(values) < 2:
        return pd.DataFrame(columns=SHOP_COLUMNS)
    header = [str(c).strip() for c in values[0]]
    rows = [list(r) + [""] * (len(header) - len(r)) for r in values[1:]]
    return normalize_shops(pd.DataFrame([r[:len(header)] for r in rows], columns=header))


def shops_to_values(df):
    """DataFrame ร้านค้า -> ค่าสำหรับเขียนลงชีต Shops (มีหัวตาราง)"""
    clean = normalize_shops(df)
    return [list(SHOP_COLUMNS)] + clean[SHOP_COLUMNS].values.tolist()


def teacher_rows(options, acad_by_name):
    """-> [(ชื่อ, วิทยฐานะ), ...] เรียงตามลำดับในไฟล์"""
    return [(n, acad_by_name.get(n, "")) for n in options if n]


def diff_teachers(old_rows, new_rows):
    old, new = dict(old_rows), dict(new_rows)
    added = [n for n in new if n not in old]
    changed = [(n, old[n], new[n]) for n in new if n in old and old[n] != new[n]]
    removed = [n for n in old if n not in new]
    return {"added": added, "changed": changed, "removed": removed,
            "same": len(new) - len(added) - len(changed)}


def merge_teachers(old_rows, new_rows, mode="replace"):
    """mode='replace' ใช้รายชื่อใหม่ทั้งหมด / 'merge' รวมกับเดิม (เพิ่มคนใหม่, อัปเดตวิทยฐานะ, ไม่ลบใคร)"""
    if mode == "replace":
        return list(new_rows)
    merged = dict(old_rows)
    for name, acad in new_rows:
        merged[name] = acad or merged.get(name, "")
    return list(merged.items())


def write_teachers_sheet(path, rows):
    """เขียนรายชื่อลงชีต Teachers ของไฟล์ path โดยคงชีตอื่น (เช่น Shops) ไว้เหมือนเดิม
    ไม่มีไฟล์ก็สร้างใหม่  เขียนไฟล์ชั่วคราวก่อนแล้วค่อยสลับ กันไฟล์เสียถ้าขัดข้องกลางทาง"""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    if os.path.exists(path):
        wb = openpyxl.load_workbook(path)
    else:
        wb = openpyxl.Workbook()
        wb.active.title = "__tmp__"
    idx = None
    for i, name in enumerate(list(wb.sheetnames)):
        if name.strip().lower() == TEACHERS_SHEET.lower():
            idx = i
            wb.remove(wb[name])
            break
    ws = wb.create_sheet(TEACHERS_SHEET, idx if idx is not None else 0)
    if "__tmp__" in wb.sheetnames:
        wb.remove(wb["__tmp__"])
    _fill_teachers_sheet(ws, rows, Font, PatternFill, Alignment)
    tmp = path + ".tmp"
    wb.save(tmp)
    os.replace(tmp, path)


def _fill_teachers_sheet(ws, rows, Font, PatternFill, Alignment):
    ws.append(["ลำดับที่", "ชื่อ  -  สกุล", "วิทยฐานะ"])
    for i, (name, acad) in enumerate(rows, 1):
        ws.append([i, name, acad])
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DCE6F5")
        cell.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 42
    ws.freeze_panes = "A2"


def make_template_bytes():
    """ไฟล์แม่แบบสำหรับดาวน์โหลด: ชีต Teachers + Shops (ไม่บังคับ) + คำอธิบาย"""
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = TEACHERS_SHEET
    _fill_teachers_sheet(ws, [("นายตัวอย่าง  ใจดี", "ผู้อำนวยการเชี่ยวชาญ คศ.4"),
                              ("นางสาวตัวอย่าง  รักงาน", "ครูชำนาญการพิเศษ คศ.3"),
                              ("นายสมมติ  ทำดี", "ครู คศ.1"),
                              ("นางสาวไม่มี  วิทยฐานะ", "")], Font, PatternFill, Alignment)
    sh = wb.create_sheet(SHOPS_SHEET)
    sh.append(SHOP_COLUMNS)
    sh.append(["บริษัท ตัวอย่าง จำกัด", "1 ถนนตัวอย่าง ต.ตัวอย่าง อ.เมือง จ.ลพบุรี 15000", "081-2345678", "0123456789012"])
    sh.append(["ร้านสมมติ", "2 ซอยสมมติ", "", "-"])
    for cell in sh[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DCE6F5")
    for col, w in zip("ABCD", (34, 60, 16, 18)):
        sh.column_dimensions[col].width = w
    ex = wb.create_sheet("คำอธิบาย")
    for line in (
        "วิธีจัดรูปแบบไฟล์ (ชีตนี้ระบบไม่อ่าน ลบทิ้งได้)",
        "",
        "1) ชีต Teachers (ต้องชื่อนี้) แถวแรกเป็นหัวตาราง คอลัมน์: ลำดับที่ | ชื่อ - สกุล | วิทยฐานะ",
        "   - ชื่อ-สกุลใส่ในช่องเดียว รวมคำนำหน้า เช่น  นายประสงค์  อุบลวัตร",
        "   - วิทยฐานะเว้นว่างได้",
        "   - ใช้ชื่อหัวคอลัมน์แยก ชื่อ / นามสกุล ก็ได้ ระบบตรวจจากหัวตารางเอง",
        "2) ชีต Shops (ไม่บังคับ) คอลัมน์: shop_name | address | phone | tax_id",
        "   - เลขผู้เสียภาษีให้ตั้งเป็นชนิด 'ข้อความ' เพื่อไม่ให้ Excel ตัดเลข 0 นำหน้า",
        "3) ไฟล์เดียวมีหลายชีตได้ ระบบหาชีตจากชื่อ ชีตอื่นไม่ถูกแตะต้อง",
    ):
        ex.append([line])
    ex.column_dimensions["A"].width = 100
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ------------------------------------------------------------------ ร้านค้า
def normalize_shops(df):
    """จัดระเบียบตารางร้านค้า: ตัดช่องว่าง, ที่อยู่หลายบรรทัด -> บรรทัดเดียว, เติม 0 หน้าเลขภาษี 12 หลัก"""
    df = df.copy()
    for col in SHOP_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df = df[SHOP_COLUMNS]
    for col in SHOP_COLUMNS:
        df[col] = df[col].apply(clean_text_val)
    df["address"] = df["address"].apply(lambda s: re.sub(r"\s*[\r\n]+\s*", " ", s))
    df["tax_id"] = df["tax_id"].apply(fix_tax_id)
    df = df[~df["shop_name"].isin(_EMPTY)].drop_duplicates("shop_name")
    return df.reset_index(drop=True)


def read_shops(path, sheet_name=0):
    """-> (DataFrame ร้านค้า, แปลงจากรูปแบบเก่าหรือไม่)  รองรับ 2 รูปแบบ:
    แบบคอลัมน์ shop_name/address/phone/tax_id  และแบบเก่าที่เบอร์โทร/เลขภาษีอยู่ในแถวถัดจากที่อยู่"""
    df = pd.read_excel(path, sheet_name=sheet_name, dtype=str)
    if "ชื่อร้านค้า" in df.columns or "shop_name" not in df.columns:
        col_name = "ชื่อร้านค้า" if "ชื่อร้านค้า" in df.columns else df.columns[0]
        col_addr = "ที่อยู่" if "ที่อยู่" in df.columns else df.columns[1]
        df["_shop"] = df[col_name].ffill()
        shops = []
        for shop, group in df.groupby("_shop", sort=False):
            if clean_text_val(shop) in _EMPTY:
                continue
            address = phone = tax_id = ""
            for val in group[col_addr].dropna():
                s = clean_text_val(val)
                if s.startswith("เบอร์โทร"):
                    phone = clean_text_val(s.replace("เบอร์โทร", "", 1))
                elif s.startswith("เลขประจำตัวผู้เสียภาษี"):
                    tax_id = clean_text_val(s.replace("เลขประจำตัวผู้เสียภาษี", "", 1))
                elif s not in ("nan", "None", "ที่อยู่", "") and not address:
                    address = s
            shops.append({"shop_name": clean_text_val(shop), "address": address, "phone": phone, "tax_id": tax_id})
        return normalize_shops(pd.DataFrame(shops, columns=SHOP_COLUMNS)), True
    return normalize_shops(df.dropna(subset=["shop_name"])), False


def has_sheet(path, sheet_name):
    try:
        names = pd.ExcelFile(path).sheet_names
    except Exception:
        return False
    return any(n.strip().lower() == sheet_name.lower() for n in names)


def merge_shops(old_df, new_df):
    """รวมร้านค้าจากไฟล์ใหม่เข้ากับเดิม: เพิ่มร้านใหม่, อัปเดตช่องที่ไฟล์ใหม่มีค่า, ไม่ลบร้านใดเลย
    -> (DataFrame รวม, จำนวนที่เพิ่ม, จำนวนที่แก้)"""
    merged = normalize_shops(old_df)
    added = updated = 0
    for row in normalize_shops(new_df).itertuples(index=False):
        hit = merged.index[merged["shop_name"] == row.shop_name]
        if len(hit):
            changed = False
            for col in ("address", "phone", "tax_id"):
                value = getattr(row, col)
                if value and merged.at[hit[0], col] != value:
                    merged.at[hit[0], col] = value
                    changed = True
            updated += int(changed)
        else:
            merged = pd.concat([merged, pd.DataFrame([row._asdict()])], ignore_index=True)
            added += 1
    return merged, added, updated
