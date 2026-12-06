"""พื้นที่เก็บข้อมูลกลาง (ร้านค้า/รายชื่อครู): เลือกอัตโนมัติ

- ตั้ง secrets ครบ (gcp_service_account + spreadsheet_id) -> ใช้ Google Sheets (ชีต "Shops" และ "Teachers")
  เหมาะกับการโฮสต์ให้หลายคนใช้ — ข้อมูลอยู่ที่เดียว ไม่หายเมื่อเซิร์ฟเวอร์รีสตาร์ต
- ไม่ได้ตั้ง -> ใช้ไฟล์ในเครื่อง (shops.xlsx / teachers.xlsx) เหมาะกับการรันคนเดียวในเครื่องตัวเอง

ค่าลับทั้งหมดอ่านผ่าน secret() เท่านั้น (st.secrets หรือตัวแปรสภาพแวดล้อม) ไม่มีค่าใดฝังในโค้ด
"""
import datetime
import hmac
import os

import streamlit as st

SHEET_SHOPS = "Shops"
SHEET_TEACHERS = "Teachers"
BACKUP_KEEP = 10
_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


# ------------------------------------------------------------------ ค่าตั้งต้น / secrets
def secret(name, default=None):
    """อ่านค่าจาก st.secrets (ไม่มีไฟล์ secrets ก็ไม่ error) แล้วลองตัวแปรสภาพแวดล้อมชื่อเดียวกัน (ตัวพิมพ์ใหญ่)"""
    try:
        value = st.secrets[name]
        if value is not None:
            return value
    except Exception:
        pass
    return os.environ.get(str(name).upper(), default)


def sheets_configured():
    return secret("gcp_service_account") is not None


def sheets_enabled():
    return sheets_configured() and bool(secret("1k_hSSdF50uYcRZVffPNh0NfpXvbJFjajlG26SRUpYMs"))


def storage_problem():
    """ตั้งกุญแจ Google ไว้แต่ลืมใส่ spreadsheet_id -> ข้อความเตือน (อย่างอื่นคืน None)"""
    if sheets_configured() and not secret("1k_hSSdF50uYcRZVffPNh0NfpXvbJFjajlG26SRUpYMs"):
        return "พบ gcp_service_account ใน secrets แต่ยังไม่ได้ตั้ง spreadsheet_id — ตอนนี้ใช้ไฟล์ในเครื่องแทน"
    return None


def storage_label():
    return "Google Sheets" if sheets_enabled() else "ไฟล์ในเครื่อง (teachers.xlsx / shops.xlsx)"


# ------------------------------------------------------------------ Google Sheets
def _open_spreadsheet():
    import gspread
    from google.oauth2.service_account import Credentials

    creds = Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=_SCOPES)
    return gspread.authorize(creds).open_by_key(str(secret("1k_hSSdF50uYcRZVffPNh0NfpXvbJFjajlG26SRUpYMs")))


@st.cache_resource(ttl=600, show_spinner=False)
def _spreadsheet():
    return _open_spreadsheet()


@st.cache_data(ttl=60, show_spinner=False)
def _read_cached(sheet_name):
    return _spreadsheet().worksheet(sheet_name).get_all_values()


def read_values(sheet_name):
    """ค่าทั้งชีต (list ของแถว เป็นข้อความตามที่เห็นในชีต) แคชไว้ 60 วินาที"""
    return _read_cached(sheet_name)


def write_values(sheet_name, values):
    """เขียนค่าทับชีต: เขียนข้อมูลใหม่ก่อน แล้วค่อยล้างแถวที่เหลือด้านล่าง (ถ้าขัดข้องกลางทางข้อมูลเก่าไม่หายทั้งชีต)"""
    ws = _spreadsheet().worksheet(sheet_name)
    ws.update(values=values, range_name="A1")
    first_extra = len(values) + 1
    last_row = max(getattr(ws, "row_count", first_extra), first_extra)
    ws.batch_clear([f"A{first_extra}:Z{last_row}"])
    st.cache_data.clear()


def backup_worksheet(sheet_name):
    """สำเนาชีตเก็บไว้ในไฟล์เดียวกันชื่อ <ชีต>_backup_วันเวลา (เก็บล่าสุด BACKUP_KEEP ชุด) -> ชื่อชีตสำรอง"""
    ss = _spreadsheet()
    ws = ss.worksheet(sheet_name)
    title = f"{sheet_name}_backup_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}"
    ss.duplicate_sheet(source_sheet_id=ws.id, new_sheet_name=title)
    olds = sorted((w for w in ss.worksheets() if w.title.startswith(f"{sheet_name}_backup_")), key=lambda w: w.title)
    for old in olds[:-BACKUP_KEEP]:
        try:
            ss.del_worksheet(old)
        except Exception:
            pass
    return title


# ------------------------------------------------------------------ รหัสผู้ดูแล (กันคนทั่วไปแก้ข้อมูลกลาง)
def admin_required():
    return bool(secret("admin_password"))


def check_admin_password(entered):
    expected = str(secret("admin_password") or "")
    return bool(expected) and hmac.compare_digest(str(entered or "").encode(), expected.encode())


def admin_unlock_ui(key="admin"):
    """ใช้ต้นฟังก์ชันที่แก้ข้อมูลกลาง: ไม่ได้ตั้ง admin_password -> ผ่านเลย; ตั้งไว้ -> ต้องใส่รหัสก่อน (จำไว้ตลอดเซสชัน)"""
    if not admin_required() or st.session_state.get("_admin_ok"):
        return True
    st.info("🔒 การแก้ไขข้อมูลกลาง (ร้านค้า / รายชื่อครู) ต้องใช้รหัสผู้ดูแล")
    entered = st.text_input("รหัสผู้ดูแล", type="password", key=f"{key}_pw")
    if st.button("🔓 ปลดล็อก", key=f"{key}_unlock"):
        if check_admin_password(entered):
            st.session_state["_admin_ok"] = True
            st.rerun()
        else:
            st.error("รหัสไม่ถูกต้อง")
    return False
