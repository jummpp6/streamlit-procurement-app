"""ฟังก์ชันช่วยกลาง: เลขไทย, วันที่ พ.ศ., จำนวนเงิน, วันทำการ, ชื่อไฟล์"""
import datetime
import re

try:  # ใช้ pythainlp ถ้ามี ไม่มีก็ใช้ตัวสำรองด้านล่าง
    from pythainlp.util import bahttext as _pythainlp_bahttext
except Exception:  # pragma: no cover
    _pythainlp_bahttext = None

try:
    import holidays

    _TH_HOLIDAYS = holidays.TH()
except Exception:  # pragma: no cover
    _TH_HOLIDAYS = {}

THAI_MONTHS = [
    "", "มกราคม", "กุมภาพันธ์", "มีนาคม", "เมษายน", "พฤษภาคม", "มิถุนายน",
    "กรกฎาคม", "สิงหาคม", "กันยายน", "ตุลาคม", "พฤศจิกายน", "ธันวาคม",
]
_TO_THAI = str.maketrans("0123456789", "๐๑๒๓๔๕๖๗๘๙")
_TO_ARABIC = str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")


# ---------- ตัวเลข / ข้อความ ----------
# กลุ่มตัวเลข (รวมจุด/จุลภาคคั่น เช่น 1,750.50) ที่ "ไม่ติด" ตัวอักษรอังกฤษหรือตัวเลขอื่นทั้งสองด้าน
_STANDALONE_NUMBER = re.compile(r"(?<![A-Za-z\d])\d+(?:[.,]\d+)*(?![A-Za-z\d])")


def thai_digits_in_text(text):
    """แปลงเลขอารบิกในข้อความเป็นเลขไทย ยกเว้นเลขที่ติดกับตัวอักษรอังกฤษ (A4, GT52, 3M, MT261495)
    เพราะเป็นรหัสรุ่น/ชื่อเฉพาะ แปลงแล้วความหมายเพี้ยน  ความยาวข้อความไม่เปลี่ยน"""
    if not text:
        return text
    return _STANDALONE_NUMBER.sub(lambda m: m.group().translate(_TO_THAI), text)


def to_thai_num(text):
    if text is None or text == "":
        return ""
    return str(text).translate(_TO_THAI)


def parse_number(text):
    """แปลงข้อความเป็นตัวเลข (รับเลขไทย, จุลภาค, คำว่า 'บาท') ไม่ได้ให้คืน None"""
    if text is None:
        return None
    s = str(text).translate(_TO_ARABIC)
    s = s.replace(",", "").replace(" ", "").replace("บาท", "").strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_int(text):
    """ดึงจำนวนเต็มตัวแรกจากข้อความ เช่น '5 รายการ' -> 5 ไม่เจอให้ 0"""
    if text is None:
        return 0
    m = re.search(r"\d+", str(text).translate(_TO_ARABIC).replace(",", ""))
    return int(m.group()) if m else 0


def format_budget_money(text, use_thai=True):
    if text is None or str(text).strip() == "":
        return ""
    val = parse_number(text)
    if val is None:
        formatted = str(text)
    else:
        formatted = f"{int(val):,}" if val.is_integer() else f"{val:,.2f}"
    return to_thai_num(formatted) if use_thai else formatted


def _fallback_bahttext(num):
    if num == 0:
        return "ศูนย์บาทถ้วน"
    txtnum = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"]
    txtpos = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน", "ล้าน"]

    def convert(n):
        if n == 0:
            return ""
        s, digits = "", str(n)
        length = len(digits)
        for i, c in enumerate(digits):
            d, p = int(c), length - i - 1
            if d == 0:
                continue
            if p == 1 and d == 1:
                s += "สิบ"
            elif p == 1 and d == 2:
                s += "ยี่สิบ"
            elif p == 0 and d == 1 and length > 1 and int(digits[-2]) > 0:
                s += "เอ็ด"
            else:
                s += txtnum[d] + txtpos[p]
        return s

    total_satang = round(abs(num) * 100)
    baht_val, satang_val = divmod(total_satang, 100)
    if baht_val == 0:
        baht_txt = "ศูนย์"
    else:
        millions, remainder = divmod(baht_val, 1_000_000)
        baht_txt = (convert(millions) + "ล้าน") if millions else ""
        baht_txt += convert(remainder)
    res = baht_txt + "บาท"
    res += "ถ้วน" if satang_val == 0 else convert(satang_val) + "สตางค์"
    return res


def bahttext(number):
    """จำนวนเงินเป็นตัวอักษรไทย (ไม่ใช่ตัวเลข -> สตริงว่าง)"""
    try:
        n = float(number)
    except (TypeError, ValueError):
        return ""
    if _pythainlp_bahttext is not None:
        try:
            return _pythainlp_bahttext(n)
        except Exception:
            pass
    return _fallback_bahttext(n)


# ---------- วันที่ ----------
def format_thai_date(date_obj, use_thai=True):
    if not date_obj:
        return ""
    day, year = date_obj.day, date_obj.year + 543
    if use_thai:
        day, year = to_thai_num(day), to_thai_num(year)
    return f"{day}  {THAI_MONTHS[date_obj.month]}  พ.ศ. {year}"


def fiscal_year_be(date_obj):
    """ปีงบประมาณ (พ.ศ.) ตามวันที่: ปีงบประมาณเริ่ม 1 ต.ค. สิ้นสุด 30 ก.ย. ของปีถัดไป
    เช่น 1 ต.ค. 2569 - 30 ก.ย. 2570 = ปีงบประมาณ 2570"""
    be = date_obj.year + 543
    return be + 1 if date_obj.month >= 10 else be


def add_business_days(start_date, num_days=5):
    """บวกเพิ่ม N วันทำการ (ข้ามเสาร์-อาทิตย์และวันหยุดราชการไทย)"""
    current, added = start_date, 0
    while added < num_days:
        current += datetime.timedelta(days=1)
        if current.weekday() < 5 and current not in _TH_HOLIDAYS:
            added += 1
    return current


# ---------- เลขที่เอกสาร / ชื่อไฟล์ ----------
def sanitize_parcel_no(value):
    return str(value or "").replace("/", "-").replace("_", "-")


def submit_no_for_vendor(base, index, use_thai=True):
    """เลขข้อตกลงของผู้ขายคนที่ index (0 = ตามที่กรอก, 1 = 960.1/2569 ...)"""
    if not base:
        return ""
    if index == 0:
        out = str(base)
    elif "/" in base:
        head, tail = base.split("/", 1)
        out = f"{head}.{index}/{tail}"
    else:
        out = f"{base}.{index}"
    return to_thai_num(out) if use_thai else out


def safe_filename(name, fallback="ไม่ระบุ"):
    cleaned = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(name or "")).strip(" ._")
    return cleaned or fallback
