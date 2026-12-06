"""อ่านใบส่งสินค้า (รูปภาพ / PDF) ด้วย Gemini API -> รายการสินค้า

- ส่งไฟล์ให้ Gemini ตรงๆ (รูป หรือ PDF ทั้งไฟล์) แล้วขอคำตอบเป็น JSON ในคำสั่ง จากนั้นแกะอย่างยืดหยุ่น
  (ไม่พึ่งตัวเลือก "เอาต์พุตแบบโครงสร้าง" ของ API เพราะรูปแบบการตั้งค่าเปลี่ยนบ่อย)
- ผู้ใช้แต่ละคนใช้ API key ของตัวเอง (ขอฟรีได้ที่ Google AI Studio) ห้ามฝัง key ในโค้ด
- หมายเหตุความเป็นส่วนตัว: แพ็กเกจฟรีของ Gemini API ระบุว่าเนื้อหาที่ส่งอาจถูกนำไปปรับปรุงผลิตภัณฑ์ของ Google
- ผลที่ได้ต้องให้ผู้ใช้ตรวจในตารางก่อนใช้เสมอ (มีแถบเทียบกับยอดรวมท้ายใบช่วย)
"""
import importlib.util
import io
import json
import os
import re
import time
from dataclasses import dataclass, field

from invoice_parser import check_total, items_from_json, totals_from_json

DEFAULT_MODEL = "gemini-3.8-flash"   # รุ่นที่มีแพ็กเกจฟรี ณ ตอนเขียน — ชื่อรุ่นเปลี่ยนบ่อย จึงให้ผู้ใช้แก้ได้ (ตัวแปร GEMINI_MODEL)
MAX_BYTES = 15 * 1024 * 1024
MAX_FILES = 8
PDF_EXT = ".pdf"
IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff")

PROMPT = (
    "นี่คือใบส่งสินค้า/ใบกำกับภาษี/ใบเสนอราคา (ภาษาไทย อาจเป็นตัวพิมพ์หรือลายมือ และอาจมีหลายหน้า "
    "ไฟล์ที่ส่งมาเรียงตามลำดับหน้า) ให้อ่านเฉพาะ 'ตารางรายการสินค้า' ทุกหน้า แล้วตอบเป็น JSON อย่างเดียว รูปแบบ "
    '{"items":[{"name":"ชื่อสินค้า","quantity":ตัวเลข,"unit":"หน่วยนับ","unit_price":ตัวเลขหรือ null,'
    '"line_total":ตัวเลขหรือ null,"uncertain":true หรือ false}],'
    '"document_total":ตัวเลขหรือ null,"carried_forward_first_page":ตัวเลขหรือ null} '
    "กติกา: (1) ลำดับคอลัมน์แต่ละร้านไม่เหมือนกัน บางใบ 'จำนวน+หน่วย' อยู่หน้าชื่อสินค้า ให้ดูหัวตาราง "
    "(2) แถว 'ยอดยกมา/ยอดยกไป/ผลยกมา', ภาษีมูลค่าเพิ่ม, ส่วนลด, ยอดรวม, ลายเซ็น ไม่ใช่สินค้า ห้ามใส่ใน items "
    "(3) คงชื่อสินค้าตามที่ปรากฏ รวมขนาด/รุ่นที่ขึ้นบรรทัดใหม่ไว้ในชื่อเดียวกัน "
    "(4) ตัวเลขไม่ต้องมีเครื่องหมายจุลภาค "
    "(5) ถ้าอ่านค่าใดไม่ออกหรือไม่มีในเอกสารให้ใส่ null อย่าเดา และถ้าอ่านชื่อ/ตัวเลขของรายการนั้นได้ไม่ชัดให้ตั้ง uncertain เป็น true "
    "(6) document_total = 'จำนวนเงินรวมทั้งสิ้น' ที่ท้ายหน้าสุดท้ายที่มี; carried_forward_first_page = ยอดยกมาบนหน้าแรกสุดของไฟล์ "
    "(ถ้าหน้าแรกไม่มีให้ null) "
    "(7) ห้ามมีข้อความอื่นนอกจาก JSON"
)


class ScanError(Exception):
    """ข้อผิดพลาดที่แสดงให้ผู้ใช้อ่านได้"""


@dataclass
class ScanResult:
    items: list
    engine: str
    raw_text: str = ""
    warnings: list = field(default_factory=list)
    check: dict = field(default_factory=dict)   # ผลเทียบกับยอดรวมท้ายใบ (ดู invoice_parser.check_total)


# ------------------------------------------------------------------ สถานะ
def gemini_installed():
    try:
        return importlib.util.find_spec("google.genai") is not None
    except (ImportError, ValueError):
        return False


def gemini_status(api_key):
    if not gemini_installed():
        return False, "ยังไม่ได้ติดตั้งไลบรารี google-genai (pip install google-genai)"
    if not api_key:
        return False, "ยังไม่ได้ใส่ API key"
    return True, "พร้อมใช้"


# ------------------------------------------------------------------ เตรียมไฟล์
def _natural_key(name):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _image_to_jpeg(data):
    """รูปทุกชนิด -> JPEG ย่อไม่เกิน 2400px (รูปถ่ายมือถือหมุนตามข้อมูล EXIF ให้ตรงด้วย)"""
    from PIL import Image, ImageOps

    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception as exc:
        raise ScanError(f"เปิดไฟล์รูปภาพไม่ได้: {exc}")
    img = ImageOps.exif_transpose(img).convert("RGB")
    longest = max(img.size)
    if longest > 2400:
        scale = 2400 / longest
        img = img.resize((int(img.width * scale), int(img.height * scale)))
    out = io.BytesIO()
    img.save(out, "JPEG", quality=90)
    return out.getvalue()


def prepare_inputs(files):
    """files: [(ชื่อไฟล์, bytes)] -> [(bytes, mime)] เรียงตามชื่อไฟล์ (หน้า 1,2,3...)"""
    if not files:
        raise ScanError("ยังไม่ได้เลือกไฟล์")
    if len(files) > MAX_FILES:
        raise ScanError(f"เลือกไฟล์ได้ไม่เกิน {MAX_FILES} ไฟล์ต่อครั้ง")
    prepared = []
    for name, data in sorted(files, key=lambda f: _natural_key(f[0])):
        if len(data) > MAX_BYTES:
            raise ScanError(f"ไฟล์ {name} ใหญ่เกิน 15 MB")
        ext = os.path.splitext(name)[1].lower()
        if ext == PDF_EXT or data[:4] == b"%PDF":
            prepared.append((data, "application/pdf"))
        elif ext in IMAGE_EXTS:
            prepared.append((_image_to_jpeg(data), "image/jpeg"))
        else:
            raise ScanError(f"ไม่รองรับชนิดไฟล์ของ {name} (ใช้ PDF หรือรูปภาพ)")
    return prepared


# ------------------------------------------------------------------ เรียก Gemini
def _make_client(api_key):
    try:
        from google import genai
    except ImportError:
        raise ScanError("ยังไม่ได้ติดตั้งไลบรารี google-genai (pip install google-genai)")
    return genai.Client(api_key=api_key)


def _make_part(data, mime):
    try:
        from google.genai import types
        return types.Part.from_bytes(data=data, mime_type=mime)
    except ImportError:  # ใช้เฉพาะตอนทดสอบโดยไม่มี SDK
        return {"inline_data": {"mime_type": mime, "data": data}}


def friendly_error(exc, api_key=None):
    """แปลงข้อผิดพลาดของ API เป็นข้อความที่คนทั่วไปอ่านรู้เรื่อง (และไม่ให้ API key หลุดออกมา)"""
    code = getattr(exc, "code", None) or getattr(exc, "status_code", None)
    msg = str(exc)
    if api_key:
        msg = msg.replace(api_key, "***")
    low = msg.lower()
    if code == 429 or "resource_exhausted" in low or "quota" in low:
        return "โควตาของ Gemini เต็ม (แพ็กเกจฟรีจำกัดจำนวนครั้งต่อนาที/ต่อวัน) — รอสักครู่แล้วลองใหม่ หรือดูโควตาที่ Google AI Studio"
    if code in (401, 403) or "api key not valid" in low or "api_key_invalid" in low or "permission_denied" in low:
        return "API key ไม่ถูกต้องหรือไม่มีสิทธิ์ใช้งาน — ตรวจ key ที่ Google AI Studio แล้วใส่ใหม่"
    if code == 404 or "not found" in low:
        return "ไม่พบโมเดลที่ระบุ (ชื่อโมเดลของ Gemini เปลี่ยนบ่อย) — เปลี่ยนชื่อโมเดลในช่องตั้งค่า หรือดูรายชื่อล่าสุดที่เว็บไซต์ของ Google"
    if code in (500, 502, 503, 504) or "unavailable" in low or "overloaded" in low:
        return "เซิร์ฟเวอร์ Gemini ยุ่งหรือขัดข้องชั่วคราว — ลองใหม่อีกครั้งในอีกสักครู่"
    return f"เรียก Gemini ไม่สำเร็จ: {msg[:300]}"


def _extract_json(text):
    text = re.sub(r"^```(?:json)?|```$", "", text.strip(), flags=re.M).strip()
    start, end = text.find("{"), text.rfind("}")
    if start < 0 or end <= start:
        raise ScanError("Gemini ตอบกลับในรูปแบบที่อ่านไม่ได้ — ลองสแกนใหม่อีกครั้ง")
    try:
        return json.loads(text[start:end + 1])
    except json.JSONDecodeError as exc:
        raise ScanError(f"Gemini ตอบกลับในรูปแบบที่อ่านไม่ได้: {exc}")


def scan_files(files, api_key, model=None, client=None):
    """files: [(ชื่อไฟล์, bytes)] -> ScanResult  (ผิดพลาดที่ผู้ใช้แก้ได้ -> ScanError)"""
    inputs = prepare_inputs(files)
    if client is None:
        if not api_key:
            raise ScanError("ยังไม่ได้ใส่ API key ของ Gemini")
        client = _make_client(api_key)
    model = model or os.environ.get("GEMINI_MODEL") or DEFAULT_MODEL
    contents = [_make_part(d, m) for d, m in inputs] + [PROMPT]

    resp = None
    for attempt in (1, 2):
        try:
            resp = client.models.generate_content(model=model, contents=contents)
            break
        except Exception as exc:
            if attempt == 1 and (getattr(exc, "code", None) in (500, 502, 503, 504)):
                time.sleep(2)           # เซิร์ฟเวอร์ยุ่งชั่วคราว ลองอีกครั้งเดียว
                continue
            raise ScanError(friendly_error(exc, api_key))
    text = getattr(resp, "text", None) or ""
    if not text.strip():
        raise ScanError("Gemini ไม่ตอบกลับข้อมูล (อาจถูกบล็อกหรืออ่านไฟล์ไม่ได้) — ลองใหม่ หรือใช้ไฟล์ที่ชัดขึ้น")
    data = _extract_json(text)
    items = items_from_json(data)
    doc_total, carried = totals_from_json(data)
    warnings = ["ผลมาจากโมเดลภาษา อาจอ่านผิดโดยเฉพาะลายมือ — ตรวจทุกแถวกับเอกสารต้นฉบับก่อนใช้"]
    if not items:
        warnings.append("ไม่พบรายการสินค้าในไฟล์นี้")
    return ScanResult(items, f"Gemini ({model})", text, warnings, check_total(items, doc_total, carried))
