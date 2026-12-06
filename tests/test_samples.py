"""ทดสอบสายสแกนด้วย Gemini (ใช้ตัวจำลอง Gemini ไม่เรียก API จริง) กับโครงสร้างใบส่งสินค้าจริงของ 2 ร้านที่ผู้ใช้ส่งมา

ร้านที่ 1 (บริษัท มานิตวิทยา): ใบเสนอราคาพิมพ์ 2 หน้า 21 รายการ ยอดท้ายใบ 30,000.00 (ราคาต่อหน่วยรวมภาษีแล้ว)
ร้านที่ 2 (เจริญเภสัช): ใบส่งของ "ลายมือ" 3 หน้า 56 รายการ มี "ยอดยกมา/ยอดยกไป" ยอดรวมสะสมข้ามหน้า (23,920 → 41,440 → 49,991)
         ตัวเลขถอดจากภาพ ผลรวมตรงกับยอดท้ายใบทุกหน้า ส่วนชื่อสินค้าลายมือใช้ชื่อสมมติ (อ่านลายมือไม่ชัดพอจะยืนยัน)
"""
import io
import json
import os
import sys
import types

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import invoice_gemini
from invoice_gemini import ScanError, friendly_error, gemini_status, prepare_inputs, scan_files
from invoice_parser import check_total, items_from_json, totals_from_json

V1 = [
    ("หมึก HP GT52 M", 5, "ขวด", 350), ("หมึก HP GT52 Y", 4, "ขวด", 350), ("หมึก HP GT52 C", 4, "ขวด", 350),
    ("หมึก HP GT53 BK", 6, "ขวด", 350), ("กาว 2 หน้าบาง 1 นิ้ว", 10, "ม้วน", 40), ("สีอะคริลิก 12 มล.", 10, "กล่อง", 400),
    ("สเปรย์กาว 20 ออนซ์", 15, "กระป๋อง", 375), ("เทปโฟม 2 หน้า", 20, "ม้วน", 165), ("กระดาษกาวนิตโต้", 20, "ม้วน", 35),
    ("สติกเกอร์อิงค์เจ็ท A4 120 แกรม มันเงา Hi Jet", 5, "กล่อง", 169),
    ("สติกเกอร์อิงค์เจ็ท A3 120 แกรม ด้าน Hi Jet", 2, "กล่อง", 575), ("แผ่นรองตัด A1", 2, "แผ่น", 650),
    ("โฟม 1 นิ้ว", 15, "แผ่น", 45), ("โฟม 2 นิ้ว", 15, "แผ่น", 120), ("โฟม 3 นิ้ว", 15, "แผ่น", 150),
    ("ไม้บรรทัดเหล็ก 24 นิ้ว", 2, "อัน", 120), ("ไม้บรรทัดเหล็ก 12 นิ้ว", 2, "อัน", 45),
    ("คัตเตอร์เล็ก", 6, "อัน", 35), ("พู่กันเบอร์ 12", 12, "อัน", 25), ("พู่กันเบอร์ 8", 12, "อัน", 20),
    ("ลวดตัดโฟม 1 เมตร", 5, "ม้วน", 45),
]
V2_P1 = [(2, "ปี๊บ", 350), (3, "กล่อง", 250), (5, "โหล", 540), (2, "กล่อง", 630), (12, "ขวด", 40), (10, "แผง", 20),
         (1, "กล่อง", 280), (1, "กล่อง", 1500), (2, "กล่อง", 850), (2, "กล่อง", 850), (15, "กล่อง", 180), (25, "ขวด", 59),
         (25, "ขวด", 23), (12, "หลอด", 35), (2, "กล่อง", 750), (1, "กล่อง", 300), (20, "ซอง", 230), (6, "หลอด", 50),
         (6, "หลอด", 50), (1, "ขวด", 480)]
V2_P2 = [(5, "กล่อง", 220), (3, "ไห", 350), (1, "ไห", 540), (1, "หลอด", 90), (3, "กล่อง", 560), (2, "กล่อง", 240),
         (6, "กล่อง", 130), (7, "กล่อง", 130), (5, "กล่อง", 130), (2, "ไห", 220), (20, "แผง", 25), (20, "แผง", 25),
         (1, "ถุง", 150), (15, "กล่อง", 50), (20, "กล่อง", 80), (20, "กล่อง", 120), (5, "กล่อง", 480), (10, "กล่อง", 60),
         (10, "กล่อง", 90)]
V2_P3 = [(10, "กล่อง", 120), (8, "กล่อง", 40), (3, "ม้วน", 110), (5, "ม้วน", 30), (3, "โหล", 540), (2, "ตลับ", 68),
         (1, "กล่อง", 880), (2, "กระปุก", 440), (1, "เครื่อง", 800), (5, "แพค", 25), (5, "แพค", 25), (5, "แพค", 25),
         (1, "แพค", 100), (1, "ใบ", 480), (2, "แพค", 200), (6, "ขวด", 80), (2, "กล่อง", 200)]


def _label(i):
    return "สินค้า" + chr(0x0E01 + i % 40)


def _rows(rows, start=0, names=None):
    out = []
    for i, r in enumerate(rows):
        n, q, u, p = r if len(r) == 4 else (_label(start + i), *r)
        out.append({"name": n, "quantity": q, "unit": u, "unit_price": p, "line_total": q * p, "uncertain": False})
    return out


# ---------------------------------------------------------------- ตัวจำลอง Gemini
class FakeGemini:
    def __init__(self, reply=None, errors=()):
        self.reply, self.errors, self.calls = reply, list(errors), []
        self.models = types.SimpleNamespace(generate_content=self._gen)

    def _gen(self, **kw):
        self.calls.append(kw)
        if self.errors:
            raise self.errors.pop(0)
        return types.SimpleNamespace(text=self.reply)


class ApiError(Exception):
    def __init__(self, code, msg):
        super().__init__(msg)
        self.code = code


def _json(items, total=None, carried=None):
    return json.dumps({"items": items, "document_total": total, "carried_forward_first_page": carried}, ensure_ascii=False)


def _png(w=300, h=200):
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (w, h), "white").save(buf, "PNG")
    return buf.getvalue()


# ---------------------------------------------------------------- ตัวเลขจากใบจริง
def test_vendor1_printed_matches_document_total():
    items = items_from_json({"items": _rows(V1), "document_total": 30000})
    assert len(items) == 21 and not any(i["review"] for i in items)
    chk = check_total(items, *totals_from_json({"document_total": 30000}))
    assert chk["status"] == "match" and chk["items_sum"] == 30000.0     # ราคาต่อหน่วยรวมภาษีแล้ว ผลรวมเท่ายอดท้ายใบ


def test_vendor2_three_pages_cumulative_total():
    rows = _rows(V2_P1, 0) + _rows(V2_P2, 20) + _rows(V2_P3, 39)
    data = {"items": rows, "document_total": 49991, "carried_forward_first_page": None}
    items = items_from_json(data)
    assert len(items) == 56 and check_total(items, *totals_from_json(data))["status"] == "match"
    assert [sum(q * p for q, _, p in page) for page in (V2_P1, V2_P2, V2_P3)] == [23920, 17520, 8551]


def test_vendor2_single_page_subtracts_carry_forward():
    data = {"items": _rows(V2_P3, 39), "document_total": 49991, "carried_forward_first_page": 41440}
    chk = check_total(items_from_json(data), *totals_from_json(data))
    assert chk["status"] == "match" and chk["items_sum"] == 8551.0


def test_misread_digit_and_missing_row_are_caught():
    rows = _rows(V2_P3, 39)
    rows[4]["line_total"] = 1020                                          # เบตาดีน 3 โหล x 540 อ่านผิดเป็น 1,020
    items = items_from_json({"items": rows})
    assert "ไม่ตรงกับจำนวนเงิน" in items[4]["review"]
    assert check_total(items, 49991, 41440)["status"] == "mismatch"
    missing = items_from_json({"items": _rows(V2_P3, 39)[:-1]})          # ขาดรายการสุดท้าย (2 x 200 = 400)
    chk = check_total(missing, 49991, 41440)
    assert chk["status"] == "mismatch" and abs(chk["diff"] + 400) < 0.01


def test_uncertain_flag_and_missing_values():
    rows = [{"name": "ยาแก้ไอ", "quantity": 2, "unit": "กล่อง", "unit_price": None, "line_total": 1500, "uncertain": True},
            {"name": "ยาล้างตา", "quantity": 1, "unit": None, "unit_price": None, "line_total": None, "uncertain": False}]
    items = items_from_json({"items": rows})
    assert items[0]["price_per_unit"] == 750.0 and "อ่านไม่ชัด" in items[0]["review"]
    assert "ไม่พบราคา" in items[1]["review"]


# ---------------------------------------------------------------- เรียก Gemini (ตัวจำลอง)
def test_scan_files_builds_request_in_page_order_and_parses_fenced_json():
    reply = "```json\n" + _json(_rows(V1), 30000) + "\n```"
    fake = FakeGemini(reply)
    files = [("ใบ_page-0002.jpg", _png()), ("ใบ_page-0001.png", _png()), ("ใบ_page-0010.jpg", _png())]
    res = scan_files(files, "KEY", "gemini-test", client=fake)
    assert res.engine == "Gemini (gemini-test)" and len(res.items) == 21 and res.check["status"] == "match"
    call = fake.calls[0]
    assert call["model"] == "gemini-test" and len(call["contents"]) == 4          # 3 รูป + คำสั่ง
    assert call["contents"][-1] == invoice_gemini.PROMPT
    parts = call["contents"][:3]
    mimes = [(p["inline_data"]["mime_type"] if isinstance(p, dict) else p.inline_data.mime_type) for p in parts]
    assert mimes == ["image/jpeg"] * 3                                             # รูปทุกชนิดถูกแปลงเป็น JPEG
    assert any("อาจอ่านผิด" in w for w in res.warnings)


def test_prepare_inputs_orders_naturally_and_keeps_pdf():
    inputs = prepare_inputs([("b_page-0010.png", _png()), ("b_page-0002.png", _png()), ("x.pdf", b"%PDF-1.4 fake")])
    assert [m for _, m in inputs] == ["image/jpeg", "image/jpeg", "application/pdf"]   # เรียงตามชื่อ: ...0002, ...0010, x.pdf
    assert inputs[2][0] == b"%PDF-1.4 fake"                                             # PDF ส่งไปทั้งไฟล์ ไม่แปลง
    from PIL import Image
    big = prepare_inputs([("big.png", _png(5000, 3000))])[0][0]
    assert max(Image.open(io.BytesIO(big)).size) == 2400                           # ย่อรูปใหญ่


def test_input_errors_are_clear():
    for files, needle in (([], "ยังไม่ได้เลือกไฟล์"), ([("a.txt", b"x")], "ไม่รองรับ"),
                          ([("a.png", b"not an image")], "เปิดไฟล์รูปภาพไม่ได้"),
                          ([("big.pdf", b"%PDF" + b"0" * (16 * 1024 * 1024))], "15 MB"),
                          ([(f"{i}.png", _png()) for i in range(9)], "ไม่เกิน")):
        try:
            prepare_inputs(files)
            assert False, needle
        except ScanError as exc:
            assert needle in str(exc), (needle, str(exc))
    try:
        scan_files([("a.png", _png())], "", client=None)
        assert False
    except ScanError as exc:
        assert "API key" in str(exc)


def test_api_errors_become_friendly_messages_and_never_leak_the_key():
    cases = [(429, "RESOURCE_EXHAUSTED quota", "โควตา"), (403, "denied", "API key"), (400, "API key not valid. KEY123", "API key"),
             (404, "models/x is not found", "ชื่อโมเดล"), (503, "The model is overloaded", "ยุ่ง")]
    for code, msg, needle in cases:
        text = friendly_error(ApiError(code, msg), "KEY123")
        assert needle in text and "KEY123" not in text, (code, text)
    assert "KEY123" not in friendly_error(Exception("boom KEY123 boom"), "KEY123")
    fake = FakeGemini(errors=[ApiError(429, "quota")])
    try:
        scan_files([("a.png", _png())], "K", client=fake)
        assert False
    except ScanError as exc:
        assert "โควตา" in str(exc)


def test_server_busy_is_retried_once():
    slept = []
    original = invoice_gemini.time.sleep
    invoice_gemini.time.sleep = slept.append
    try:
        ok = FakeGemini(_json(_rows(V2_P3, 39), 8551), errors=[ApiError(503, "unavailable")])
        res = scan_files([("a.png", _png())], "K", client=ok)
        assert len(res.items) == 17 and len(ok.calls) == 2 and slept == [2]
        bad = FakeGemini(errors=[ApiError(503, "unavailable"), ApiError(503, "unavailable")])
        try:
            scan_files([("a.png", _png())], "K", client=bad)
            assert False
        except ScanError as exc:
            assert "ยุ่ง" in str(exc) and len(bad.calls) == 2
    finally:
        invoice_gemini.time.sleep = original


def test_empty_and_malformed_replies():
    for reply, needle in ((None, "ไม่ตอบกลับ"), ("   ", "ไม่ตอบกลับ"), ("ขออภัย อ่านไม่ได้", "อ่านไม่ได้"), ("{ไม่ใช่ json", "อ่านไม่ได้")):
        try:
            scan_files([("a.png", _png())], "K", client=FakeGemini(reply))
            assert False, reply
        except ScanError as exc:
            assert needle in str(exc), (reply, str(exc))
    res = scan_files([("a.png", _png())], "K", client=FakeGemini(_json([])))
    assert res.items == [] and any("ไม่พบรายการ" in w for w in res.warnings)


def test_text_around_json_and_pdf_part():
    reply = "นี่คือผลลัพธ์:\n" + _json(_rows(V2_P3, 39), 49991, 41440) + "\nหวังว่าจะเป็นประโยชน์"
    fake = FakeGemini(reply)
    res = scan_files([("scan.pdf", b"%PDF-1.4 fake")], "K", client=fake)
    part = fake.calls[0]["contents"][0]
    assert (part["inline_data"]["mime_type"] if isinstance(part, dict) else part.inline_data.mime_type) == "application/pdf"
    assert res.check["status"] == "match" and res.check["items_sum"] == 8551.0


def test_status_messages():
    ok, msg = gemini_status(None)
    assert not ok and ("google-genai" in msg or "API key" in msg)
