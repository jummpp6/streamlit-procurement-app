"""ทดสอบตรรกะหลัก (ไม่ต้องใช้ Streamlit):  python -m pytest tests  หรือ  python tests/test_core.py"""
import datetime
import io
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import openpyxl
import pandas as pd
from docx import Document

from excel_data import (diff_teachers, fix_tax_id, make_template_bytes, merge_shops, merge_teachers, normalize_shops,
                        parse_teachers, read_shops, teacher_rows, write_teachers_sheet)
from doc_processor import find_leftover_tags, process_docx
from excel_docs import find_template, format_baht_satang, generate_fourcolor_excel, generate_space_excel, normalize_items
from modes import HIRING, PURCHASE
from replacements import SIGN_DOTS, build_replacements
from utils import (fiscal_year_be, add_business_days, bahttext, format_budget_money, format_thai_date, parse_int,
                   parse_number, safe_filename, submit_no_for_vendor, to_thai_num)
from invoice_parser import items_from_json, items_to_records, to_number
from ui_parts import kv_card_html, parse_numbered_title, section_header_html, status_html
from validation import validate_form


# ---------------------------------------------------------------- utils
def test_thai_numbers_and_dates():
    assert to_thai_num("2569") == "๒๕๖๙"
    assert format_thai_date(datetime.date(2026, 12, 1)) == "๑  ธันวาคม  พ.ศ. ๒๕๖๙"
    assert format_budget_money("4,996") == "๔,๙๙๖"
    assert format_budget_money("1234.5") == "๑,๒๓๔.๕๐"
    assert format_budget_money("abc") == "abc"


def test_parse():
    assert parse_number("4,996 บาท") == 4996.0
    assert parse_number("๑๒๓") == 123.0
    assert parse_number("") is None and parse_number("x") is None
    assert parse_int("5 รายการ") == 5 and parse_int("") == 0


def test_bahttext():
    assert bahttext(4996) == "สี่พันเก้าร้อยเก้าสิบหกบาทถ้วน"
    assert bahttext(121.5) == "หนึ่งร้อยยี่สิบเอ็ดบาทห้าสิบสตางค์"
    assert bahttext(11) == "สิบเอ็ดบาทถ้วน"
    assert bahttext(1000000) == "หนึ่งล้านบาทถ้วน"


def test_business_days_skip_weekend():
    friday = datetime.date(2026, 12, 4)  # ศุกร์
    assert add_business_days(friday, 1).weekday() == 0  # จันทร์ (หรือหลังวันหยุด)


def test_submit_no_and_filename():
    assert submit_no_for_vendor("960/2569", 0) == "๙๖๐/๒๕๖๙"
    assert submit_no_for_vendor("960/2569", 2) == "๙๖๐.๒/๒๕๖๙"
    assert safe_filename('a/b:c?') == "a_b_c"


# ---------------------------------------------------------------- validation
def _kw(**over):
    base = dict(vendor_word="ร้านค้า", project_name="โครงการ", budget_raw="1000", budget_num=1000.0,
                department="แผนก", max_items=5, shop_count=1,
                vendors=[dict(name="ร้าน ก", budget_mid="1000", tax="0123456789012", addr="x")] + [{}] * 3,
                total_mid=1000.0, total_cnt=5, buy_names=["ก"], check_names=["ข"], doc_no="1", submit_no="1",
                template_count=3, item_count_raw="5")
    base.update(over)
    return base


def test_validation_ok_and_errors():
    assert validate_form(**_kw()) == ([], [])
    errs, _ = validate_form(**_kw(total_mid=1500.0))
    assert any("สูงกว่าวงเงิน" in e for e in errs)
    errs, _ = validate_form(**_kw(shop_count=2))
    assert any("ร้านค้าที่ 2" in e for e in errs)  # ตรวจครบทุกร้าน (บั๊กเดิมตรวจแค่ร้านแรก)
    errs, _ = validate_form(**_kw(budget_raw="abc", budget_num=None))
    assert any("ตัวเลข" in e for e in errs)
    errs, _ = validate_form(**_kw(template_count=0))
    assert errs


# ---------------------------------------------------------------- replacements
def _form(**over):
    f = dict(project_name="ซื้อวัสดุ 5 ชิ้น", budget="4996", budget_num=4996.0, budget_text=bahttext(4996),
             budget_type_text="เงินอุดหนุน X", department="ช่างยนต์", parcel_no="317-69", doc_no="960/2569",
             doc_no_save="960", submit_no="960/2569", doc_date=datetime.date(2026, 12, 1),
             report_date=datetime.date(2026, 12, 1), order_date=datetime.date(2026, 12, 8),
             check_date=datetime.date(2026, 12, 15), shop_count=2, buy_count=2, check_count=1,
             vendors=[dict(name="ร้าน ก", addr="1 ถนน", phone="081", tax="0123", budget_mid="3000", count="3"),
                      dict(name="ร้าน ข", addr="2 ถนน", phone="082", tax="0456", budget_mid="1996", count="2"),
                      {}, {}],
             buy_persons=[("นายเอ", "ชำนาญการ", "ประธานกรรมการฯ"), ("นายบี", "", "กรรมการฯ"), ("", "", "")],
             check_persons=[("นายซี", "", "ผู้ตรวจรับพัสดุ"), ("", "", ""), ("", "", "")])
    f.update(over)
    return f


def test_replacements_values():
    r, d = build_replacements(_form(), PURCHASE)
    assert r["{{VENDOR_NAME2}}"] == "ร้าน ข"
    assert r["{{TOTAL_BUDGET_MID}}"] == "๔,๙๙๖" and d["total_cnt"] == 5
    assert r["{{SUBMIT_NO2}}"] == "๙๖๐.๑/๒๕๖๙"
    assert r["{{SIGN_LINE_BUY1}}"] == f"ลงชื่อ{SIGN_DOTS}ประธานกรรมการฯ"
    assert r["{{SIGN_LINE_CHECK1}}"].endswith("ผู้ตรวจรับพัสดุ")
    assert r["{{DIRECTOR_NAME_BUY3}}"] == ""  # กรรมการคนที่ 3 ไม่ใช้
    assert r["{{DIRECTOR_INSPECTOR}}"] == "ผู้"
    # ใบสั่งซื้อ +5 วันทำการ / ใบสั่งจ้าง +3 วันทำการ
    assert build_replacements(_form(), PURCHASE)[0]["{{DOC_DATE3}}"] != build_replacements(_form(), HIRING)[0]["{{DOC_DATE3}}"]
    assert build_replacements(_form(check_count=1), HIRING)[0]["{{SIGN_LINE_CHECK1}}"].endswith("ผู้ตรวจรับการจ้าง")


# ---------------------------------------------------------------- Word
def _make_docx(path):
    doc = Document()
    doc.add_paragraph("{{START_SHOP1}}ใบสั่ง {{VENDOR_NAME}} {{PROJECT_NAME}}{{END_SHOP1}}")
    doc.add_paragraph("{{START_SHOP2}}ใบสั่ง {{VENDOR_NAME2}}{{END_SHOP2}}")
    doc.add_paragraph("{{START_SHOP3}}ใบสั่ง {{VENDOR_NAME3}}")
    doc.add_paragraph("ร้านที่ 3 ต่อเนื่อง{{END_SHOP3}}")
    t = doc.add_table(rows=3, cols=1)
    t.cell(0, 0).text = "{{SIGN_LINE_BUY1}}"
    t.cell(1, 0).text = "{{DIRECTOR_NAME_BUY3}}"
    t.cell(2, 0).text = "{{UNKNOWN_TAG}}"
    doc.save(path)


def test_process_docx(tmp_path):
    p = tmp_path / "t.docx"
    _make_docx(str(p))
    r, _ = build_replacements(_form(), PURCHASE)
    out = process_docx(str(p), r, shop_count=2, buy_count=2, check_count=1)
    text = "\n".join(x.text for x in Document(out).paragraphs)
    assert "ร้าน ก" in text and "ร้าน ข" in text
    assert "VENDOR_NAME3" not in text and "ต่อเนื่อง" not in text  # บล็อกร้านที่ 3 ถูกลบทั้งก้อน
    assert "START_" not in text
    cells = [c.text for row in Document(out).tables[0].rows for c in row.cells]
    assert len(cells) == 2  # แถวกรรมการคนที่ 3 ถูกลบ
    assert find_leftover_tags(out.getvalue()) == ["{{UNKNOWN_TAG}}"]


def test_shop_line_blocks_same_paragraph_and_typo_alias(tmp_path):
    """พบในเทมเพลตจริง: START/END อยู่บรรทัดเดียวกับแท็กชื่อร้าน และมีแท็กพิมพ์ผิด START_SHOP2_LINE2"""
    doc = Document()
    doc.add_paragraph("{{START_SHOP_LINE2}}ร้านที่สอง {{VENDOR_NAME2}} {{END_SHOP_LINE2}}")
    doc.add_paragraph("{{START_SHOP2_LINE2}}ร้านที่สอง(พิมพ์ผิด) {{VENDOR_NAME2}} {{END_SHOP_LINE2}}")
    doc.add_paragraph("{{START_SHOP_LINE3}}ร้านที่สาม {{VENDOR_NAME3}} {{END_SHOP_LINE3}}")
    p = tmp_path / "t.docx"
    doc.save(str(p))
    r, _ = build_replacements(_form(shop_count=2), PURCHASE)
    two = "\n".join(x.text for x in Document(process_docx(str(p), r, shop_count=2)).paragraphs)
    assert two.count("ร้าน ข") == 2 and "ร้านที่สาม" not in two  # ร้าน 2 ไม่ถูกกลืน ร้าน 3 ถูกลบ
    one = "\n".join(x.text for x in Document(process_docx(str(p), r, shop_count=1)).paragraphs)
    assert "ร้านที่สอง" not in one  # รวมแท็กที่พิมพ์ผิดด้วย


# ---------------------------------------------------------------- รายชื่อครู / ร้านค้า
def _combined_workbook(path):
    """รูปแบบไฟล์จริงปัจจุบัน: ชีต Teachers (ชื่อ-สกุลรวมคอลัมน์) + ชีต Shops"""
    with pd.ExcelWriter(path) as w:
        pd.DataFrame({"ลำดับที่": [1.0, 2.0, 3.0], "ชื่อ  -  สกุล": ["นายเอ  ใจดี ", "นางสาวบี  รักงาน", None],
                      "วิทยฐานะ": ["ผู้อำนวยการ คศ.4", "ครู คศ.1", None]}).to_excel(w, sheet_name="Teachers", index=False)
        pd.DataFrame({"shop_name": ["บริษัท ก จำกัด", "ร้าน ข", "ร้าน ค", "ร้าน ง"],
                      "address": ["1 ถนน\nอ.เมือง", "", "3", "4"],
                      "phone": ["081", "", "", ""],
                      "tax_id": ["165533000070", "3110300710694", "-", "1168039086"]}).to_excel(w, sheet_name="Shops", index=False)


def test_parse_teachers_combined_layout(tmp_path):
    p = str(tmp_path / "t.xlsx")
    _combined_workbook(p)
    options, acad = parse_teachers(p)
    assert options == ["", "นายเอ  ใจดี", "นางสาวบี  รักงาน"]  # ไม่ปนร้านค้า, ตัดช่องว่างหัวท้าย, คงช่องว่างกลางชื่อ
    assert acad["นายเอ  ใจดี"] == "ผู้อำนวยการ คศ.4"          # วิทยฐานะไม่ติดไปกับชื่อ


def test_parse_teachers_split_and_legacy_layout(tmp_path):
    p = str(tmp_path / "s.xlsx")
    with pd.ExcelWriter(p) as w:
        pd.DataFrame({"ลำดับ": [1], "ชื่อ": ["นายเอ"], "นามสกุล": ["ใจดี"], "วิทยฐานะ": ["คศ.2"]}).to_excel(w, sheet_name="ครู", index=False)
        pd.DataFrame({"x": ["ข้อมูล"], "y": ["z"]}).to_excel(w, sheet_name="สรุป", index=False)
    assert parse_teachers(p) == (["", "นายเอ ใจดี"], {"นายเอ ใจดี": "คศ.2"})
    q = str(tmp_path / "l.xlsx")  # แบบเดิม: หัวตารางไม่ระบุชื่อคอลัมน์ ใช้ตำแหน่งคอลัมน์
    with pd.ExcelWriter(q) as w:
        pd.DataFrame({"a": [1], "b": ["นายซี"], "c": ["รักดี"], "d": ["ครู"]}).to_excel(w, sheet_name="แผนก", index=False)
    assert parse_teachers(q) == (["", "นายซี รักดี"], {"นายซี รักดี": "ครู"})


def test_shops_sheet_tax_id_and_address(tmp_path):
    p = str(tmp_path / "t.xlsx")
    _combined_workbook(p)
    df, converted = read_shops(p, "Shops")
    assert not converted and len(df) == 4
    by = df.set_index("shop_name")
    assert by.loc["บริษัท ก จำกัด", "tax_id"] == "0165533000070"   # เติม 0 ที่ Excel ตัดทิ้ง
    assert by.loc["บริษัท ก จำกัด", "address"] == "1 ถนน อ.เมือง"  # ที่อยู่หลายบรรทัด -> บรรทัดเดียว
    assert by.loc["ร้าน ค", "tax_id"] == "-" and by.loc["ร้าน ง", "tax_id"] == "1168039086"  # ไม่เดาเลขที่ไม่ครบ
    assert fix_tax_id("3110300710694") == "3110300710694"


def test_validation_warns_incomplete_tax_id():
    v = dict(name="ร้าน ง", budget_mid="1", tax="1168039086", addr="x")
    _, warns = validate_form(**_kw(vendors=[v] + [{}] * 3))
    assert any("ไม่ครบ 13 หลัก" in w for w in warns)
    ok = dict(v, tax="-")
    assert not any("13 หลัก" in w for w in validate_form(**_kw(vendors=[ok] + [{}] * 3))[1])


# ---------------------------------------------------------------- ส่วนประกอบหน้าจอ (HTML)
def test_ui_html_escapes_user_text():
    html = kv_card_html("t", [("โครงการ", "<script>alert(1)</script> & \"x\"")])
    assert "<script>" not in html and "&lt;script&gt;" in html
    assert "ยังไม่ได้กรอก" in kv_card_html("t", [("ว่าง", "")])
    assert "<b" not in section_header_html(1, "<b>x</b>")


def test_ui_titles_and_status():
    assert parse_numbered_title("👥 2. คำสั่งคณะกรรมการ") == ("2", "คำสั่งคณะกรรมการ")
    assert parse_numbered_title("หัวข้อไม่มีเลข") == ("•", "หัวข้อไม่มีเลข")
    assert "status bad" in status_html(["a", "b", "c"], []) and "และอีก 1" in status_html(["a", "b", "c"], [])
    assert "status warn" in status_html([], ["w"]) and "status ok" in status_html([], [])


# ---------------------------------------------------------------- ตัวแปรใหม่: ปีงบประมาณ / ผอ. / หัวหน้างานพัสดุ
def test_fiscal_year_boundaries():
    d = datetime.date
    assert fiscal_year_be(d(2026, 9, 30)) == 2569   # ก่อน 1 ต.ค. 2569 (พ.ศ.) ยังเป็นปีงบ 2569
    assert fiscal_year_be(d(2026, 10, 1)) == 2570   # 1 ต.ค. 2569 -> ปีงบ 2570
    assert fiscal_year_be(d(2027, 9, 30)) == 2570   # 30 ก.ย. 2570 -> ปีงบ 2570
    assert fiscal_year_be(d(2027, 10, 1)) == 2571   # 1 ต.ค. 2570 -> ปีงบ 2571
    assert fiscal_year_be(d(2026, 12, 31)) == 2570 and fiscal_year_be(d(2027, 1, 1)) == 2570


def test_new_tags_in_replacements():
    r, _ = build_replacements(_form(director_name="นายประสงค์  อุบลวัตร", head_name="นางสาวบี  รักงาน"), PURCHASE)
    assert r["{{FISCAL_YEAR}}"] == "๒๕๗๐"            # _form ใช้วันที่ 1 ธ.ค. 2026
    assert r["{{DIRECTOR_NAME}}"] == "นายประสงค์  อุบลวัตร" and r["{{PROCUREMENT_HEAD_NAME}}"] == "นางสาวบี  รักงาน"
    r2, _ = build_replacements(_form(), PURCHASE)       # ไม่ได้ส่งชื่อ -> ค่าว่าง ไม่ error
    assert r2["{{DIRECTOR_NAME}}"] == "" and r2["{{PROCUREMENT_HEAD_NAME}}"] == ""


def test_validation_warns_missing_signatories():
    _, warns = validate_form(**_kw(director_name="", head_name="x"))
    assert any("ผู้อำนวยการ" in w for w in warns)
    _, warns = validate_form(**_kw(director_name="x", head_name=""))
    assert any("หัวหน้างานพัสดุ" in w for w in warns)


def test_excel_extra_variables(tmp_path):
    tpl = tmp_path / "sp.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "Space"
    wb.active["A1"] = "ปีงบประมาณ {{FISCAL_YEAR}} ผอ. {{DIRECTOR_NAME}} / {{procurement_head_name}}"
    wb.save(str(tpl))
    out = generate_space_excel(str(tpl), _items(1), extra={"FISCAL_YEAR": "๒๕๗๐", "DIRECTOR_NAME": "นายเอ",
                                                           "PROCUREMENT_HEAD_NAME": "นางบี"})
    assert openpyxl.load_workbook(out).active["A1"].value == "ปีงบประมาณ ๒๕๗๐ ผอ. นายเอ / นางบี"


# ---------------------------------------------------------------- อัปเดตรายชื่อครูจาก Excel
def test_template_roundtrip_and_two_sheets():
    data = make_template_bytes()
    options, acad = parse_teachers(io.BytesIO(data))   # ชีตคำอธิบาย/Shops ไม่ปนเข้ารายชื่อ
    assert options[1:] == ["นายตัวอย่าง  ใจดี", "นางสาวตัวอย่าง  รักงาน", "นายสมมติ  ทำดี", "นางสาวไม่มี  วิทยฐานะ"]
    assert acad["นางสาวไม่มี  วิทยฐานะ"] == ""
    shops, _ = read_shops(io.BytesIO(data), "Shops")
    assert len(shops) == 2 and shops.set_index("shop_name").loc["ร้านสมมติ", "tax_id"] == "-"


def test_write_teachers_sheet_keeps_shops_sheet(tmp_path):
    p = str(tmp_path / "teachers.xlsx")
    _combined_workbook(p)                               # Teachers (2 คน) + Shops (4 ร้าน)
    write_teachers_sheet(p, [("นายใหม่  ล่าสุด", "ครู คศ.2"), ("นางสาวสอง  ใจงาม", "")])
    wb = openpyxl.load_workbook(p)
    assert wb.sheetnames == ["Teachers", "Shops"]       # ตำแหน่งและชีต Shops คงเดิม
    assert [r[0] for r in wb["Shops"].iter_rows(min_row=2, max_col=1, values_only=True)][:2] == ["บริษัท ก จำกัด", "ร้าน ข"]
    options, acad = parse_teachers(p)
    assert options[1:] == ["นายใหม่  ล่าสุด", "นางสาวสอง  ใจงาม"] and acad["นายใหม่  ล่าสุด"] == "ครู คศ.2"
    write_teachers_sheet(str(tmp_path / "new.xlsx"), [("นายเอ  บี", "")])   # ไม่มีไฟล์เดิมก็สร้างได้
    assert parse_teachers(str(tmp_path / "new.xlsx"))[0] == ["", "นายเอ  บี"]


def test_diff_and_merge_teachers():
    old = [("ก", "คศ.1"), ("ข", "คศ.2"), ("ค", "")]
    new = [("ข", "คศ.3"), ("ง", "คศ.1"), ("ค", "")]
    d = diff_teachers(old, new)
    assert d["added"] == ["ง"] and d["removed"] == ["ก"] and d["changed"] == [("ข", "คศ.2", "คศ.3")] and d["same"] == 1
    assert merge_teachers(old, new, "replace") == new
    merged = dict(merge_teachers(old, new, "merge"))
    assert set(merged) == {"ก", "ข", "ค", "ง"} and merged["ข"] == "คศ.3"      # ไม่ลบ "ก"
    assert dict(merge_teachers([("ก", "คศ.1")], [("ก", "")], "merge"))["ก"] == "คศ.1"  # ค่าว่างไม่ทับของเดิม


def test_merge_shops_adds_updates_never_deletes():
    old = pd.DataFrame([{"shop_name": "ร้าน ก", "address": "เดิม", "phone": "081", "tax_id": "0123456789012"},
                        {"shop_name": "ร้าน ข", "address": "", "phone": "", "tax_id": ""}])
    new = pd.DataFrame([{"shop_name": "ร้าน ก", "address": "ใหม่", "phone": "", "tax_id": ""},
                        {"shop_name": "ร้าน ค", "address": "x", "phone": "", "tax_id": "165533000070"}])
    merged, added, updated = merge_shops(old, new)
    by = merged.set_index("shop_name")
    assert (added, updated) == (1, 1) and len(merged) == 3
    assert by.loc["ร้าน ก", "address"] == "ใหม่" and by.loc["ร้าน ก", "phone"] == "081"   # ช่องว่างไม่ทับ
    assert by.loc["ร้าน ค", "tax_id"] == "0165533000070"


# ---------------------------------------------------------------- สแกนใบส่งสินค้า: แปลงผลของ Gemini










def test_items_from_json_and_records():
    items = items_from_json({"items": [
        {"name": "ปากกา", "quantity": 10, "unit": "ด้าม", "unit_price": 5.5, "line_total": 55},
        {"name": "กระดาษ", "quantity": "5", "unit": "รีม", "unit_price": None, "line_total": 600},
        {"name": "", "quantity": 1}, {"name": "ไม่มีจำนวน", "quantity": None}]})
    assert len(items) == 2 and items[1]["price_per_unit"] == 120.0
    rec = items_to_records(items, with_price=False)
    assert "price_per_unit" not in rec[0] and rec[0]["unit"] == "ด้าม"
    assert to_number("๑,๒๐๐.๕๐") == 1200.5 and to_number("120/-") == 120.0 and to_number("A4") is None


def test_items_total_must_match_budget_warning_and_mode_flags():
    _, ok = validate_form(**_kw(items_total=1000.0, items_count=3, inline_items=True))
    assert not any("ไม่ตรงกับวงเงิน" in w for w in ok)
    _, bad = validate_form(**_kw(items_total=999.0, items_count=3, inline_items=True))
    assert any("ราคารวมในตารางรายการ" in w and "ยังดาวน์โหลด" in w for w in bad)
    _, empty = validate_form(**_kw(items_total=0.0, items_count=0, inline_items=True))
    assert any("ยังไม่ได้กรอกตารางรายการ" in w for w in empty)
    assert PURCHASE.has_price and not PURCHASE.excel_in_zip      # จัดซื้อ: มีราคา + ปุ่มดาวน์โหลด Excel แยก
    assert not HIRING.has_price and HIRING.excel_in_zip          # จัดจ้าง: ไม่มีราคา + Excel อยู่ใน zip


# ---------------------------------------------------------------- Excel
def _make_fourcolor_template(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fourcolor"
    ws["A5"] = "{{PROJECT_NAME}}"
    ws["A8"] = "แผ่นที่  1  ของจำนวน  1  แผ่น"
    ws["B33"] = "ผู้รับ {{RECEIVER}} / {{receiver_sub}}"
    wb.save(path)


def _make_space_template(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Space"
    ws["A1"] = "{{PROJECT_NAME}}"
    ws["A3"], ws["B3"] = "{% for item in items %}", "{{item.name}}"
    ws["A4"] = "ท้ายตาราง {{DEPARTMENT}} {{PARCEL_NO}}"
    ws.merge_cells("A6:D6")
    ws["A6"] = "ลงชื่อ {{RECEIVER}}"
    wb.save(path)


def _items(n, price=10.5):
    return pd.DataFrame([{"name": f"สินค้า {i + 1}", "quantity": 2, "unit": "ชิ้น", "price_per_unit": price}
                         for i in range(n)])


def test_baht_satang_rounding():
    assert format_baht_satang(21.0) == (21, "-")
    assert format_baht_satang(10.05) == (10, "05")
    assert format_baht_satang(0.995 * 100 / 100)[0] in (0, 1)


def test_normalize_items_handles_nan_and_thai_headers():
    df = pd.DataFrame({"รายการพัสดุ / รายละเอียดสเปค": ["ก", None, "  "], "จำนวน": [None, 1, 2], "หน่วย": ["งาน", None, None]})
    out = normalize_items(df, default_unit="งาน")
    assert list(out["name"]) == ["ก"] and out.loc[0, "quantity"] == 0.0


def test_fourcolor_pages_and_totals(tmp_path):
    tpl = tmp_path / "fc.xlsx"
    _make_fourcolor_template(str(tpl))
    n = 45  # 3 แผ่น (19 + 19 + 7)
    out = generate_fourcolor_excel(str(tpl), "นายเอ", "นายบี", _items(n), 45 * 21.0,
                                   project_name="โครงการทดสอบ", department="ช่างยนต์", parcel_no="317-69")
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == ["Fourcolor_1", "Fourcolor_2", "Fourcolor_3"]
    s1, s2, s3 = wb.worksheets
    assert s1["C11"].value == "สินค้า 1" and s2["A11"].value == 20 and s3["A11"].value == 39
    assert s1["J30"].value == 399 and s1["K30"].value == "-"          # 19 * 21 = 399
    assert s3["J30"].value == 147 and s3["J31"].value == 945           # แผ่นสุดท้าย / สะสมทั้งหมด
    assert s3["C18"].value == "หมดรายการ" and s1["C11"].value != "หมดรายการ"
    assert s2["A5"].value == "โครงการทดสอบ" and "2" in s2["A8"].value  # แผ่น 2 ไม่ค้างค่าของแผ่น 1
    assert s1["B33"].value == "ผู้รับ นายเอ / นายบี"


def test_fourcolor_satang_total(tmp_path):
    tpl = tmp_path / "fc.xlsx"
    _make_fourcolor_template(str(tpl))
    out = generate_fourcolor_excel(str(tpl), "ก", "ข", _items(3, price=10.55), 63.3)
    ws = openpyxl.load_workbook(out).active
    assert ws["J30"].value == 63 and ws["K30"].value == "30"  # สตางค์ไม่หาย


def test_space_rows_and_page_breaks(tmp_path):
    tpl = tmp_path / "sp.xlsx"
    _make_space_template(str(tpl))
    out = generate_space_excel(str(tpl), _items(25), project_name="งานจ้าง", department="แผนก", parcel_no="111-69",
                               receiver="นายเอ")
    ws = openpyxl.load_workbook(out).active
    assert ws["B3"].value == "สินค้า 1" and ws["A3"].value == 1
    assert ws["A1"].value == "งานจ้าง"
    values = [ws.cell(row=r, column=1).value for r in range(3, ws.max_row + 1)]
    assert "(ต่อแผ่น 2)" in values
    footer = next(v for v in values if isinstance(v, str) and v.startswith("ท้ายตาราง"))
    assert footer == "ท้ายตาราง แผนก 111-69"
    sign = next(v for v in values if isinstance(v, str) and v.startswith("ลงชื่อ"))
    assert sign == "ลงชื่อ นายเอ"  # แถวที่ merge ถูกเลื่อนตาม ไม่หลุด


def test_find_template_prefers_mode_folder(tmp_path, monkeypatch=None):
    (tmp_path / "templates_hiring").mkdir()
    (tmp_path / "templates_4color").mkdir()
    (tmp_path / "templates_hiring" / "space.xlsx").write_bytes(b"h")
    (tmp_path / "templates_4color" / "space.xlsx").write_bytes(b"c")
    (monkeypatch.chdir if monkeypatch else os.chdir)(tmp_path)
    assert find_template("space.xlsx", first_in=("templates_hiring",)).startswith("templates_hiring")
    assert find_template("space.xlsx").startswith("templates_4color")


def test_space_empty_items_and_missing_template(tmp_path):
    tpl = tmp_path / "sp.xlsx"
    _make_space_template(str(tpl))
    ws = openpyxl.load_workbook(generate_space_excel(str(tpl), _items(0))).active
    assert ws["A3"].value is None
    simple = openpyxl.load_workbook(generate_space_excel(None, _items(2))).active
    assert simple.max_row == 3


if __name__ == "__main__":
    import pytest
    sys.exit(pytest.main([__file__, "-q"]))
