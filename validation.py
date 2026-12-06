"""ตรวจความถูกต้องของข้อมูลฟอร์ม (ฟังก์ชันล้วน) -> (errors, warnings)

errors   = บล็อกการสร้างเอกสาร
warnings = เตือนแต่ยังสร้างได้
"""
import re


def validate_form(
    *, vendor_word, project_name, budget_raw, budget_num, department, max_items,
    shop_count, vendors, total_mid, total_cnt, buy_names, check_names,
    doc_no, submit_no, template_count, item_count_raw, inline_items=False, items_count=0,
    director_name="x", head_name="x", items_total=None,
):
    errors, warnings = [], []

    # ---- ต้องมี ----
    if not str(project_name).strip():
        errors.append("ยังไม่ได้กรอกชื่อโครงการ")
    if not str(budget_raw).strip():
        errors.append("ยังไม่ได้กรอกจำนวนเงิน / วงเงิน")
    elif budget_num is None:
        errors.append("วงเงินต้องเป็นตัวเลข (เช่น 4996 หรือ 4,996.50)")
    elif budget_num <= 0:
        errors.append("วงเงินต้องมากกว่า 0")
    if not str(department).strip():
        errors.append("ยังไม่ได้กรอกงาน / แผนกวิชา")

    for i in range(shop_count):
        if not vendors[i].get("name"):
            errors.append(f"ยังไม่ได้เลือก{vendor_word}ที่ {i + 1}")
    if not buy_names or not buy_names[0]:
        errors.append("ยังไม่ได้เลือกประธาน/กรรมการคนที่ 1 (ชุดจัดซื้อ/จัดจ้าง)")
    if not check_names or not check_names[0]:
        errors.append("ยังไม่ได้เลือกผู้ตรวจรับ / ประธานกรรมการตรวจรับคนที่ 1")
    if template_count == 0:
        errors.append("ไม่พบไฟล์เทมเพลต .docx ในโฟลเดอร์เทมเพลต")

    # ---- เกินวงเงิน / เกินจำนวน ----
    if budget_num and total_mid > budget_num:
        errors.append(
            f"ผลรวมราคากลางของทุก{vendor_word} ({total_mid:,.2f}) สูงกว่าวงเงิน ({budget_num:,.2f} บาท)"
        )
    if max_items > 0 and total_cnt > max_items:
        errors.append(
            f"ผลรวมจำนวนรายการของทุก{vendor_word} ({total_cnt}) เกินจำนวนรายการทั้งหมด ({max_items})"
        )

    # ---- เตือน ----
    for i in range(shop_count):
        v = vendors[i]
        if v.get("name") and not str(v.get("budget_mid") or "").strip():
            warnings.append(f"{vendor_word}ที่ {i + 1} ยังไม่ได้กรอกวงเงิน")
        tax = str(v.get("tax") or "").strip()
        if v.get("name") and not tax:
            warnings.append(f"{vendor_word}ที่ {i + 1} ยังไม่มีเลขประจำตัวผู้เสียภาษี")
        elif v.get("name") and tax != "-" and len(re.sub(r"\D", "", tax)) != 13:
            warnings.append(f"{vendor_word}ที่ {i + 1} เลขประจำตัวผู้เสียภาษี ({tax}) ดูไม่ครบ 13 หลัก")
        if v.get("name") and not v.get("addr"):
            warnings.append(f"{vendor_word}ที่ {i + 1} ยังไม่มีที่อยู่")
    names = [vendors[i].get("name") for i in range(shop_count) if vendors[i].get("name")]
    if len(names) != len(set(names)):
        warnings.append(f"เลือก{vendor_word}ซ้ำกันมากกว่า 1 ที่")
    if (
        budget_num and shop_count > 1 and 0 < total_mid < budget_num
        and all(str(vendors[i].get("budget_mid") or "").strip() for i in range(shop_count))
    ):
        warnings.append(
            f"ผลรวมวงเงินรายร้าน ({total_mid:,.2f}) น้อยกว่าวงเงินรวม ({budget_num:,.2f}) — ตรวจสอบอีกครั้ง"
        )
    for label, group in (("จัดซื้อ/จัดจ้าง", buy_names), ("ตรวจรับ", check_names)):
        picked = [n for n in group if n]
        if len(picked) != len(set(picked)):
            warnings.append(f"กรรมการชุด{label}มีชื่อซ้ำกัน")
    if not str(director_name or "").strip():
        warnings.append("ยังไม่ได้เลือกชื่อผู้อำนวยการ")
    if not str(head_name or "").strip():
        warnings.append("ยังไม่ได้เลือกชื่อหัวหน้างานพัสดุ")
    if not str(doc_no).strip():
        warnings.append("ยังไม่ได้กรอกเลขที่คำสั่ง")
    if not str(submit_no).strip():
        warnings.append("ยังไม่ได้กรอกเลขที่ข้อตกลง")
    if not str(item_count_raw).strip():
        warnings.append("ยังไม่ได้กรอกจำนวนรายการทั้งหมด")
    if inline_items and items_count == 0:
        warnings.append("ยังไม่ได้กรอกตารางรายการสินค้า/ขอบเขตงาน (ไฟล์ Excel จะไม่มีรายการ)")
    if items_total is not None and items_count > 0 and budget_num and abs(items_total - budget_num) > 0.01:
        warnings.append(f"ราคารวมในตารางรายการ ({items_total:,.2f}) ไม่ตรงกับวงเงิน ({budget_num:,.2f}) — "
                        "ยังดาวน์โหลดเอกสารสี่สี/คุณลักษณะไม่ได้")
    return errors, warnings

