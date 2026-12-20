"""สร้างพจนานุกรม {{TAG}} -> ข้อความ สำหรับเติมเทมเพลต Word (ฟังก์ชันล้วน ไม่ผูกกับ Streamlit)

แท็กทั้งหมดตรงกับเทมเพลตเดิม จึงใช้ไฟล์ .docx เดิมได้โดยไม่ต้องแก้
"""
from utils import (
    add_business_days,
    fiscal_year_be,
    bahttext,
    format_budget_money,
    format_thai_date,
    parse_int,
    parse_number,
    submit_no_for_vendor,
    to_thai_num,
)

SIGN_DOTS = "." * 36
THAI_ORDINALS = ["๑", "๒", "๓"]
BUY_DEFAULT_POS = "กรรมการฯ"


def vendor_info(raw):
    """raw: dict(name, addr, phone, tax, budget_mid, count) -> ข้อมูลที่จัดรูปแบบแล้ว"""
    mid_raw = (raw.get("budget_mid") or "").strip()
    cnt_raw = (raw.get("count") or "").strip()
    mid_num = parse_number(mid_raw)
    if mid_num is not None:
        text_mid = bahttext(mid_num)
    else:
        text_mid = mid_raw if mid_raw else "-"
    fmt_mid = format_budget_money(mid_raw) if mid_raw else ""
    return {
        "name": raw.get("name") or "",
        "addr": to_thai_num(raw.get("addr") or ""),
        "phone": to_thai_num(raw.get("phone") or ""),
        "tax": to_thai_num(raw.get("tax") or ""),
        "budget_mid": fmt_mid,
        "budget_text_mid": text_mid,
        "budget_with_text_mid": f"{fmt_mid} บาท ({text_mid})" if fmt_mid else "",
        "item_count": to_thai_num(cnt_raw) if cnt_raw else "",
        "clean_num_mid": mid_num or 0.0,
        "clean_cnt_num": parse_int(cnt_raw),
    }


def excel_extra_vars(f):
    """ตัวแปรเพิ่มสำหรับไฟล์ Excel (สี่สี/Space) — ไฟล์ Excel ใช้ "เลขอารบิก" (ต่างจากไฟล์ Word ที่เป็นเลขไทย)"""
    return {
        "FISCAL_YEAR": str(fiscal_year_be(f["doc_date"])) if f.get("doc_date") else "",
        "DIRECTOR_NAME": f.get("director_name") or "",
        "PROCUREMENT_HEAD_NAME": f.get("head_name") or "",
        "DEPUTY_RESOURCES_NAME": f.get("deputy_name") or "",
    }


def build_replacements(f, mode):
    """f: ข้อมูลจากฟอร์ม (dict) -> (replacements, derived)

    f ต้องมี: project_name, budget, budget_num, budget_text, budget_type_text, department,
    parcel_no, doc_no, doc_no_save, submit_no, doc_date, report_date, order_date, check_date,
    shop_count, buy_count, check_count, vendors(list 4), buy_persons(3), check_persons(3)
    """
    shop_count, buy_count, check_count = f["shop_count"], f["buy_count"], f["check_count"]
    fmt_budget = format_budget_money(f["budget"])
    budget_with_text = f"{fmt_budget} บาท ({f['budget_text']})"
    date3 = add_business_days(f["order_date"], mode.order_lead_days)

    vendors = [vendor_info(v) for v in f["vendors"]]
    v1 = vendors[0]
    used = vendors[:shop_count]
    total_mid = sum(v["clean_num_mid"] for v in used)
    total_cnt = sum(v["clean_cnt_num"] for v in used)
    fmt_total_mid = format_budget_money(str(total_mid))
    total_mid_text = bahttext(total_mid) if total_mid > 0 else "-"
    total_mid_with_text = f"{fmt_total_mid} บาท ({total_mid_text})" if total_mid > 0 else ""
    fmt_total_cnt = to_thai_num(str(total_cnt))
    sub_nos = [submit_no_for_vendor(f["submit_no"], i) for i in range(4)]

    r = {
        "{{PROJECT_NAME}}": to_thai_num(f["project_name"]),
        "{{BUDGET}}": fmt_budget,
        "{{BUDGET_TEXT}}": f["budget_text"],
        "{{BUDGET_WITH_TEXT}}": budget_with_text,
        "{{BUDGET_TYPE}}": f["budget_type_text"],
        "{{DEPARTMENT}}": f["department"],
        "{{ITEM_COUNT}}": v1["item_count"],
        "{{BUDGET_MID}}": v1["budget_mid"],
        "{{BUDGET_TEXT_MID}}": v1["budget_text_mid"],
        "{{BUDGET_WITH_TEXT_MID}}": v1["budget_with_text_mid"],
        "{{TOTAL_ITEM_COUNT}}": fmt_total_cnt,
        "{{TOTAL_BUDGET_MID}}": fmt_total_mid,
        "{{TOTAL_BUDGET_TEXT_MID}}": total_mid_text,
        "{{TOTAL_BUDGET_WITH_TEXT_MID}}": total_mid_with_text,
        "{{VENDOR_NAME}}": v1["name"],
        "{{VENDOR_ADDRESS}}": v1["addr"],
        "{{VENDOR_PHONE}}": v1["phone"],
        "{{VENDOR_TAX_ID}}": v1["tax"],
        "{{SUBMIT_NO}}": sub_nos[0],
        "{{PERCEL_NO}}": f["parcel_no"],
        "{{DOC_DATE}}": format_thai_date(f["doc_date"]),
        "{{DOC_DATE2}}": format_thai_date(f["report_date"]),
        "{{DOC_DATE3}}": format_thai_date(date3),
        "{{DOC_DATE4}}": format_thai_date(f["check_date"]),
        "{{DOC_DATE5}}": format_thai_date(f["order_date"]),
        "{{DOC_NO}}": to_thai_num(f["doc_no"]),
        "{{DOC_NO_SAVE}}": to_thai_num(f["doc_no_save"]),
        "{{DIRECTOR_INSPECTOR}}": "คณะกรรมการ" if check_count > 1 else "ผู้",
        # ตัวแปรเพิ่มใหม่
        "{{FISCAL_YEAR}}": to_thai_num(fiscal_year_be(f["doc_date"])) if f.get("doc_date") else "",
        "{{DIRECTOR_NAME}}": f.get("director_name") or "",
        "{{PROCUREMENT_HEAD_NAME}}": f.get("head_name") or "",
        "{{DEPUTY_RESOURCES_NAME}}": f.get("deputy_name") or "",   # รองผู้อำนวยการฝ่ายทรัพยากร (ใช้กับเทมเพลตสี่สีเป็นหลัก)
    }

    # ผู้ขาย/ผู้รับจ้างรายที่ 2-4
    for idx, suffix in enumerate(("2", "3", "4"), start=1):
        v = vendors[idx]
        r.update({
            f"{{{{VENDOR_NAME{suffix}}}}}": v["name"],
            f"{{{{VENDOR_ADDRESS{suffix}}}}}": v["addr"],
            f"{{{{VENDOR_PHONE{suffix}}}}}": v["phone"],
            f"{{{{VENDOR_TAX_ID{suffix}}}}}": v["tax"],
            f"{{{{BUDGET_MID{suffix}}}}}": v["budget_mid"],
            f"{{{{BUDGET_TEXT_MID{suffix}}}}}": v["budget_text_mid"],
            f"{{{{BUDGET_WITH_TEXT_MID{suffix}}}}}": v["budget_with_text_mid"],
            f"{{{{ITEM_COUNT{suffix}}}}}": v["item_count"],
            f"{{{{SUBMIT_NO{suffix}}}}}": sub_nos[idx],
        })

    # กรรมการจัดซื้อ/จัดจ้าง
    for idx, (name, acad, pos) in enumerate(f["buy_persons"]):
        suf = "" if idx == 0 else str(idx + 1)
        ok = bool(name) and buy_count >= idx + 1
        r.update({
            f"{{{{DIRECTOR_NAME_BUY{suf}}}}}": f"{THAI_ORDINALS[idx]}. {name}" if ok else "",
            f"{{{{DIRECTOR_ACAD_BUY{suf}}}}}": acad if ok else "",
            f"{{{{DIRECTOR_POS_BUY{suf}}}}}": pos if ok else "",
            f"{{{{DIRECTOR_NAME_BUY{suf}_PLAIN}}}}": name if ok else "",
            f"{{{{SIGN_LINE_BUY{idx + 1}}}}}": (
                f"ลงชื่อ{SIGN_DOTS}{pos if pos else BUY_DEFAULT_POS}" if ok else ""
            ),
            f"{{{{SIGN_NAME_BUY{idx + 1}}}}}": f"({name})" if ok else "",
        })

    # กรรมการตรวจรับ
    for idx, (name, acad, pos) in enumerate(f["check_persons"]):
        suf = "" if idx == 0 else str(idx + 1)
        ok = bool(name) and check_count >= idx + 1
        actual_pos = (mode.inspector_single if check_count == 1 else pos) if idx == 0 else pos
        if idx == 0 and check_count == 1:
            sign_pos = mode.inspector_single
        elif idx == 0:
            sign_pos = "ประธานกรรมการฯ"
        else:
            sign_pos = "กรรมการฯ"
        r.update({
            f"{{{{CHECKITEM_NAME{suf}}}}}": f"{THAI_ORDINALS[idx]}. {name}" if ok else "",
            f"{{{{CHECKITEM_ACAD{suf}}}}}": acad if ok else "",
            f"{{{{CHECKITEM_POS{suf}}}}}": actual_pos if ok else "",
            f"{{{{CHECKITEM_NAME{suf}_PLAIN}}}}": name if ok else "",
            f"{{{{SIGN_LINE_CHECK{idx + 1}}}}}": f"ลงชื่อ{SIGN_DOTS}{sign_pos}" if ok else "",
            f"{{{{SIGN_NAME_CHECK{idx + 1}}}}}": f"({name})" if ok else "",
        })

    derived = {
        "vendors": vendors,
        "total_mid": total_mid,
        "total_cnt": total_cnt,
        "fmt_budget": fmt_budget,
        "fmt_total_mid": fmt_total_mid,
        "fmt_total_cnt": fmt_total_cnt,
        "budget_with_text": budget_with_text,
        "sub_no_1": sub_nos[0],
        "dates": {
            "doc": r["{{DOC_DATE}}"],
            "report": r["{{DOC_DATE2}}"],
            "order": r["{{DOC_DATE5}}"],
            "check": r["{{DOC_DATE4}}"],
        },
    }
    return r, derived
