"""แปลงผลที่ Gemini อ่านจากใบส่งสินค้า (JSON) เป็นรายการสินค้า + ตรวจกับยอดรวมท้ายใบ (ฟังก์ชันล้วน)

ทุกรายการมีช่อง review: ถ้าระบบไม่แน่ใจ (เช่น ราคา x จำนวน ไม่ตรงกับจำนวนเงิน) จะเขียนเหตุผลไว้ให้ผู้ใช้ตรวจ
"""
import re

_TO_ARABIC = str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")
_THAI = "\u0E00-\u0E7F"
_NUM_TOKEN = re.compile(r"^[฿]?\(?-?\d[\d,]*(?:\.\d+)?\)?(?:/-|-)?$")
MAX_QTY = 1_000_000


def to_number(value):
    """'1,200.50' / '๑๒๐' / '(5)' / '120/-' / 12.5 -> float ; ไม่ใช่ตัวเลข -> None"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    t = str(value).strip().translate(_TO_ARABIC)
    if not _NUM_TOKEN.match(t):
        return None
    t = t.replace(",", "").replace("฿", "").strip("()").replace("/-", "").rstrip("-")
    try:
        return float(t)
    except ValueError:
        return None


def clean_name(text):
    return re.sub(r"\s+", " ", str(text or "")).strip(" -•·*|:;")


def _name_ok(name):
    return len(name) >= 2 and bool(re.search(f"[{_THAI}A-Za-z]", name))


def _make_item(name, qty, unit, price, total, notes):
    return {"name": name, "quantity": qty, "unit": unit or "", "price_per_unit": price,
            "line_total": total, "review": "; ".join(n for n in notes if n)}


def _reconcile(qty, price, total, notes):
    """ตรวจ จำนวน x ราคา = จำนวนเงิน ถ้าสลับคอลัมน์ให้แก้ ถ้าไม่ตรงให้ใส่หมายเหตุ"""
    if price is not None and total is not None and qty:
        tol = max(0.06, 0.005 * abs(total))
        if abs(qty * price - total) > tol:
            if abs(qty * total - price) <= max(0.06, 0.005 * abs(price)):  # คอลัมน์ราคา/รวมสลับกัน
                price, total = total, price
                notes.append("สลับราคาต่อหน่วยกับจำนวนเงิน")
            elif abs(total / qty - price) > tol / max(qty, 1):
                notes.append(f"ราคา x จำนวน = {qty * price:,.2f} ไม่ตรงกับจำนวนเงิน {total:,.2f}")
    return price, total


def items_from_json(data):
    """data: dict {'items': [{name, quantity, unit, unit_price, line_total, uncertain}]} หรือ list ของรายการ"""
    rows = data.get("items", []) if isinstance(data, dict) else data
    out = []
    for r in rows or []:
        if not isinstance(r, dict):
            continue
        name = clean_name(r.get("name"))
        qty = to_number(r.get("quantity"))
        if not _name_ok(name) or not qty or qty <= 0 or qty > MAX_QTY:
            continue
        price, total, notes = to_number(r.get("unit_price")), to_number(r.get("line_total")), []
        if price is None and total is not None:
            price = round(total / qty, 4)
            notes.append("คำนวณราคาต่อหน่วยจากจำนวนเงิน")
        if price is None:
            notes.append("ไม่พบราคา")
        if r.get("uncertain") is True:
            notes.append("Gemini อ่านไม่ชัด — ตรวจกับเอกสารต้นฉบับ")
        price, total = _reconcile(qty, price, total, notes)
        out.append(_make_item(name, qty, r.get("unit") or "", price, total, notes))
    return out


def totals_from_json(data):
    """-> (ยอดรวมท้ายใบ|None, ยอดยกมาของหน้าแรก|None)"""
    if not isinstance(data, dict):
        return None, None
    return to_number(data.get("document_total")), to_number(data.get("carried_forward_first_page"))


def check_total(items, doc_total, carried=None, tol=1.0):
    """เทียบผลรวมรายการกับยอดรวมท้ายใบ -> dict(status: match|mismatch|unknown, items_sum, expected, diff)
    ใบหลายหน้าที่สะสมยอด: ผลรวมทุกหน้า = ยอดท้ายใบสุดท้าย ; ถ้าส่งมาแค่บางหน้า ให้หักยอดยกมาของหน้าแรกที่ส่ง"""
    items_sum = 0.0
    for it in items:
        if it.get("line_total") is not None:
            items_sum += float(it["line_total"])
        elif it.get("price_per_unit") is not None:
            items_sum += float(it["quantity"]) * float(it["price_per_unit"])
    if doc_total is None:
        return {"status": "unknown", "items_sum": items_sum, "expected": None, "diff": None}
    expected = float(doc_total) - float(carried or 0)
    diff = items_sum - expected
    return {"status": "match" if abs(diff) <= tol else "mismatch", "items_sum": items_sum,
            "expected": expected, "diff": diff}


def items_to_records(items, default_unit="รายการ", with_price=True):
    rows = []
    for it in items:
        row = {"name": it["name"], "quantity": float(it["quantity"]), "unit": it.get("unit") or default_unit}
        if with_price:
            row["price_per_unit"] = float(it["price_per_unit"]) if it.get("price_per_unit") is not None else 0.0
        row["review"] = it.get("review", "")
        rows.append(row)
    return rows
