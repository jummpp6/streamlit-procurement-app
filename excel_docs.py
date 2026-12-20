"""ตัวสร้างไฟล์ Excel: เอกสารสี่สี (Fourcolor) และข้อกำหนด/คุณลักษณะ (Space)

รวมโค้ดที่เคยซ้ำกันใน fourcolor.py / space.py / hiring.py ไว้ที่เดียว
- generate_fourcolor_excel : ตารางสี่สีมีราคา แบ่งแผ่นละ 19 รายการ
- generate_space_excel     : ตารางรายการ/คุณลักษณะ (ไม่มีราคา) ใช้ได้ทั้งจัดซื้อและจัดจ้าง
"""
from copy import copy
import io
import math
import os
import re

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
import pandas as pd

from utils import bahttext

ITEMS_PER_PAGE = 19
TEMPLATE_DIRS = (".", "templates_4color")

FOURCOLOR_SHEET = "Fourcolor"
FC_START_ROW, FC_END_ROW, FC_COLS = 11, 29, 11

_THAI_TO_INTERNAL = {
    "รายการพัสดุ / รายละเอียดสเปค": "name",
    "รายการ": "name",
    "จำนวน": "quantity",
    "หน่วย": "unit",
    "หน่วยนับ": "unit",
    "ราคาต่อหน่วย": "price_per_unit",
}


# ---------------------------------------------------------------- ข้อมูลรายการ
def find_template(filename, first_in=()):
    """หาไฟล์เทมเพลต: ค้นโฟลเดอร์ใน first_in ก่อน (เช่น templates_hiring) แล้วค่อยโฟลเดอร์มาตรฐาน"""
    for folder in (*first_in, *TEMPLATE_DIRS):
        path = os.path.join(folder, filename)
        if os.path.exists(path):
            return path
    return None


def normalize_items(df, default_unit="รายการ"):
    """รับตารางรายการหน้าตาใดก็ได้ -> คอลัมน์ name, quantity, unit, price_per_unit, total_price
    (ตัดแถวที่ไม่มีชื่อรายการทิ้ง)"""
    if df is None:
        df = pd.DataFrame()
    df = pd.DataFrame(df).copy().rename(columns=_THAI_TO_INTERNAL)
    for col, default in (("name", ""), ("quantity", 1.0), ("unit", default_unit), ("price_per_unit", 0.0)):
        if col not in df.columns:
            df[col] = default
    df["name"] = df["name"].fillna("").astype(str).str.strip()
    df["unit"] = df["unit"].fillna(default_unit).astype(str).str.strip().replace("", default_unit)
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce").fillna(0.0)
    df["price_per_unit"] = pd.to_numeric(df["price_per_unit"], errors="coerce").fillna(0.0)
    df = df[df["name"] != ""].reset_index(drop=True)
    df["total_price"] = df["quantity"] * df["price_per_unit"]
    return df[["name", "quantity", "unit", "price_per_unit", "total_price"]]


def format_baht_satang(amount):
    """-> (บาทเต็ม, สตางค์เป็น '05' หรือ '-' เมื่อไม่มีสตางค์)"""
    try:
        total = round(float(amount) * 100)
    except (TypeError, ValueError):
        return "", "-"
    baht, satang = divmod(total, 100)
    return baht, ("-" if satang == 0 else f"{satang:02d}")


def _qty(value):
    value = float(value)
    return int(value) if value.is_integer() else value


# ---------------------------------------------------------------- ตัวช่วยเซลล์
ROW_H = 21          # ความสูงแถว 1 บรรทัดของตารางสี่สี (pt)
MAX_LINES = 8       # รายการเดียวสูงสุดกี่บรรทัด (กันแถวสูงเกินจริงถ้าพิมพ์ยาวมาก)


def col_width(ws, idx, default=8.43):
    """ความกว้างคอลัมน์ idx (นับจาก 1) เป็นหน่วยของ Excel (รองรับคอลัมน์ที่ตั้งความกว้างเป็นกลุ่ม)"""
    for dim in ws.column_dimensions.values():
        if dim.width and dim.min and dim.max and dim.min <= idx <= dim.max:
            return float(dim.width)
    return default


def estimate_lines(text, width_chars, font_pt):
    """จำนวนบรรทัดที่ข้อความต้องใช้ในช่องกว้าง width_chars (ประมาณแบบเผื่อ — แถวสูงเกินดีกว่าข้อความหาย)"""
    font_pt = font_pt or 11
    chars_per_line = max(6, int((width_chars * 7 + 5) / (font_pt * 1.333 * 0.45)))
    total = 0
    for para in str("" if text is None else text).split("\n"):
        total += max(1, math.ceil(len(para) * 1.1 / chars_per_line))
    return min(total, MAX_LINES)


def pack_pages(lines, capacity=ITEMS_PER_PAGE, max_items=ITEMS_PER_PAGE):
    """แบ่งรายการเป็นแผ่นตาม "ความสูง": แผ่นหนึ่งใส่ได้รวมไม่เกิน capacity บรรทัดและไม่เกิน max_items รายการ
    -> [(เริ่ม, จบ), ...]  (ไม่มีรายการ = 1 แผ่นว่าง)"""
    pages, start, used = [], 0, 0
    for i, ln in enumerate(lines):
        if i > start and (used + ln > capacity or i - start >= max_items):
            pages.append((start, i))
            start, used = i, 0
        used += ln
    pages.append((start, len(lines)))
    return pages


def _real_cell(ws, row, col):
    cell = ws.cell(row=row, column=col)
    if type(cell).__name__ == "MergedCell":
        for rng in ws.merged_cells.ranges:
            if cell.coordinate in rng:
                return ws.cell(row=rng.min_row, column=rng.min_col)
    return cell


def _set(ws, row, col, value):
    cell = _real_cell(ws, row, col)
    cell.value = value
    return cell


def _put_baht_satang(ws, row, baht_col, baht, sat_col, sat, force_int=False):
    """เขียนจำนวนเงินแยก 2 ช่อง: ช่องบาท = จำนวนเต็ม | ช่องสตางค์ = ตัวเลข 2 หลัก (5 -> 05) หรือ "-" เมื่อไม่มีสตางค์
    ตั้งรูปแบบตัวเลขเองเสมอ ไม่พึ่งเทมเพลต (เทมเพลตบางรุ่นตั้งช่องรวมเป็น #,##0.00 ทำให้ขึ้น 86.00 | 21)"""
    c1 = _set(ws, row, baht_col, baht)
    if force_int or "." in (c1.number_format or ""):
        c1.number_format = "#,##0"
    c2 = _set(ws, row, sat_col, "-" if sat == "-" else int(sat))
    if sat != "-":
        c2.number_format = "00"
    return c1, c2


def _center(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)


def build_mapping(receiver, receiver_sub, total_amount, department, budget_type, parcel_no, extra=None):
    text = bahttext(total_amount) if total_amount else ""
    with_text = f"{total_amount:,.2f} บาท ({text})" if total_amount > 0 else ""
    parcel_raw = str(parcel_no or "")
    mapping = {
        "BUDGET_WITH_TEXT": with_text,
        "BUDGET_TEXT_MID": text,
        "RECEIVER": str(receiver or ""),
        "RECEIVER_SUB": str(receiver_sub or ""),
        "RECEIVER_NO": str(receiver or ""),
        "DEPARTMENT": str(department or ""),
        "BUDGET_TYPE": str(budget_type or ""),
        "PERCEL_NO": re.sub(r"[.\-=_]", "/", parcel_raw) if parcel_raw else "/",
        "PARCEL_NO": parcel_raw,
        "GRAND_TOTAL": f"{total_amount:,.2f}",
        "TOTAL_AMOUNT": f"{total_amount:,.2f}",
    }
    for key, value in (extra or {}).items():  # เช่น FISCAL_YEAR, DIRECTOR_NAME, PROCUREMENT_HEAD_NAME
        mapping[str(key).upper()] = str(value)
    return mapping


def _sub(pattern_key, value, text):
    pattern = r"\{\{\s*" + re.escape(pattern_key) + r"\s*\}\}"
    return re.sub(pattern, lambda _m: str(value), text, flags=re.IGNORECASE), bool(
        re.search(pattern, text, flags=re.IGNORECASE)
    )


def _apply_placeholders(ws, mapping, project_name, style, page_idx=None, total_pages=None):
    """แทนที่ {{TAG}} ทุกเซลล์ในชีต (ไม่สนตัวพิมพ์เล็ก/ใหญ่ และเว้นวรรคในปีกกาได้)"""
    for row in ws.iter_rows():
        for cell in row:
            if type(cell).__name__ == "MergedCell" or cell.value is None:
                continue
            val = str(cell.value)
            changed = False

            if page_idx is not None and "แผ่นที่" in val and "ของจำนวน" in val:
                val = f"แผ่นที่                {page_idx + 1}          ของจำนวน             {total_pages}           แผ่น"
                changed = True

            val, hit = _sub("PROJECT_NAME", project_name, val)
            if hit:
                changed = True
                _style_project_cell(ws, cell, project_name, style)
            for key, target in mapping.items():
                val, hit = _sub(key, target, val)
                changed = changed or hit
            if changed:
                cell.value = val


def _style_project_cell(ws, cell, project_name, style):
    n = len(str(project_name))
    if style == "fourcolor":
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True, shrink_to_fit=True)
        font = cell.font
        name = font.name if font and font.name else "Angsana New"
        bold = font.bold if font else False
        for limit, size, height in ((80, 10, 40), (50, 12, 32), (30, 14, 26)):
            if n > limit:
                cell.font = Font(name=name, size=size, bold=bold)
                ws.row_dimensions[cell.row].height = height
                break
    else:
        align = cell.alignment
        cell.alignment = Alignment(
            horizontal=align.horizontal or "left", vertical=align.vertical or "center", wrap_text=True
        )
        if n > 90:
            ws.row_dimensions[cell.row].height = 55
        elif n > 45:
            ws.row_dimensions[cell.row].height = 42


def _to_bytes_io(wb):
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# ---------------------------------------------------------------- สี่สี
def generate_fourcolor_excel(
    template_path, receiver, receiver_sub, items, total_amount,
    project_name="", department="", budget_type="", parcel_no="", extra=None,
):
    items = normalize_items(items)
    wb = openpyxl.load_workbook(template_path)
    ws0 = wb[FOURCOLOR_SHEET] if FOURCOLOR_SHEET in wb.sheetnames else wb.active
    mapping = build_mapping(receiver, receiver_sub, total_amount, department, budget_type, parcel_no, extra)

    n_items = len(items)

    # จดสไตล์ของแถวต้นแบบ "ก่อน" แก้ไขใดๆ และสร้างชีตทุกแผ่นจากต้นแบบที่ยังสะอาด
    styles = {}
    for r in range(FC_START_ROW, FC_END_ROW + 1):
        for c in range(1, FC_COLS + 1):
            cell = ws0.cell(row=r, column=c)
            styles[(r, c)] = (copy(cell.font), copy(cell.border))

    # ชื่อรายการยาว: แถวขยายสูงตามจำนวนบรรทัด และแบ่งแผ่นตามความสูงรวม (ไม่ใช่นับแค่ 19 รายการ) กันพิมพ์ล้นหน้า
    name_w, name_pt = col_width(ws0, 3), styles[(FC_START_ROW, 3)][0].sz or 14
    lines = [estimate_lines(n, name_w, name_pt) for n in items["name"]]
    pages = pack_pages(lines)
    total_pages = len(pages)
    sheets = [ws0] + [wb.copy_worksheet(ws0) for _ in range(total_pages - 1)]
    for i, ws in enumerate(sheets):
        ws.title = FOURCOLOR_SHEET if total_pages == 1 else f"{FOURCOLOR_SHEET}_{i + 1}"

    def blank_border(row, col):
        border = copy(styles[(row, col)][1])
        border.diagonal = None
        border.diagonalUp = False
        border.diagonalDown = False
        return border

    for page_idx, ws in enumerate(sheets):
        start, end = pages[page_idx]
        page = items.iloc[start:end]
        row = FC_START_ROW

        for local_i, item in enumerate(page.itertuples(index=False)):
            ws.row_dimensions[row].height = ROW_H * lines[start + local_i]
            u_baht, u_sat = format_baht_satang(item.price_per_unit)
            t_baht, t_sat = format_baht_satang(item.total_price)
            _set(ws, row, 1, start + local_i + 1)
            _set(ws, row, 3, item.name)
            _set(ws, row, 4, "ป")
            _set(ws, row, 5, item.unit)
            _set(ws, row, 6, _qty(item.quantity))
            _put_baht_satang(ws, row, 8, u_baht, 9, u_sat)
            _put_baht_satang(ws, row, 10, t_baht, 11, t_sat)

            for col in range(1, FC_COLS + 1):
                cell = _real_cell(ws, row, col)
                font, border = styles[(row, col)]
                cell.font = copy(font)
                cell.border = copy(border)
            diag = copy(styles[(row, 7)][1])
            diag.diagonal = Side(style="thin")
            diag.diagonalUp = True
            _real_cell(ws, row, 7).border = diag

            for col in (8, 9, 10, 11):  # ราคา/สตางค์: อยู่กึ่งกลางแนวตั้งเมื่อแถวสูงหลายบรรทัด (คงแนวนอนตามเทมเพลต)
                price_cell = _real_cell(ws, row, col)
                price_cell.alignment = Alignment(horizontal=price_cell.alignment.horizontal, vertical="center")
            _real_cell(ws, row, 1).alignment = _center()
            _real_cell(ws, row, 3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            for col in (4, 5, 6):
                _real_cell(ws, row, col).alignment = _center()
            row += 1

        # แถว "หมดรายการ" (เฉพาะแผ่นสุดท้าย) และแถวว่างที่เหลือ
        # ความสูงรวมของแผ่นคงที่: แถวรายการสูงขึ้นเท่าไร แถวว่างที่เหลือบีบลงเท่านั้น (แถวว่างเต็มที่ 1 บรรทัด)
        is_last = page_idx == total_pages - 1
        first_blank = True
        rest = FC_END_ROW - row + 1
        pool = max(ROW_H * ITEMS_PER_PAGE - ROW_H * sum(lines[start:end]), 0.0)
        while row <= FC_END_ROW:
            if is_last and first_blank:
                blank_h = min(ROW_H, pool)
            else:
                blank_h = min(ROW_H, pool / max(rest, 1))
            pool = max(pool - blank_h, 0.0)
            rest -= 1
            if blank_h < 1.0:      # แผ่นเต็มด้วยแถวสูง: ซ่อนแถวว่างที่เหลือ ความสูงรวมต่อแผ่นจะได้ไม่เกิน
                ws.row_dimensions[row].hidden = True
                ws.row_dimensions[row].height = 1
            else:
                ws.row_dimensions[row].height = blank_h
            for col in range(1, FC_COLS + 1):
                _real_cell(ws, row, col).border = blank_border(row, col)
                if col == 7:
                    continue
                if is_last and first_blank and col == 3:
                    cell = _set(ws, row, col, "หมดรายการ")
                    cell.font = Font(name="Angsana New", size=14, bold=True)
                    cell.alignment = _center()
                else:
                    _set(ws, row, col, "")
            first_blank = False
            row += 1

        # สรุปท้ายแผ่น: เป็นตัวเลขจริง (รวมสตางค์) ไม่ใช้สูตรรวมเฉพาะส่วนบาทเหมือนเดิม
        page_total = float(page["total_price"].sum())
        cumulative = float(items["total_price"].iloc[:end].sum())
        p_baht, p_sat = format_baht_satang(page_total)
        c_baht, c_sat = format_baht_satang(cumulative)
        sum_row, grand_row = FC_END_ROW + 1, FC_END_ROW + 2
        _set(ws, sum_row, 4, "แผ่นนี้")
        _put_baht_satang(ws, sum_row, 10, p_baht, 11, p_sat, force_int=True)
        _set(ws, grand_row, 4, "รวมทั้งสิ้น")
        _set(ws, grand_row, 6, bahttext(cumulative))
        _put_baht_satang(ws, grand_row, 10, c_baht, 11, c_sat, force_int=True)

        _apply_placeholders(ws, mapping, project_name, "fourcolor", page_idx, total_pages)
        ws.print_area = f"A1:{get_column_letter(FC_COLS)}{ws.max_row}"

    return _to_bytes_io(wb)


# ---------------------------------------------------------------- Space
def _find_item_row(ws):
    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(row=r, column=1).value or "")
        c2 = str(ws.cell(row=r, column=2).value or "")
        if "{% for item in items %}" in c1 or "{{item.name}}" in c2:
            return r
    return None


def _fill_space_rows(ws, start_row, items):
    thin = Border(left=Side(style="thin"), right=Side(style="thin"), top=Side(style="thin"), bottom=Side(style="thin"))
    empty = Border()
    is_space_sheet = ws.title == "Space"
    max_cols = 4 if is_space_sheet else 8
    n_items = len(items)

    if n_items == 0:  # ไม่มีรายการ: เคลียร์แท็กต้นแบบ ไม่ขยับแถว
        for c in range(1, max_cols + 1):
            _set(ws, start_row, c, None)
        return

    tpl = {}
    for c in range(1, max_cols + 1):
        src = ws.cell(row=start_row, column=c)
        tpl[c] = (copy(src.font), copy(src.alignment))

    # ชื่อรายการยาว: ตัดบรรทัดในช่อง + ขยายความสูงแถว + แบ่งแผ่นตามความสูง
    base_h = ws.row_dimensions[start_row].height
    name_w = col_width(ws, 2) if is_space_sheet else sum(col_width(ws, c) for c in (2, 3, 4))
    name_pt = tpl[2][0].sz or 14
    lines = [estimate_lines(n, name_w, name_pt) for n in items["name"]]
    per_line = max(base_h or 0, name_pt * 1.4, 15)
    pages = pack_pages(lines)
    break_after = {end - 1 for _, end in pages[:-1]}

    # เลื่อนเซลล์ที่ merge อยู่ใต้แถวต้นแบบลงตามจำนวนแถวที่เพิ่ม
    shifted = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in ws.merged_cells.ranges if r.min_row > start_row]
    for r in [r for r in list(ws.merged_cells.ranges) if r.min_row > start_row]:
        ws.unmerge_cells(str(r))
    page_breaks = len(pages) - 1
    shift = (n_items - 1) + page_breaks * 2
    if shift > 0:
        ws.insert_rows(start_row + 1, amount=shift)
    for min_r, min_c, max_r, max_c in shifted:
        ws.merge_cells(start_row=min_r + shift, start_column=min_c, end_row=max_r + shift, end_column=max_c)

    row, page_no = start_row, 1
    for idx, item in enumerate(items.itertuples(index=False)):
        if is_space_sheet:
            values = {1: idx + 1, 2: item.name, 3: _qty(item.quantity), 4: item.unit}
            centered = (1, 3, 4)
            cols = range(1, 5)
        else:
            ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
            values = {1: idx + 1, 2: item.name, 5: _qty(item.quantity), 7: item.unit}
            centered = (1, 5, 7)
            cols = range(1, 9)
        for col, val in values.items():
            ws.cell(row=row, column=col, value=val)
        for col in cols:
            cell = ws.cell(row=row, column=col)
            cell.border = thin
            if col in tpl:
                cell.font = copy(tpl[col][0])
                if is_space_sheet:
                    cell.alignment = copy(tpl[col][1])
        for col in centered:
            ws.cell(row=row, column=col).alignment = Alignment(horizontal="center", vertical="center")
        name_cell = ws.cell(row=row, column=2)
        name_cell.alignment = Alignment(horizontal=name_cell.alignment.horizontal or "left", vertical="center", wrap_text=True)
        if lines[idx] > 1:
            ws.row_dimensions[row].height = per_line * lines[idx]

        if idx in break_after:
            row += 1
            for col in range(1, max_cols + 1):
                ws.cell(row=row, column=col).border = empty
            row += 1
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_cols)
            cont = ws.cell(row=row, column=1)
            page_no += 1
            cont.value = f"(ต่อแผ่น {page_no})"
            cont.alignment = Alignment(horizontal="right", vertical="center")
            for col in range(1, max_cols + 1):
                ws.cell(row=row, column=col).border = empty
            font = copy(tpl[1][0])
            font.italic = True
            font.bold = True
            cont.font = font
            ws.row_breaks.append(Break(id=row))
        row += 1


def _simple_space_workbook(items):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "รายการพัสดุและสเปค"
    ws.append(["ลำดับ", "รายการพัสดุ / รายละเอียดสเปค", "จำนวน", "หน่วย"])
    for idx, it in enumerate(items.itertuples(index=False), start=1):
        ws.append([idx, it.name, _qty(it.quantity), it.unit])
    return _to_bytes_io(wb)


def generate_space_excel(
    template_path, items, total_amount=0.0, project_name="", department="",
    budget_type="", parcel_no="", receiver="", receiver_sub="", default_unit="รายการ", extra=None,
):
    items = normalize_items(items, default_unit=default_unit)
    if not template_path or not os.path.exists(template_path):
        return _simple_space_workbook(items)

    wb = openpyxl.load_workbook(template_path)
    mapping = build_mapping(receiver, receiver_sub, total_amount, department, budget_type, parcel_no, extra)
    for ws in wb.worksheets:
        start_row = _find_item_row(ws)
        if start_row:
            _fill_space_rows(ws, start_row, items)
        _apply_placeholders(ws, mapping, project_name, "space")
        ws.print_area = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    return _to_bytes_io(wb)
