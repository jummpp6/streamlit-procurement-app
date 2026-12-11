"""หน้าฟอร์มเดียวสำหรับทั้ง "จัดซื้อ" และ "จัดจ้าง" (ต่างกันที่ค่าใน modes.py)"""
import datetime
import io
import os
import re
import zipfile

import pandas as pd
import streamlit as st

from data_update import update_data_dialog
from data_store import (
    last_job_exists, load_last_job, load_shops_data, load_teacher_data,
    save_last_job, shop_details, shop_names,
)
from doc_processor import find_leftover_tags, process_docx
from excel_docs import find_template, generate_fourcolor_excel, generate_space_excel, normalize_items
from invoice_ui import render_scanner
from modes import Mode
from replacements import build_replacements
from shop_dialogs import add_shop_dialog, edit_shop_dialog
from utils import (
    add_business_days, bahttext, fiscal_year_be, format_thai_date, parse_int, parse_number,
    safe_filename, sanitize_parcel_no, to_thai_num,
)
from ui_parts import hero, kv_card, section_header, section_header_text, stepper, status_html
from validation import validate_form
from widgets import date_input_th, name_picker, person_inputs

BUDGET_SOURCES = ["บกศ. (เงินรายได้สถานศึกษา)", "เงินอุดหนุน", "งปม. (เงินงบประมาณ)"]
_AUTO_NAMES = {"dept", "budget_source", "sub_grant", "sub_budget", "buy_count_select", "check_count_select"}


# ------------------------------------------------------------------ สถานะ/ค่าเริ่มต้น
def _is_auto_key(mode_key, key):
    """ค่าที่จำให้อัตโนมัติทุกครั้ง: แผนก, แหล่งเงิน, กรรมการ (ไม่รวมโครงการ/ร้านค้า/ตัวเลข)"""
    name = key[len(mode_key) + 1:]
    return name in _AUTO_NAMES or name.startswith(("buy", "check", "director", "head", "deputy"))


def _ensure_defaults(m):
    k = f"{m.key}__defaults"
    if k not in st.session_state:
        saved = load_last_job(m.key)
        st.session_state[k] = {a: b for a, b in saved.items() if _is_auto_key(m.key, a)}


def _d(m, name, fallback=""):
    return st.session_state.get(f"{m.key}__defaults", {}).get(f"{m.key}_{name}", fallback)


def _clear_widget_state(m):
    prefix = f"{m.key}_"
    for k in [k for k in list(st.session_state.keys())
              if isinstance(k, str) and k.startswith(prefix) and not k.startswith(f"{m.key}__")]:
        del st.session_state[k]


def _reset_form(m):
    _clear_widget_state(m)
    saved = load_last_job(m.key)
    st.session_state[f"{m.key}__defaults"] = {a: b for a, b in saved.items() if _is_auto_key(m.key, a)}
    st.session_state["_flash"] = "ล้างข้อมูลแล้ว (คงค่าแผนก/แหล่งเงิน/กรรมการล่าสุดไว้)"


def _load_last_job(m):
    data = load_last_job(m.key)
    if not data:
        st.session_state["_flash"] = "ยังไม่มีข้อมูลงานล่าสุด"
        return
    _clear_widget_state(m)
    st.session_state[f"{m.key}__defaults"] = data
    st.session_state["_flash"] = "ดึงข้อมูลงานล่าสุดแล้ว (เลขที่เอกสารไม่ถูกคัดลอก)"


def _sanitize_parcel(key):
    st.session_state[key] = sanitize_parcel_no(st.session_state.get(key, ""))


# ------------------------------------------------------------------ ส่วนต่างๆ ของฟอร์ม
def _top_bar(m):
    c1, c2, c3 = st.columns([1, 2, 1], gap="medium")
    with c1:
        if st.button("⬅️ กลับหน้าหลัก", use_container_width=True, key=f"{m.key}_btn_back"):
            st.session_state.page = "home"
            st.rerun()
    with c2:
        key = f"{m.key}_parcel_no"
        parcel_no = st.text_input("เลขพัสดุ", placeholder="เลขพัสดุ เช่น 317-69 หรือ 111-69 (ใช้ตั้งชื่อไฟล์)",
                                  key=key, label_visibility="collapsed",
                                  on_change=_sanitize_parcel, args=(key,))
    with c3:
        st.button("📋 ดึงข้อมูลงานล่าสุด", use_container_width=True, key=f"{m.key}_load_btn",
                  on_click=_load_last_job, args=(m,), disabled=not last_job_exists(m.key),
                  help="เติมฟอร์มด้วยข้อมูลของงานที่สร้างครั้งล่าสุด (ยกเว้นเลขที่เอกสาร/วันที่)")
    return parcel_no


def _budget_source(m):
    """เลือกแหล่งเงินงบประมาณ (+ช่องรายละเอียด) -> ข้อความแหล่งเงินสำหรับใส่เอกสาร"""
    p = m.key
    want = _d(m, "budget_source", BUDGET_SOURCES[0])
    source = st.radio("แหล่งเงินงบประมาณ", BUDGET_SOURCES,
                      index=BUDGET_SOURCES.index(want) if want in BUDGET_SOURCES else 0,
                      key=f"{p}_budget_source")
    budget_type_text = ""
    if source == BUDGET_SOURCES[0]:
        budget_type_text = "เงินรายได้ของสถานศึกษา (บกศ.)"
    elif source == BUDGET_SOURCES[1]:
        detail = st.text_input("ระบุรายละเอียดเงินอุดหนุน", value=_d(m, "sub_grant", "กิจกรรมพัฒนาผู้เรียน"),
                               placeholder="ตัวอย่าง: ค่ากิจกรรมพัฒนาผู้เรียน / ค่าเรียนฟรี 15 ปี",
                               key=f"{p}_sub_grant")
        budget_type_text = f"เงินอุดหนุน {detail}"
    else:
        detail = st.text_input("ระบุรายละเอียดเงินงบประมาณ", value=_d(m, "sub_budget", "เงินอุดหนุน"),
                               placeholder="ตัวอย่าง: งบอุดหนุน / งบดำเนินงาน", key=f"{p}_sub_budget")
        budget_type_text = f"เงินงบประมาณ {detail}"
    return budget_type_text


def _section_main(m):
    p = m.key
    section_header(1, f"ข้อมูลการ{m.action} (หน้า ส.1)", "ข้อมูลหลักของโครงการ วงเงิน และแหล่งเงินงบประมาณ")
    col1, col2 = st.columns(2, gap="large")
    with col1:
        project_name = st.text_input(m.project_label, value=_d(m, "project_name"),
                                     placeholder=m.project_placeholder, key=f"{p}_project_name")
        budget = st.text_input(m.budget_label, value=_d(m, "budget"),
                               placeholder=m.budget_placeholder, key=f"{p}_budget")
        budget_num = parse_number(budget)
        budget_text = bahttext(budget_num) if budget_num is not None else budget
        if budget.strip():
            st.info(f"💡 **แปลงเป็นตัวหนังสืออัตโนมัติ:** {budget_text}")
        item_count_raw = st.text_input(m.count_label, value=_d(m, "item_count"),
                                       placeholder=m.count_placeholder, key=f"{p}_item_count")

        budget_type_text = _budget_source(m)
    with col2:
        department = st.text_input("งาน หรือ แผนกวิชาที่จัดทำ", value=_d(m, "dept"), key=f"{p}_dept",
                                   placeholder="ตัวอย่าง: แผนกวิชาช่างยนต์ / งานกิจกรรมนักเรียนนักศึกษา")
        doc_date = date_input_th("วันที่เอกสาร (หน้า ส.1)", datetime.date.today(), f"{p}_doc_date")
        if doc_date:
            st.caption(f"📆 ปีงบประมาณ {to_thai_num(fiscal_year_be(doc_date))} (คำนวณอัตโนมัติจากวันที่ ส.1)")
        doc_no = st.text_input("เลขที่คำสั่ง", placeholder=f"ตัวอย่าง: {m.example_no}", key=f"{p}_doc_no")
        doc_no_save = st.text_input("เลขที่บันทึก", placeholder="ตัวอย่าง: " + m.example_no.split("/")[0],
                                    key=f"{p}_doc_save")
    return dict(project_name=project_name, budget=budget, budget_num=budget_num, budget_text=budget_text,
                item_count_raw=item_count_raw, max_items=parse_int(item_count_raw),
                budget_type_text=budget_type_text, department=department,
                doc_date=doc_date, doc_no=doc_no, doc_no_save=doc_no_save)


def _section_committee(m, person_options, acad_by_name):
    p = m.key
    defaults = st.session_state.get(f"{p}__defaults", {})
    section_header_text(m.committee_title, "เลือกรายชื่อจากไฟล์ครู ระบบเติมวิทยฐานะให้อัตโนมัติ")
    _, upd_col = st.columns([3, 1])
    with upd_col:
        if st.button("🔄 อัปเดตรายชื่อครู", use_container_width=True, key=f"{p}_btn_update_teachers",
                     help="อัปโหลดไฟล์ Excel รายชื่อครู/ร้านค้าใหม่"):
            update_data_dialog()
    st.markdown("##### ✍️ ผู้ลงนามประจำหน่วยงาน")
    sign_cols = st.columns(3 if m.has_price else 2, gap="large")
    with sign_cols[0]:
        director = name_picker("ผู้อำนวยการ", f"{p}_director", defaults, person_options)
    with sign_cols[1]:
        head = name_picker("หัวหน้างานพัสดุ", f"{p}_head", defaults, person_options)
    deputy = ""
    if m.has_price:   # ใช้กับเทมเพลตสี่สี ({{DEPUTY_RESOURCES_NAME}})
        with sign_cols[2]:
            deputy = name_picker("รองผู้อำนวยการฝ่ายทรัพยากร", f"{p}_deputy", defaults, person_options)

    n1, n2 = st.columns(2, gap="large")
    counts = [1, 2, 3]
    want_b, want_c = _d(m, "buy_count_select", 3), _d(m, "check_count_select", 3)
    buy_count = n1.selectbox(f"จำนวนกรรมการ{m.action}", counts, key=f"{p}_buy_count_select",
                             index=counts.index(want_b) if want_b in counts else 2)
    check_count = n2.selectbox("จำนวนกรรมการตรวจรับ", counts, key=f"{p}_check_count_select",
                               index=counts.index(want_c) if want_c in counts else 2)

    st.markdown(f"##### {m.committee_buy_title}")
    buy_persons = []
    with st.container(border=True):
        for i in range(3):
            if i < buy_count:
                pos_default = "ประธานกรรมการฯ" if i == 0 else "กรรมการฯ"
                d = {**defaults}
                d.setdefault(f"{p}_buy{i + 1}_pos", pos_default)
                buy_persons.append(person_inputs(f"{m.action} {i + 1}", f"{p}_buy{i + 1}", d,
                                                 person_options, acad_by_name))
            else:
                buy_persons.append(("", "", ""))

    st.markdown(f"##### {m.committee_check_title}")
    check_persons = []
    first_positions = [m.inspector_single] if check_count == 1 else ["ประธานกรรมการฯ", "กรรมการฯ", "กรรมการและเลขานุการฯ"]
    with st.container(border=True):
        for i in range(3):
            if i < check_count:
                d = {**defaults}
                d.setdefault(f"{p}_check{i + 1}_pos", first_positions[0] if i == 0 else "กรรมการฯ")
                check_persons.append(person_inputs(f"ตรวจรับ {i + 1}", f"{p}_check{i + 1}", d,
                                                   person_options, acad_by_name,
                                                   positions=first_positions if i == 0 else None))
            else:
                check_persons.append(("", "", ""))
    return buy_count, check_count, buy_persons, check_persons, director, head, deputy


def _section_vendors(m, df_shops, names, item_count_raw):
    p = m.key
    section_header(3, "บันทึกรายงานผลการพิจารณา", f"เลือก{m.vendor}และวงเงินที่ได้รับการพิจารณา (เพิ่ม/แก้ไข{m.vendor}ได้ที่ปุ่มด้านขวา)")
    t1, t2, t3, t4 = st.columns([1.2, 1, 1, 1], gap="small")
    report_date = None
    with t1:
        report_date = date_input_th("วันที่รายงานผล", datetime.date.today(), f"{p}_date_report")
    want_n = _d(m, "shop_count_select", 1)
    shop_count = t2.selectbox(f"จำนวน{m.vendor}/บริษัท", [1, 2, 3, 4], key=f"{p}_shop_count_select",
                              index=[1, 2, 3, 4].index(want_n) if want_n in (1, 2, 3, 4) else 0)
    with t3:
        st.markdown('<div class="btn-spacer"></div>', unsafe_allow_html=True)
        if st.button(f"➕ เพิ่ม{m.vendor}", use_container_width=True, key=f"{p}_btn_add_shop"):
            add_shop_dialog(m.vendor)
    with t4:
        st.markdown('<div class="btn-spacer"></div>', unsafe_allow_html=True)
        if st.button("✏️ แก้ไขร้าน", use_container_width=True, key=f"{p}_btn_edit_shop"):
            edit_shop_dialog(names, m.vendor)

    ratios = [3, 2, 1, 5]
    h = st.columns(ratios, gap="small")
    for col, text in zip(h, [f"ชื่อ{m.vendor}", "วงเงิน", "จำนวน", f"รายละเอียด{m.vendor}"]):
        col.caption(f"**{text}**")

    vendors = []
    for i in range(4):
        raw = dict(name="", addr="", phone="", tax="", budget_mid="", count="")
        if i < shop_count:
            c1, c2, c3, c4 = st.columns(ratios, gap="small")
            with c1:
                want = _d(m, f"selected_vendor_name_{i + 1}")
                raw["name"] = st.selectbox(f"{m.vendor} {i + 1}", options=names,
                                           index=(names.index(want) if want in names else 0) if names else None,
                                           key=f"{p}_selected_vendor_name_{i + 1}", label_visibility="collapsed") or ""
            with c2:
                raw["budget_mid"] = st.text_input(f"วงเงิน {i + 1}", value=_d(m, f"budget_mid_{i + 1}"),
                                                  placeholder=f"วงเงินของ{m.vendor}ที่ {i + 1}",
                                                  key=f"{p}_budget_mid_{i + 1}", label_visibility="collapsed")
            with c3:
                only_one = shop_count == 1
                typed = st.text_input(f"จำนวน {i + 1}", value=_d(m, f"item_count_{i + 1}"),
                                      placeholder=item_count_raw if only_one else "",
                                      key=f"{p}_item_count_{i + 1}", label_visibility="collapsed")
                # มีร้านเดียว: เว้นว่างไว้ = เท่ากับจำนวนรายการทั้งหมด
                raw["count"] = typed.strip() or (item_count_raw if only_one else "")
            with c4:
                raw["addr"], raw["phone"], raw["tax"] = shop_details(df_shops, raw["name"])
                lines = []
                if raw["addr"]:
                    lines.append(f"ที่อยู่: {raw['addr']}")
                if raw["phone"]:
                    lines.append(f"โทร: {raw['phone']}")
                if raw["tax"]:
                    lines.append(f"เลขภาษี: {raw['tax']}")
                if not raw["name"]:
                    detail = ""
                elif not lines:
                    detail = "ไม่มีข้อมูลเพิ่มเติม"
                else:
                    detail = "\n".join(lines)
                st.text_area(f"รายละเอียด {i + 1}", value=detail, disabled=True, height=80,
                             label_visibility="collapsed")
        vendors.append(raw)
    return report_date, shop_count, vendors


def _section_orders(m, report_date):
    p = m.key
    section_header_text(m.order_title)
    c1, c2 = st.columns(2, gap="large")
    submit_no = c1.text_input("เลขที่ข้อตกลง", placeholder=f"ตัวอย่าง: {m.example_no}", key=f"{p}_submit_no")
    with c2:
        order_date = date_input_th(m.order_date_label, add_business_days(report_date, m.order_lead_days),
                                   f"{p}_date_order_input")
    st.write("")
    section_header_text(m.check_title)
    check_date = date_input_th("วันที่ตรวจรับ", datetime.date.today(), f"{p}_check_date")
    return submit_no, order_date, check_date


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _apply_scan_items(p, df, replace, with_price):
    """ใส่ผลสแกนลงตาราง (แทนที่ หรือต่อท้าย) แล้วรีเซ็ตตัวแก้ไขให้แสดงข้อมูลใหม่"""
    cols = ["name", "quantity", "unit"] + (["price_per_unit"] if with_price else [])
    new = df.reindex(columns=cols)
    if not replace:
        old = st.session_state.get(f"{p}_items_saved")
        if isinstance(old, pd.DataFrame) and not normalize_items(old).empty:
            new = pd.concat([normalize_items(old)[cols], new], ignore_index=True)
    st.session_state[f"{p}_items_init"] = new
    st.session_state.pop(f"{p}_items_editor", None)


def _pick_person(label, key, names, default):
    """เลือกชื่อจากรายชื่อครู (ไม่มีไฟล์รายชื่อก็พิมพ์เอง)"""
    if names:
        options = [""] + names
        return st.selectbox(label, options, index=options.index(default) if default in options else 0, key=key,
                            format_func=lambda x: "— เลือกจากรายชื่อครู —" if x == "" else x)
    return st.text_input(label, value=default or "", key=key)


@st.cache_data(show_spinner=False, max_entries=8)
def _build_excels(records, receiver, receiver_sub, total, project_name, department, budget_type,
                  parcel_no, fc_path, fc_mtime, sp_path, sp_mtime, extra_items=()):
    """สร้าง Excel สี่สี + Space จากตารางเดียว (แคชไว้ ไม่สร้างซ้ำถ้าข้อมูลไม่เปลี่ยน)"""
    items, extra = pd.DataFrame(records), dict(extra_items)
    fc = generate_fourcolor_excel(fc_path, receiver, receiver_sub, items, total, project_name=project_name,
                                  department=department, budget_type=budget_type, parcel_no=parcel_no, extra=extra)
    sp = generate_space_excel(sp_path, items, total, project_name=project_name, department=department,
                              budget_type=budget_type, parcel_no=parcel_no, receiver=receiver,
                              receiver_sub=receiver_sub, extra=extra)
    return fc.getvalue(), sp.getvalue()


def _section_items(m, person_options, check_persons, budget_num, show_budget_warning=True):
    """ตารางรายการสินค้า/ขอบเขตงานในหน้า (แทนป๊อปอัปเดิม) -> (ตารางรายการ, (ผู้รับหลัก, ผู้รับแทน), ผลรวมราคา, ตรงวงเงินไหม)"""
    p = m.key
    if m.has_price:
        section_header(6 if m.key != "fourcolor" else 2, "รายการสินค้า (เอกสารสี่สี / คุณลักษณะ)",
                       "กรอกหรือสแกนรายการสินค้า จำนวน และราคา ระบบสร้างเอกสารสี่สีและรายละเอียดคุณลักษณะจากตารางนี้")
    else:
        section_header(6, "รายละเอียดรายการพัสดุและสเปค",
                       "กำหนดรายการพัสดุหรือขอบเขตงานจ้าง ระบบจะสร้างไฟล์ Excel ข้อกำหนดการจ้าง (Space) พร้อมชุดเอกสาร")
    receivers = ("", "")
    if m.has_price:
        names = [n for n in person_options if n]
        picked = [x[0] for x in check_persons if x[0]]
        c1, c2 = st.columns(2, gap="large")
        with c1:
            recv = _pick_person("ผู้รับพัสดุ (หลัก)", f"{p}_items_recv", names, picked[0] if picked else "")
        with c2:
            recv_sub = _pick_person("ผู้รับพัสดุแทน", f"{p}_items_recv_sub", names, picked[1] if len(picked) > 1 else "")
        receivers = (recv, recv_sub)

    init_key = f"{p}_items_init"
    if init_key not in st.session_state:
        row = {"name": "", "quantity": 1.0, "unit": m.default_unit}
        if m.has_price:
            row["price_per_unit"] = 0.0
        st.session_state[init_key] = pd.DataFrame([row])
    render_scanner(p, m.has_price, m.default_unit, lambda df, replace: _apply_scan_items(p, df, replace, m.has_price))

    cfg = {
        "name": st.column_config.TextColumn("รายการ" if m.has_price else "รายการพัสดุ / รายละเอียดสเปค / ขอบเขตงาน",
                                            width="large"),
        "quantity": st.column_config.NumberColumn("จำนวน", min_value=0.0),
        "unit": st.column_config.TextColumn("หน่วยนับ"),
    }
    if m.has_price:
        cfg["price_per_unit"] = st.column_config.NumberColumn("ราคาต่อหน่วย (บาท)", min_value=0.0, step=0.01, format="%.2f")
    edited = st.data_editor(st.session_state[init_key], num_rows="dynamic", use_container_width=True, hide_index=True,
                            key=f"{p}_items_editor", column_config=cfg)
    st.session_state[f"{p}_items_saved"] = pd.DataFrame(edited).copy()   # จำไว้ใช้ตอน "เพิ่มต่อท้าย"
    items_df = normalize_items(edited, default_unit=m.default_unit)

    total, matched = 0.0, True
    if m.has_price:
        total = float(items_df["total_price"].sum()) if not items_df.empty else 0.0
        has_budget = bool(budget_num and budget_num > 0)
        matched = abs(total - budget_num) < 0.01 if has_budget else True
        if items_df.empty:
            st.caption("ยังไม่มีรายการ — กรอกในตารางด้านบนหรือสแกนจากใบส่งสินค้า")
        else:
            st.info(f"💰 ราคารวมในตาราง {total:,.2f} บาท ({len(items_df)} รายการ)")
            if has_budget and matched:
                st.success(f"✅ ตรงกับวงเงิน {budget_num:,.2f} บาท")
            elif has_budget:
                diff = total - budget_num
                st.warning(f"⚠️ ไม่ตรงกับวงเงิน {budget_num:,.2f} บาท (ต่าง {diff:+,.2f}) — "
                           "ต้องตรงกันก่อนจึงดาวน์โหลดเอกสารสี่สี/คุณลักษณะได้")
            elif show_budget_warning:
                st.warning("ยังไม่ได้กรอกวงเงินด้านบน จึงยังเทียบราคารวมไม่ได้")
    return items_df, receivers, total, matched


def _items_downloads(m, items_df, receivers, total, matched, main, parcel_no, director, head, deputy=""):
    """ปุ่มดาวน์โหลดเอกสารสี่สี / รายละเอียดคุณลักษณะ (แยกปุ่ม) — เปิดใช้เมื่อมีรายการและราคารวมตรงวงเงิน"""
    p = m.key
    fc_path, sp_path = find_template("fourcolor_template.xlsx"), find_template("space.xlsx")
    if not (fc_path and sp_path):
        st.error("⚠️ ไม่พบไฟล์เทมเพลต fourcolor_template.xlsx หรือ space.xlsx (วางไว้โฟลเดอร์หลักหรือ templates_4color/)")
        return
    st.markdown("**ดาวน์โหลดเอกสารจากตารางนี้**")
    b1, b2 = st.columns(2, gap="medium")
    if items_df.empty or not matched:
        reason = "กรอกรายการอย่างน้อย 1 รายการก่อน" if items_df.empty else "ราคารวมในตารางต้องเท่ากับวงเงินจึงจะดาวน์โหลดได้"
        with b1:
            st.button("📥 เอกสารสี่สี", disabled=True, use_container_width=True, help=reason, key=f"{p}_dl_fc_off")
        with b2:
            st.button("📥 รายละเอียดคุณลักษณะ", disabled=True, use_container_width=True, help=reason, key=f"{p}_dl_sp_off")
        return
    extra = _extra_vars(dict(main, director_name=director, head_name=head, deputy_name=deputy))
    fc_bytes, sp_bytes = _build_excels(
        items_df.to_dict("records"), receivers[0], receivers[1], total, main["project_name"], main["department"],
        main["budget_type_text"], parcel_no, fc_path, os.path.getmtime(fc_path), sp_path, os.path.getmtime(sp_path),
        tuple(sorted(extra.items())))
    tag = safe_filename(parcel_no.strip() or (main["doc_no"].replace("/", "-") if main["doc_no"] else "ไม่ระบุเลข"))
    with b1:
        st.download_button("📥 เอกสารสี่สี", fc_bytes, file_name=f"เอกสารสี่สี_{tag}.xlsx", mime=XLSX_MIME, type="primary",
                           use_container_width=True, key=f"{p}_dl_fc")
    with b2:
        st.download_button("📥 รายละเอียดคุณลักษณะ", sp_bytes, file_name=f"เอกสารคุณลักษณะ_Space_{tag}.xlsx", mime=XLSX_MIME,
                           type="primary", use_container_width=True, key=f"{p}_dl_sp")


# ------------------------------------------------------------------ พรีวิว
def _section_preview(m, f, derived, shop_count, buy_count, check_count, buy_persons, check_persons, step):
    section_header(step, "ตรวจสอบข้อมูลสรุป (Preview)", "ตรวจความถูกต้องอีกครั้งก่อนสร้างเอกสาร")
    d, vendors = derived["dates"], derived["vendors"]
    over = bool(f["budget_num"] and derived["total_mid"] > f["budget_num"])
    cnt_over = f["max_items"] > 0 and derived["total_cnt"] > f["max_items"]

    c1 = [("โครงการ", f["project_name"]), ("งาน / แผนก", f["department"]),
          ("วงเงินงบประมาณ", derived["budget_with_text"] if f["budget"] else ""),
          ("แหล่งเงิน", f["budget_type_text"]),
          ("จำนวนรายการทั้งหมด", to_thai_num(f["item_count_raw"]) if f["item_count_raw"] else "")]
    if derived["total_mid"] > 0:
        c1.append((f"ราคากลางรวม ({shop_count} {m.vendor})",
                   f"{derived['fmt_total_mid']} บาท" + (" — สูงกว่าวงเงินงบประมาณ" if over else ""),
                   "bad" if over else ""))
    if cnt_over:
        c1.append(("จำนวนรายการรวมของทุกราย", f"{derived['fmt_total_cnt']} — เกินจำนวนทั้งหมด", "bad"))

    c2 = [("เลขพัสดุ (ใช้ตั้งชื่อไฟล์)", f["parcel_no"] or "ไม่ได้ระบุ (ใช้ชื่อไฟล์ตามต้นแบบ)", "" if f["parcel_no"] else "muted"),
          ("เลขที่คำสั่ง / ข้อตกลง", f"{to_thai_num(f['doc_no']) if f['doc_no'] else '-'} / {derived['sub_no_1'] or '-'}")]
    c2 += [(f"{m.vendor} {i + 1}", vendors[i]["name"]) for i in range(shop_count)]
    c2 += [("วันที่เอกสาร (ส.1)", d["doc"]), ("วันที่รายงานผล", d["report"]),
           (m.order_date_label, d["order"]), ("วันที่ตรวจรับ", d["check"])]

    c3 = [(m.committee_buy_title, "", "head")]
    c3 += [(f"{i + 1}. {x[2]}", x[0]) for i, x in enumerate(buy_persons[:buy_count])]
    c3 += [(m.committee_check_title, "", "head")]
    c3 += [(f"{i + 1}. {m.inspector_single if check_count == 1 and i == 0 else x[2]}", x[0])
           for i, x in enumerate(check_persons[:check_count])]

    col1, col2, col3 = st.columns(3, gap="medium")
    with col1:
        kv_card("📄 ข้อมูลโครงการ", c1)
    with col2:
        kv_card("🗂️ เอกสารและวันที่", c2)
    with col3:
        kv_card("👥 คณะกรรมการ", c3)


# ------------------------------------------------------------------ สร้างเอกสาร
def _rename_template(file_name, parcel_no):
    parcel_no = parcel_no.strip()
    return re.sub(r"\d+-\d+", lambda _m: parcel_no, file_name) if parcel_no else file_name


def _extra_vars(f):
    """ตัวแปรเพิ่มสำหรับไฟล์ Excel (ชื่อเดียวกับแท็ก Word)"""
    return {
        "FISCAL_YEAR": to_thai_num(fiscal_year_be(f["doc_date"])) if f.get("doc_date") else "",
        "DIRECTOR_NAME": f.get("director_name") or "",
        "PROCUREMENT_HEAD_NAME": f.get("head_name") or "",
        "DEPUTY_RESOURCES_NAME": f.get("deputy_name") or "",
    }


def _generate(m, f, replacements, template_files, shop_count, buy_count, check_count, items_df):
    zip_buf = io.BytesIO()
    files, leftovers = [], {}
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for file_name in template_files:
            stream = process_docx(os.path.join(m.template_dir, file_name), replacements,
                                  shop_count=shop_count, buy_count=buy_count, check_count=check_count)
            data = stream.getvalue()
            out_name = _rename_template(file_name, f["parcel_no"])
            zf.writestr(out_name, data)
            files.append(out_name)
            tags = find_leftover_tags(data)
            if tags:
                leftovers[out_name] = tags
        tag_no = f["parcel_no"].strip() or (f["doc_no"].replace("/", "-") if f["doc_no"] else "ไม่ระบุเลข")
        if m.excel_in_zip:
            xlsx = generate_space_excel(
                find_template("space.xlsx", first_in=(m.template_dir,)), items_df, total_amount=f["budget_num"] or 0.0,
                project_name=f["project_name"], department=f["department"], budget_type=f["budget_type_text"],
                parcel_no=f["parcel_no"], receiver=f["buy_persons"][0][0],
                receiver_sub=f["buy_persons"][1][0] if len(f["buy_persons"]) > 1 else "",
                default_unit=m.default_unit, extra=_extra_vars(f))
            name = f"เอกสารข้อกำหนดการจ้าง_Space_{safe_filename(tag_no)}.xlsx"
            zf.writestr(name, xlsx.getvalue())
            files.append(name)
    return {
        "zip": zip_buf.getvalue(), "files": files, "leftovers": leftovers,
        "name": f"{m.zip_prefix}_{safe_filename(f['project_name'])}_{safe_filename(tag_no)}.zip",
        "time": datetime.datetime.now().strftime("%H:%M:%S"),
    }


def _show_result(m):
    res = st.session_state.get(f"{m.key}_result")
    if not res:
        return
    st.success(f"🎉 สร้างชุดเอกสารสำเร็จ {len(res['files'])} ไฟล์ (เวลา {res['time']})")
    if res["leftovers"]:
        with st.expander("⚠️ พบแท็ก {{...}} ที่ไม่ถูกแทนที่ในเอกสาร (ตรวจเทมเพลต)", expanded=True):
            for name, tags in res["leftovers"].items():
                st.write(f"**{name}**: " + ", ".join(f"`{t}`" for t in tags))
    with st.expander("📂 รายการไฟล์ในชุดเอกสาร"):
        for name in res["files"]:
            st.text(f"  • {name}")
    st.download_button("📦 ดาวน์โหลดชุดเอกสาร (.zip)", data=res["zip"], file_name=res["name"],
                       mime="application/zip", use_container_width=True, key=f"{m.key}_btn_download")


# ------------------------------------------------------------------ หน้าหลัก
def render_page(m: Mode):
    _ensure_defaults(m)
    flash = st.session_state.pop("_flash", None)
    if flash:
        st.toast(flash, icon="✅")

    template_files = []
    if os.path.isdir(m.template_dir):
        template_files = sorted(f for f in os.listdir(m.template_dir) if f.endswith(".docx") and not f.startswith("~$"))
    else:
        os.makedirs(m.template_dir, exist_ok=True)

    extra = " + ไฟล์ Excel ข้อกำหนด" if m.excel_in_zip else ""
    hero(m.title, f"กรอกข้อมูลครั้งเดียว ระบบเติมชุดเอกสาร{m.action}ให้ครบ {len(template_files)} ฉบับ{extra}")
    parcel_no = _top_bar(m)
    status_slot = st.empty()  # แถบสถานะด้านบน อัปเดตเมื่อตรวจข้อมูลเสร็จ
    steps = ["ข้อมูลโครงการ", "กรรมการ", m.vendor, "ใบสั่ง", "ตรวจรับ"]  # เลขตรงกับหัวข้อแต่ละส่วน
    stepper(steps + ["รายการสินค้า", "ตรวจสอบ", "สร้างเอกสาร"])

    with st.container(border=True):
        main = _section_main(m)
    person_options, acad_by_name = load_teacher_data()
    with st.container(border=True):
        buy_count, check_count, buy_persons, check_persons, director, head, deputy = _section_committee(
            m, person_options, acad_by_name)

    df_shops = load_shops_data()
    names = shop_names(df_shops)
    with st.container(border=True):
        report_date, shop_count, vendors = _section_vendors(m, df_shops, names, main["item_count_raw"])
    with st.container(border=True):
        submit_no, order_date, check_date = _section_orders(m, report_date)

    with st.container(border=True):
        items_df, receivers, items_total, items_match = _section_items(m, person_options, check_persons,
                                                                        main["budget_num"])
        if m.has_price:
            _items_downloads(m, items_df, receivers, items_total, items_match, main, parcel_no, director, head, deputy)
    step = 7

    form = dict(main, parcel_no=parcel_no, submit_no=submit_no, report_date=report_date, order_date=order_date,
                check_date=check_date, shop_count=shop_count, buy_count=buy_count, check_count=check_count,
                vendors=vendors, buy_persons=buy_persons, check_persons=check_persons,
                director_name=director, head_name=head, deputy_name=deputy)
    replacements, derived = build_replacements(form, m)

    with st.container(border=True):
        _section_preview(m, form, derived, shop_count, buy_count, check_count, buy_persons, check_persons, step)

    errors, warnings = validate_form(
        vendor_word=m.vendor, project_name=form["project_name"], budget_raw=form["budget"],
        budget_num=form["budget_num"], department=form["department"], max_items=form["max_items"],
        shop_count=shop_count, vendors=vendors, total_mid=derived["total_mid"], total_cnt=derived["total_cnt"],
        buy_names=[x[0] for x in buy_persons[:buy_count]], check_names=[x[0] for x in check_persons[:check_count]],
        doc_no=form["doc_no"], submit_no=submit_no, template_count=len(template_files),
        item_count_raw=form["item_count_raw"], inline_items=True, items_count=len(items_df),
        director_name=director, head_name=head, items_total=items_total if m.has_price else None)
    status_slot.markdown(status_html(errors, warnings), unsafe_allow_html=True)

    with st.container(border=True):
        section_header(step + 1, f"สร้างเอกสาร{m.action}", "ตรวจรายการด้านล่างให้เรียบร้อยแล้วกดสร้างเอกสาร")
        if errors:
            st.error("โปรดแก้ไขรายการต่อไปนี้ก่อน:\n" + "\n".join(f"- {e}" for e in errors))
        if warnings:
            st.warning("ข้อควรตรวจสอบ (ยังสร้างเอกสารได้):\n" + "\n".join(f"- {w}" for w in warnings))
        a1, a2 = st.columns([1, 3], gap="small")
        with a1:
            st.button("🗑️ ล้างข้อมูล", use_container_width=True, key=f"{m.key}_reset_btn", on_click=_reset_form,
                      args=(m,), help="ล้างฟอร์ม (คงแผนก/แหล่งเงิน/กรรมการล่าสุดไว้)")
        with a2:
            go = st.button(f"🚀 สร้างเอกสาร{m.action}ทั้งหมด", type="primary", use_container_width=True,
                           key=f"{m.key}_submit_btn", disabled=bool(errors))
        if go:
            with st.spinner(f"กำลังประมวลผลเอกสาร{m.action}..."):
                st.session_state[f"{m.key}_result"] = _generate(
                    m, form, replacements, template_files, shop_count, buy_count, check_count, items_df)
            save_last_job(m.key, st.session_state)
        _show_result(m)
