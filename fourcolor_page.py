"""หน้า "เฉพาะเอกสารสี่สี / รายละเอียดคุณลักษณะ" — ไม่ต้องกรอกชุดจัดซื้อทั้งหมด
ใช้ตารางรายการสินค้า (สแกนจากใบส่งสินค้าได้) และปุ่มดาวน์โหลดแยก 2 ปุ่มชุดเดียวกับหน้าจัดซื้อ"""
import datetime

import streamlit as st

from data_store import load_teacher_data
from modes import FOURCOLOR
from procurement_page import _budget_source, _items_downloads, _sanitize_parcel, _section_items
from ui_parts import hero, section_header
from utils import fiscal_year_be, to_thai_num
from widgets import date_input_th, name_picker


def render_fourcolor_page():
    m = FOURCOLOR
    p = m.key
    flash = st.session_state.pop("_flash", None)
    if flash:
        st.toast(flash, icon="✅")
    hero(m.title, "กรอกข้อมูลโครงการและรายการสินค้า ระบบสร้างเอกสารสี่สีและรายละเอียดคุณลักษณะให้ โดยไม่ต้องกรอกชุดจัดซื้อทั้งหมด")

    c1, c2 = st.columns([1, 3], gap="medium")
    with c1:
        if st.button("⬅️ กลับหน้าหลัก", use_container_width=True, key=f"{p}_btn_back"):
            st.session_state.page = "home"
            st.rerun()
    with c2:
        key = f"{p}_parcel_no"
        parcel_no = st.text_input("เลขพัสดุ", placeholder="เลขพัสดุ เช่น 317-69 หรือ 111-69 (ใช้ตั้งชื่อไฟล์)", key=key,
                                  label_visibility="collapsed", on_change=_sanitize_parcel, args=(key,))

    person_options, _ = load_teacher_data()
    with st.container(border=True):
        section_header(1, "ข้อมูลโครงการ", "ข้อมูลที่จะพิมพ์ลงเอกสารสี่สีและรายละเอียดคุณลักษณะ")
        left, right = st.columns(2, gap="large")
        with left:
            project_name = st.text_input(m.project_label, placeholder=m.project_placeholder, key=f"{p}_project_name")
            department = st.text_input("งาน หรือ แผนกวิชาที่จัดทำ", key=f"{p}_dept",
                                       placeholder="ตัวอย่าง: แผนกวิชาช่างยนต์ / งานกิจกรรมนักเรียนนักศึกษา")
            budget_type_text = _budget_source(m)
        with right:
            doc_date = date_input_th("วันที่เอกสาร", datetime.date.today(), f"{p}_doc_date")
            if doc_date:
                st.caption(f"📆 ปีงบประมาณ {to_thai_num(fiscal_year_be(doc_date))} (คำนวณอัตโนมัติจากวันที่เอกสาร)")
            deputy = name_picker("รองผู้อำนวยการฝ่ายทรัพยากร", f"{p}_deputy", {}, person_options)
            head = name_picker("หัวหน้างานพัสดุ", f"{p}_head", {}, person_options)

    with st.container(border=True):
        items_df, receivers, total, matched = _section_items(m, person_options, [], None, show_budget_warning=False)
        main = dict(project_name=project_name, department=department, budget_type_text=budget_type_text,
                    doc_no="", doc_date=doc_date)
        _items_downloads(m, items_df, receivers, total, matched, main, parcel_no, "", head, deputy)
    if not (project_name.strip() and department.strip()):
        st.caption("💡 ยังไม่ได้กรอกชื่อโครงการหรือแผนก — ช่องนั้นในเอกสารจะว่างไว้")
