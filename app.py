import os

import streamlit as st

# ต้องเป็นคำสั่ง Streamlit คำสั่งแรกสุดเสมอ
st.set_page_config(
    page_title="ระบบสร้างเอกสารพัสดุอัตโนมัติโดยวิธีเฉพาะเจาะจง",
    page_icon="📄",
    layout="wide",
)

import storage  # noqa: E402
from data_store import load_shops_data, load_teacher_data  # noqa: E402
from data_update import update_data_dialog  # noqa: E402
from fourcolor_page import render_fourcolor_page  # noqa: E402
from modes import HIRING, PURCHASE  # noqa: E402
from procurement_page import render_page  # noqa: E402
from ui_parts import feature_html, hero, sys_chips_html  # noqa: E402
from ui_style import DEFAULT_SCALE, SCALES, current_scale, inject_css, save_ui_prefs  # noqa: E402

if "page" not in st.session_state:
    st.session_state.page = "home"

inject_css(st.session_state.page if st.session_state.page in ("purchase", "hiring", "fourcolor") else "home")


def _count_docx(folder):
    if not os.path.isdir(folder):
        return 0
    return len([f for f in os.listdir(folder) if f.endswith(".docx") and not f.startswith("~$")])


def _exists_any(filename):
    return any(os.path.exists(os.path.join(d, filename)) for d in (".", "templates_4color"))


def _storage_chips():
    """ที่เก็บข้อมูลร้านค้า/รายชื่อครู: Google Sheets หรือไฟล์ในเครื่อง"""
    if storage.sheets_enabled():
        try:
            n_shops, n_teachers = len(load_shops_data()), len(load_teacher_data()[0]) - 1
            chips = [(f"Google Sheets เชื่อมต่อแล้ว (ร้านค้า {n_shops} · ครู {n_teachers})", n_shops > 0 and n_teachers > 0)]
        except Exception as exc:
            chips = [(f"Google Sheets อ่านไม่ได้: {exc}", False)]
        if not storage.admin_required():
            chips.append(("ยังไม่ได้ตั้ง admin_password — ใครเปิดลิงก์ก็แก้ข้อมูลกลางได้", False))
        return chips
    problem = storage.storage_problem()
    chips = [(problem, False)] if problem else []
    return chips + [("teachers.xlsx", os.path.exists("teachers.xlsx")),
                    ("shops.xlsx (สร้างให้เองถ้ายังไม่มี)", os.path.exists("shops.xlsx") or os.path.exists("teachers.xlsx"))]


def _system_status():
    rows = [
        (f"เทมเพลตจัดซื้อ {_count_docx('templates')} ไฟล์", _count_docx("templates") > 0),
        (f"เทมเพลตจัดจ้าง {_count_docx('templates_hiring')} ไฟล์", _count_docx("templates_hiring") > 0),
        ("fourcolor_template.xlsx", _exists_any("fourcolor_template.xlsx")),
        ("space.xlsx", _exists_any("space.xlsx") or os.path.exists(os.path.join("templates_hiring", "space.xlsx"))),
    ] + _storage_chips()
    st.markdown("**🔧 ความพร้อมของระบบ**")
    st.markdown(sys_chips_html(rows), unsafe_allow_html=True)


def _on_scale_change():
    save_ui_prefs(scale=st.session_state["ui_scale"])


def _go(page):
    st.session_state.page = page


if st.session_state.page == "home":
    hero("📄 ระบบสร้างเอกสารพัสดุอัตโนมัติ",
         "จัดซื้อ-จัดจ้างโดยวิธีเฉพาะเจาะจง · กรอกข้อมูลครั้งเดียว ได้เอกสารครบทั้งชุด")
    st.write("กรุณาเลือกประเภทการดำเนินงานที่ต้องการ")
    col1, col2, col3 = st.columns(3, gap="large")
    with col1:
        st.markdown(feature_html("🛒", "จัดซื้อ", "ซื้อวัสดุ / ครุภัณฑ์",
                                 ["ชุดเอกสาร Word ครบทุกขั้นตอน", "รองรับ 1-4 ร้านค้า",
                                  "เอกสารสี่สี และรายละเอียดคุณลักษณะ (Excel)"]), unsafe_allow_html=True)
        st.button("เริ่มงานจัดซื้อ  →", use_container_width=True, type="primary", key="go_purchase",
                  on_click=_go, args=("purchase",))
    with col2:
        st.markdown(feature_html("🛠️", "จัดจ้าง", "จ้างทำของ / จ้างซ่อม",
                                 ["ชุดเอกสาร Word ครบทุกขั้นตอน", "รองรับ 1-4 ผู้รับจ้าง",
                                  "ไฟล์ข้อกำหนดการจ้าง (Excel) รวมใน zip เดียว"]).replace(
            'class="feature"', 'class="feature" style="border-top-color:#0D9488"'), unsafe_allow_html=True)
        st.button("เริ่มงานจัดจ้าง  →", use_container_width=True, key="go_hiring", on_click=_go, args=("hiring",))
    with col3:
        st.markdown(feature_html("🎨", "เฉพาะสี่สี / คุณลักษณะ", "ไม่ต้องกรอกชุดจัดซื้อทั้งหมด",
                                 ["กรอกข้อมูลโครงการ + รายการสินค้า", "สแกนจากใบส่งสินค้าด้วย Gemini",
                                  "ดาวน์โหลดเอกสารสี่สี และ Space แยกปุ่ม"]).replace(
            'class="feature"', 'class="feature" style="border-top-color:#7C3AED"'), unsafe_allow_html=True)
        st.button("เปิดหน้าสี่สี  →", use_container_width=True, key="go_fourcolor", on_click=_go, args=("fourcolor",))
    st.write("")
    with st.container(border=True):
        _system_status()
        if st.button("🔄 อัปเดตรายชื่อครู / ร้านค้าจาก Excel", key="home_update_data"):
            update_data_dialog()
    with st.expander("⚙️ ตั้งค่าการแสดงผล"):
        names = list(SCALES)
        st.radio("ขนาดตัวอักษร", names, index=names.index(current_scale()), horizontal=True,
                 key="ui_scale", on_change=_on_scale_change,
                 help="ถ้าตัวหนังสือเล็กหรือใหญ่เกินไป ปรับตรงนี้ (จำค่าไว้ให้ครั้งต่อไป)")
    st.markdown(f'<div class="foot">ข้อมูลร้านค้า/รายชื่อครูเก็บที่: {storage.storage_label()}</div>', unsafe_allow_html=True)
elif st.session_state.page == "purchase":
    render_page(PURCHASE)
elif st.session_state.page == "hiring":
    render_page(HIRING)
elif st.session_state.page == "fourcolor":
    render_fourcolor_page()
