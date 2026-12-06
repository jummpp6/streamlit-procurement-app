"""ป๊อปอัปเพิ่ม/แก้ไขร้านค้า (บันทึกลง shops.xlsx จริง)"""
import streamlit as st

import storage
from data_store import load_shops_data, shop_details, upsert_shop

_dialog = getattr(st, "dialog", None) or getattr(st, "experimental_dialog")


def _tax_id_hint(tax_id):
    digits = "".join(ch for ch in tax_id if ch.isdigit())
    if tax_id.strip() and len(digits) != 13:
        st.warning("เลขประจำตัวผู้เสียภาษีปกติมี 13 หลัก — ตรวจสอบอีกครั้ง (ยังบันทึกได้)")


@_dialog("➕ เพิ่มร้านค้าใหม่")
def add_shop_dialog(vendor_word="ร้านค้า"):
    if not storage.admin_unlock_ui("addshop"):
        return
    name = st.text_input(f"🏪 ชื่อ{vendor_word}", placeholder="ตัวอย่าง: บริษัท มานิตวิทยา จำกัด", key="dlg_add_name")
    address = st.text_area("📍 ที่อยู่", height=70, key="dlg_add_addr",
                           placeholder="ตัวอย่าง: 76,77,78-79 ซอยศรีสุริโยทัย 1 ต.ทะเลชุบศร อ.เมือง จ.ลพบุรี 15000")
    phone = st.text_input("📞 เบอร์โทรศัพท์", placeholder="ตัวอย่าง: 0817000767", key="dlg_add_phone")
    tax_id = st.text_input("🏢 เลขประจำตัวผู้เสียภาษี", placeholder="ตัวอย่าง: 0165533000070", key="dlg_add_tax")
    _tax_id_hint(tax_id)

    c1, c2 = st.columns(2)
    with c1:
        if st.button("💾 บันทึก", type="primary", use_container_width=True, key="dlg_add_save"):
            clean = name.strip()
            if not clean:
                st.error(f"⚠️ กรุณากรอกชื่อ{vendor_word}")
            elif clean in load_shops_data()["shop_name"].tolist():
                st.error(f"⚠️ '{clean}' มีอยู่ในระบบแล้ว (ใช้ปุ่ม 'แก้ไข' แทน)")
            elif upsert_shop(clean, address, phone, tax_id):
                for k in ("dlg_add_name", "dlg_add_addr", "dlg_add_phone", "dlg_add_tax"):
                    st.session_state.pop(k, None)
                st.session_state["_flash"] = f"เพิ่ม '{clean}' เรียบร้อย"
                st.rerun()
    with c2:
        if st.button("ยกเลิก", use_container_width=True, key="dlg_add_cancel"):
            st.rerun()


@_dialog("✏️ แก้ไขข้อมูลร้านค้า")
def edit_shop_dialog(names, vendor_word="ร้านค้า"):
    if not storage.admin_unlock_ui("editshop"):
        return
    if not names:
        st.warning(f"ยังไม่มีข้อมูล{vendor_word}ในระบบ")
        return
    shop = st.selectbox(f"เลือก{vendor_word}ที่ต้องการแก้ไข", options=names, key="dlg_edit_shop")
    addr0, phone0, tax0 = shop_details(load_shops_data(), shop)
    # key ผูกกับชื่อร้าน: เปลี่ยนร้านแล้วช่องจะแสดงข้อมูลของร้านนั้นเอง
    address = st.text_area("📍 ที่อยู่", value=addr0, height=70, key=f"dlg_edit_addr_{shop}")
    phone = st.text_input("📞 เบอร์โทรศัพท์", value=phone0, key=f"dlg_edit_phone_{shop}")
    tax_id = st.text_input("🏢 เลขประจำตัวผู้เสียภาษี", value=tax0, key=f"dlg_edit_tax_{shop}")
    _tax_id_hint(tax_id)

    c1, c2 = st.columns(2)
    with c1:
        if st.button("💾 บันทึกการแก้ไข", type="primary", use_container_width=True, key="dlg_edit_save"):
            if upsert_shop(shop, address, phone, tax_id):
                st.session_state["_flash"] = f"บันทึกข้อมูลของ '{shop}' เรียบร้อย"
                st.rerun()
    with c2:
        if st.button("ยกเลิก", use_container_width=True, key="dlg_edit_cancel"):
            st.rerun()
