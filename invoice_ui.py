"""ส่วนหน้าจอ "สแกนรายการจากใบส่งสินค้า" (ใช้ Gemini): อัปโหลด -> สแกน -> ตรวจ/แก้ในตาราง -> นำไปใส่ตารางรายการ"""
import os

import pandas as pd
import streamlit as st

from invoice_gemini import DEFAULT_MODEL, ScanError, gemini_installed, scan_files
from invoice_parser import items_to_records

MODE_REPLACE = "แทนที่ตารางทั้งหมด"
MODE_APPEND = "เพิ่มต่อท้ายตารางเดิม"

_HELP = """
**วิธีเริ่มใช้ (ทำครั้งเดียว)**
1. ติดตั้งไลบรารี: `pip install google-genai`
2. สร้าง API key ฟรีที่ Google AI Studio (aistudio.google.com/apikey)
3. ใส่ key ในช่องด้านบน (เก็บในหน้าจอนี้ชั่วคราว) หรือตั้งตัวแปรสภาพแวดล้อม `GEMINI_API_KEY` หรือใส่ใน `.streamlit/secrets.toml` เป็น `GEMINI_API_KEY = "..."`

**ข้อควรรู้**
- แพ็กเกจฟรีมีจำกัดจำนวนครั้งต่อนาที/ต่อวัน และชื่อโมเดลเปลี่ยนบ่อย — ถ้าขึ้นว่าไม่พบโมเดล ให้แก้ชื่อโมเดลในช่อง "ชื่อโมเดล" (หรือตั้ง `GEMINI_MODEL`)
- **แพ็กเกจฟรีของ Gemini API ระบุว่าเนื้อหาที่ส่งอาจถูกนำไปปรับปรุงผลิตภัณฑ์ของ Google** — อย่าส่งเอกสารที่ไม่ควรเปิดเผย
- ใบหลายหน้า: เลือกหลายไฟล์พร้อมกัน ระบบเรียงตามชื่อไฟล์ (เช่น ...page-0001, ...page-0002)
- ผลสแกนอาจผิด โดยเฉพาะลายมือ — ดูแถบเทียบยอดรวมท้ายใบเป็นหลัก ถ้าตรงแสดงว่าตัวเลขน่าจะถูกครบ แล้วตรวจชื่อสินค้าอีกครั้ง
"""


def _api_key():
    key = st.session_state.get("scan_api_key") or os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY")
    if not key:
        try:
            key = st.secrets.get("GEMINI_API_KEY")
        except Exception:
            key = None
    return (key or "").strip()


def render_scanner(p, with_price, default_unit, apply_fn):
    """p: คำนำหน้า key ของหน้า | with_price: มีคอลัมน์ราคาไหม | apply_fn(df, replace: bool) ใส่ผลลงตารางของผู้เรียก"""
    k = lambda name: f"{p}_scan_{name}"
    result = st.session_state.get(k("result"))
    with st.expander("📷 สแกนรายการจากใบส่งสินค้า (รูปภาพ / PDF) ด้วย Gemini", expanded=bool(result)):
        if not gemini_installed():
            st.warning("ยังไม่ได้ติดตั้งไลบรารี google-genai — เปิดเทอร์มินัลแล้วพิมพ์ `pip install google-genai`")
        key = _api_key()
        if key and not st.session_state.get("scan_api_key"):
            st.success("พบ Gemini API key แล้ว (จากตัวแปรสภาพแวดล้อมหรือ secrets)")
        else:
            st.text_input("Gemini API key", type="password", key="scan_api_key",
                          help="เก็บในหน้าจอนี้ชั่วคราว ไม่บันทึกลงไฟล์ — ขอ key ฟรีที่ Google AI Studio")
            key = _api_key()
        c1, c2 = st.columns([2, 1])
        with c1:
            files = st.file_uploader("เลือกไฟล์ใบส่งสินค้า (PDF หรือรูปภาพ เลือกได้หลายไฟล์สำหรับใบหลายหน้า)", key=k("file"),
                                     type=["pdf", "png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff"],
                                     accept_multiple_files=True)
        with c2:
            st.text_input("ชื่อโมเดล", value=os.environ.get("GEMINI_MODEL", DEFAULT_MODEL), key="scan_model",
                          help="ชื่อโมเดลของ Gemini เปลี่ยนบ่อย ถ้าขึ้นว่าไม่พบโมเดลให้แก้ที่นี่")
        st.caption("⚠️ แพ็กเกจฟรีของ Gemini อาจนำข้อมูลที่ส่งไปปรับปรุงผลิตภัณฑ์ของ Google — อย่าส่งเอกสารที่ไม่ควรเปิดเผย")
        with st.expander("ℹ️ วิธีเริ่มใช้ / ข้อควรรู้"):
            st.markdown(_HELP)

        if st.button("🔍 สแกนรายการ", type="primary", disabled=not files, key=k("btn")):
            with st.spinner("Gemini กำลังอ่านใบส่งสินค้า…"):
                try:
                    res = scan_files([(f.name, f.getvalue()) for f in files], key, st.session_state.get("scan_model") or None)
                except ScanError as exc:
                    st.error(str(exc))
                    st.session_state.pop(k("result"), None)
                    res = None
                except Exception as exc:  # ข้อผิดพลาดที่ไม่คาดคิด แสดงให้อ่านรู้เรื่อง ไม่ให้หน้าพัง
                    st.error(f"สแกนไม่สำเร็จ: {exc}")
                    res = None
            if res is not None:
                records = items_to_records(res.items, default_unit, with_price)
                st.session_state[k("result")] = {"engine": res.engine, "warnings": res.warnings, "raw": res.raw_text,
                                                 "n": len(records), "check": res.check}
                st.session_state[k("init")] = pd.DataFrame(records)
                st.session_state.pop(k("editor"), None)
                result = st.session_state[k("result")]
        if result:
            _render_result(p, k, result, with_price, apply_fn)


def _show_total_check(items_sum, expected, live=True):
    """เทียบผลรวมรายการกับยอดรวมท้ายใบ (อัปเดตสดตามที่ผู้ใช้แก้ตัวเลขในตาราง)"""
    if expected is None or items_sum is None:
        st.info("ℹ️ ไม่พบยอดรวมท้ายใบให้เทียบ — ตรวจตัวเลขกับเอกสารต้นฉบับด้วยตาเอง"
                + (f" (ผลรวมรายการ {items_sum:,.2f} บาท)" if items_sum is not None else ""))
        return
    diff = items_sum - expected
    if abs(diff) <= 1.0:
        st.success(f"✅ ผลรวมรายการ {items_sum:,.2f} บาท ตรงกับยอดรวมท้ายใบ {expected:,.2f} บาท — ตัวเลขน่าเชื่อถือขึ้น "
                   "(แต่ชื่อสินค้ายังต้องตรวจเทียบกับต้นฉบับ)")
    else:
        st.error(f"❌ ผลรวมรายการ {items_sum:,.2f} บาท ไม่ตรงกับยอดรวมท้ายใบ {expected:,.2f} บาท (ต่าง {diff:+,.2f}) — "
                 "อ่านตัวเลขผิด หรือขาด/เกินรายการ ให้ตรวจทีละแถว" + (" (แก้ตารางแล้วแถบนี้อัปเดตเอง)" if live else ""))


def _render_result(p, k, result, with_price, apply_fn):
    for w in result["warnings"]:
        st.warning(w)
    init = st.session_state.get(k("init"))
    if result["n"] == 0 or init is None or init.empty:
        st.error("ไม่พบรายการสินค้าในไฟล์นี้ — ลองไฟล์ที่ชัดขึ้น หรือดูข้อความที่ Gemini ตอบด้านล่าง")
    else:
        flagged = int((init["review"] != "").sum())
        st.success(f"พบ {len(init)} รายการ ({result['engine']}) — ตรวจและแก้ในตารางก่อนนำไปใช้")
        if flagged:
            st.warning(f"⚠️ {flagged} รายการที่ระบบไม่แน่ใจ ดูคอลัมน์ 'ให้ตรวจสอบ' และแก้ให้ถูกต้อง")
        cfg = {
            "name": st.column_config.TextColumn("รายการ", width="large"),
            "quantity": st.column_config.NumberColumn("จำนวน", min_value=0.0),
            "unit": st.column_config.TextColumn("หน่วยนับ"),
            "review": st.column_config.TextColumn("ให้ตรวจสอบ", disabled=True, width="medium"),
        }
        if with_price:
            cfg["price_per_unit"] = st.column_config.NumberColumn("ราคาต่อหน่วย", min_value=0.0, step=0.01, format="%.2f")
        edited = st.data_editor(init, num_rows="dynamic", use_container_width=True, hide_index=True,
                                key=k("editor"), column_config=cfg)
        chk = result.get("check") or {}
        if with_price:
            tmp = pd.DataFrame(edited)
            total = float((pd.to_numeric(tmp["quantity"], errors="coerce").fillna(0)
                           * pd.to_numeric(tmp["price_per_unit"], errors="coerce").fillna(0)).sum())
            _show_total_check(total, chk.get("expected"))
        else:
            _show_total_check(chk.get("items_sum"), chk.get("expected"), live=False)
        mode = st.radio("วิธีใส่ตาราง", [MODE_REPLACE, MODE_APPEND], horizontal=True, key=k("mode"))
        if st.button("✅ นำไปใส่ตารางรายการ", type="primary", use_container_width=True, key=k("apply")):
            df = pd.DataFrame(edited).drop(columns=["review"], errors="ignore")
            df = df[df["name"].fillna("").astype(str).str.strip() != ""]
            apply_fn(df.reset_index(drop=True), mode == MODE_REPLACE)
            for name in ("result", "init", "editor"):
                st.session_state.pop(k(name), None)
            st.session_state["_flash"] = f"นำ {len(df)} รายการจากใบส่งสินค้าไปใส่ตารางแล้ว"
            st.rerun()
    if result["raw"]:
        with st.expander("ดูข้อความที่ Gemini ตอบ (ใช้ตรวจ/แก้ปัญหา)"):
            st.code(result["raw"][:5000])
