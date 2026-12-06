"""หน้าต่างอัปเดตรายชื่อครู (และร้านค้า) จากไฟล์ Excel: ดูรูปแบบ -> อัปโหลด -> ตรวจผลต่าง -> บันทึก"""
import io

import pandas as pd
import streamlit as st

import storage
from data_store import (
    backup_shops, backup_teachers, load_shops_data, load_teacher_data, save_shops_data, save_teachers_rows,
)
from excel_data import (
    SHOPS_SHEET, diff_teachers, has_sheet, make_template_bytes, merge_shops, merge_teachers,
    parse_teachers, read_shops, teacher_rows,
)

_dialog = getattr(st, "dialog", None) or getattr(st, "experimental_dialog")
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
MODE_REPLACE = "แทนที่รายชื่อทั้งหมดด้วยไฟล์นี้"
MODE_MERGE = "รวมกับรายชื่อเดิม (เพิ่มคนใหม่ / อัปเดตวิทยฐานะ / ไม่ลบใคร)"

_FORMAT_HELP = """
**ชีต `Teachers`** (ต้องตั้งชื่อชีตแบบนี้ · แถวแรกเป็นหัวตาราง)

| ลำดับที่ | ชื่อ - สกุล | วิทยฐานะ |
|---|---|---|
| 1 | นายประสงค์  อุบลวัตร | ผู้อำนวยการเชี่ยวชาญ คศ.4 |
| 2 | นางสาวอนงค์ลักษณ์  อาจมังกร | ครูชำนาญการพิเศษ คศ.3 |

- ใส่ชื่อ-สกุลในช่องเดียว รวมคำนำหน้า · วิทยฐานะเว้นว่างได้
- ถ้าไฟล์เดิมแยกคอลัมน์ ชื่อ / นามสกุล ก็อ่านได้ (ระบบดูจากหัวตาราง)

**ชีต `Shops`** (ไม่บังคับ · ถ้ามีจะอัปเดตร้านค้าได้พร้อมกัน)

| shop_name | address | phone | tax_id |
|---|---|---|---|
| บริษัท ตัวอย่าง จำกัด | 1 ถนนตัวอย่าง ... | 081-2345678 | 0123456789012 |

- ตั้งคอลัมน์ `tax_id` เป็นชนิด "ข้อความ" กัน Excel ตัดเลข 0 นำหน้า
- **ไฟล์เดียวมีหลายชีตได้** ระบบหาชีตจากชื่อ ชีตอื่นไม่ถูกแตะต้อง
"""


@_dialog("🔄 อัปเดตรายชื่อครู / ร้านค้าจาก Excel", width="large")
def update_data_dialog():
    if not storage.admin_unlock_ui("upd"):
        return
    st.write(f"อัปโหลดไฟล์ Excel เพื่ออัปเดตรายชื่อครู (และร้านค้า ถ้าไฟล์มีชีต Shops) — ระบบจะแสดงผลต่างให้ตรวจก่อนบันทึก และสำรองข้อมูลเดิมให้อัตโนมัติ (ข้อมูลเก็บที่: {storage.storage_label()})")
    with st.expander("📋 ดูรูปแบบไฟล์ที่ต้องใช้ก่อนอัปโหลด"):
        st.markdown(_FORMAT_HELP)
        st.download_button("⬇️ ดาวน์โหลดไฟล์แม่แบบ (.xlsx)", make_template_bytes(), file_name="แม่แบบรายชื่อครู_ร้านค้า.xlsx",
                           mime=XLSX_MIME, key="upd_template_dl")

    up = st.file_uploader("เลือกไฟล์ Excel (.xlsx)", type=["xlsx"], key="upd_file")
    if up is None:
        return
    data = up.getvalue()
    try:
        options, acad = parse_teachers(io.BytesIO(data))
        new_rows = teacher_rows(options, acad)
        shops_df = read_shops(io.BytesIO(data), SHOPS_SHEET)[0] if has_sheet(io.BytesIO(data), SHOPS_SHEET) else None
    except Exception as exc:
        st.error(f"อ่านไฟล์ไม่ได้: {exc}")
        return
    if not new_rows:
        st.error("ไม่พบรายชื่อครูในไฟล์ — ตรวจว่ามีชีตชื่อ Teachers และแถวแรกเป็นหัวตาราง (ดูรูปแบบด้านบน)")
        return

    old_opts, old_acad = load_teacher_data()
    old_rows = teacher_rows(old_opts, old_acad)
    d = diff_teachers(old_rows, new_rows)

    st.markdown("##### 👩‍🏫 รายชื่อครู")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("พบในไฟล์", f"{len(new_rows)} คน")
    m2.metric("คนใหม่", len(d["added"]))
    m3.metric("วิทยฐานะเปลี่ยน", len(d["changed"]))
    m4.metric("ไม่อยู่ในไฟล์ใหม่", len(d["removed"]))
    st.dataframe(pd.DataFrame(new_rows[:8], columns=["ชื่อ - สกุล", "วิทยฐานะ"]), use_container_width=True, hide_index=True)
    st.caption("แสดง 8 รายการแรกของไฟล์")

    mode_label = st.radio("วิธีอัปเดต", [MODE_REPLACE, MODE_MERGE], key="upd_mode")
    mode = "replace" if mode_label == MODE_REPLACE else "merge"
    if mode == "replace" and d["removed"]:
        names = "、".join(d["removed"][:5]) + (f" และอีก {len(d['removed']) - 5} คน" if len(d["removed"]) > 5 else "")
        st.warning(f"จะถูกลบออกจากรายชื่อ {len(d['removed'])} คน: {names}")

    do_shops = False
    if shops_df is not None and len(shops_df):
        st.markdown("##### 🏪 ร้านค้า")
        _, added, updated = merge_shops(load_shops_data(), shops_df)
        st.write(f"พบชีต Shops {len(shops_df)} ร้าน — เพิ่มใหม่ {added} · แก้ข้อมูล {updated} (ไม่ลบร้านใดเลย)")
        do_shops = st.checkbox("อัปเดตร้านค้าจากชีต Shops ด้วย", value=True, key="upd_shops")

    if st.button("💾 บันทึกการอัปเดต", type="primary", use_container_width=True, key="upd_save"):
        rows = merge_teachers(old_rows, new_rows, mode)
        try:
            backup_teachers()
            save_teachers_rows(rows)
        except PermissionError:
            st.error("บันทึกไม่ได้ เพราะไฟล์ teachers.xlsx เปิดค้างอยู่ใน Excel — ปิดไฟล์แล้วลองใหม่")
            return
        except Exception as exc:
            st.error(f"บันทึกรายชื่อครูไม่สำเร็จ (ข้อมูลเดิมยังอยู่): {exc}")
            return
        msg = f"อัปเดตรายชื่อครูแล้ว ({len(rows)} คน)"
        if do_shops:
            merged, added, updated = merge_shops(load_shops_data(), shops_df)
            try:
                backup_shops()
            except Exception as exc:
                st.error(f"สำรองร้านค้าเดิมไม่สำเร็จ จึงยังไม่อัปเดตร้านค้า: {exc}")
                return
            if save_shops_data(merged):
                msg += f" · ร้านค้า เพิ่ม {added} แก้ {updated}"
        st.session_state["_flash"] = msg
        st.session_state.pop("upd_file", None)
        st.rerun()
