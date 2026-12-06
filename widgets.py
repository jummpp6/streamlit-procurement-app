"""คอมโพเนนต์ฟอร์มที่ใช้ซ้ำ"""
import streamlit as st

from utils import format_thai_date

DEFAULT_POSITIONS = ["ประธานกรรมการฯ", "กรรมการฯ", "กรรมการและเลขานุการฯ"]
CUSTOM_OPTION = "✏️ พิมพ์ชื่อเอง…"


def name_picker(label, key_prefix, defaults, person_options):
    """เลือกชื่อจากรายชื่อครู หรือเลือก "พิมพ์ชื่อเอง" เพื่อกรอกเอง (ใช้กับผู้อำนวยการ/หัวหน้างานพัสดุ)"""
    names = [n for n in person_options if n]
    custom_default = defaults.get(f"{key_prefix}_custom", "")
    if not names:  # ยังไม่มีไฟล์รายชื่อครู -> พิมพ์เองอย่างเดียว
        return st.text_input(label, value=custom_default, key=f"{key_prefix}_custom").strip()
    options = ["", *names, CUSTOM_OPTION]
    want = defaults.get(f"{key_prefix}_sel", "")
    choice = st.selectbox(label, options, index=options.index(want) if want in options else 0,
                          key=f"{key_prefix}_sel",
                          format_func=lambda x: "— เลือกจากรายชื่อครู —" if x == "" else x)
    if choice == CUSTOM_OPTION:
        return st.text_input(f"{label} (พิมพ์ชื่อเอง)", value=custom_default, key=f"{key_prefix}_custom").strip()
    return choice


def date_input_th(label, value, key):
    """ช่องวันที่ + บรรทัดเล็กแสดงวันที่ภาษาไทย (พ.ศ.) กันสับสนปี ค.ศ./พ.ศ."""
    picked = st.date_input(label, value, key=key, format="DD/MM/YYYY")
    if picked:
        st.caption(f"📅 {format_thai_date(picked)}")
    return picked


def person_inputs(label, key_prefix, defaults, person_options, acad_by_name, positions=None):
    """ช่อง ชื่อ - วิทยฐานะ - ตำแหน่ง ของกรรมการ 1 คน -> (ชื่อ, วิทยฐานะ, ตำแหน่ง)

    defaults: dict ค่าที่จำไว้ (key เต็มของ widget -> ค่า)
    """
    c1, c2, c3 = st.columns(3, gap="medium")
    with c1:
        if acad_by_name:
            want = defaults.get(f"{key_prefix}_sel", "")
            idx = person_options.index(want) if want in person_options else 0
            name = st.selectbox(f"ชื่อ-นามสกุล ({label})", options=person_options, index=idx, key=f"{key_prefix}_sel")
        else:
            name = st.text_input(f"ชื่อ-นามสกุล ({label})", value=defaults.get(f"{key_prefix}_name", ""),
                                 key=f"{key_prefix}_name")
    acad_default = acad_by_name.get(name, "") if (acad_by_name and name) else defaults.get(f"{key_prefix}_acad_{name}", "")
    with c2:
        academic = st.text_input(f"วิทยฐานะ ({label})", value=acad_default, key=f"{key_prefix}_acad_{name}")
    with c3:
        options = positions or DEFAULT_POSITIONS
        want_pos = defaults.get(f"{key_prefix}_pos", options[0])
        position = st.selectbox(f"ตำแหน่ง ({label})", options=options,
                                index=options.index(want_pos) if want_pos in options else 0,
                                key=f"{key_prefix}_pos")
    return name, academic, position
