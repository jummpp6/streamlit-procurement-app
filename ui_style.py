"""ธีมและ CSS กลางของทั้งแอป + ตั้งค่าขนาดตัวอักษร

ออกแบบให้ "เสื่อมสภาพอย่างนุ่มนวล": ถ้า Streamlit รุ่นไหนเปลี่ยนชื่อ selector ภายใน
ส่วนที่ผิดจะแค่กลับไปเป็นหน้าตามาตรฐานของ Streamlit ไม่ทำให้หน้าพัง
"""
import json
import os

import streamlit as st

import storage

APP_DATA_DIR = "app_data"
_PREFS = os.path.join(APP_DATA_DIR, "ui_prefs.json")

# ชื่อ -> (สีหลัก, สีเข้ม, สีอ่อน)
ACCENTS = {
    "home": ("#4F46E5", "#4338CA", "#EEF0FF"),
    "purchase": ("#2563EB", "#1D4ED8", "#EAF1FF"),
    "hiring": ("#0D9488", "#0F766E", "#E3F6F3"),
    "fourcolor": ("#7C3AED", "#6D28D9", "#F1EBFF"),
}
# เริ่มที่ 125% (เท่ากับระดับ "ใหญ่" เดิม) แล้วเพิ่มทีละ 20 จุดเปอร์เซ็นต์
SCALES = {"เล็ก": "125%", "กลาง": "145%", "ใหญ่": "165%", "ใหญ่มาก": "185%", "ใหญ่พิเศษ": "205%"}
DEFAULT_SCALE = "กลาง"

_FONT = "'TH SarabunPSK', 'TH Sarabun New', 'Sarabun', 'Noto Sans Thai', sans-serif"

_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Sarabun:wght@400;500;600;700&family=TH+Sarabun+New:wght@400;600;700&display=swap');
@import url('https://fonts.cdnfonts.com/css/th-sarabunpsk');

:root {
  --accent: %ACCENT%; --accent-dark: %ACCENT_DARK%; --accent-soft: %ACCENT_SOFT%;
  --bg: #F3F5F9; --card: #FFFFFF; --line: #E2E8F0; --line-strong: #CBD5E1;
  --text: #0F172A; --text2: #334155; --muted: #64748B;
  --ok: #15803D; --ok-soft: #E8F7EE; --warn: #B45309; --warn-soft: #FEF4E2; --bad: #B91C1C; --bad-soft: #FDECEC;
  --radius: 14px;
}
html { font-size: %SCALE%; }
.stApp { background: var(--bg); }
header[data-testid="stHeader"] { display: none !important; }
.main .block-container, .block-container { max-width: 70rem !important; padding: 1.1rem 1.4rem 3.5rem !important; }

/* ---------- ฟอนต์ (เฉพาะองค์ประกอบข้อความ ไม่แตะไอคอนของ Streamlit) ---------- */
html, body, .stApp, p, label, li, td, th, h1, h2, h3, h4, h5, h6, input, textarea, select, button,
[data-testid="stMarkdownContainer"] *, [data-baseweb="select"] *, [data-baseweb="input"] *, [data-baseweb="textarea"] * {
  font-family: %FONT% !important;
}
[data-testid="stIconMaterial"], span[class*="material"], .material-icons, .material-symbols-rounded {
  font-family: "Material Symbols Rounded", "Material Icons" !important;
}
body, p, li, label, td, th { color: var(--text2); }
h1, h2, h3, h4, h5, h6 { color: var(--text); letter-spacing: 0; }
h5 { font-size: 1.15rem !important; font-weight: 700 !important; margin: .35rem 0 .55rem !important; padding: .3rem .7rem;
     background: var(--accent-soft); border-left: 4px solid var(--accent); border-radius: 0 8px 8px 0; color: var(--text) !important; }
[data-testid="stCaptionContainer"], .stCaption { color: var(--muted) !important; }
.stElementContainer { margin-bottom: .35rem !important; }
div[data-testid="stHorizontalBlock"] { align-items: flex-start !important; gap: 1rem !important; }

/* ---------- การ์ดของแต่ละส่วน ---------- */
div[data-testid="stVerticalBlockBorderWrapper"] {
  background: var(--card); border: 1px solid var(--line) !important; border-radius: var(--radius) !important;
  box-shadow: 0 1px 2px rgba(15,23,42,.05), 0 6px 18px rgba(15,23,42,.05);
}
div[data-testid="stVerticalBlockBorderWrapper"] div[data-testid="stVerticalBlockBorderWrapper"] {
  box-shadow: none; background: #FAFBFD; border-radius: 10px !important;
}

/* ---------- ป้ายชื่อช่อง (ใช้ data-testid เพราะ Streamlit รุ่นใหม่ไม่มี class .stTextInput label แล้ว) ---------- */
[data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] *, .stTextInput label, .stSelectbox label, .stDateInput label,
.stRadio label, .stTextArea label, .stNumberInput label, .stCheckbox label {
  font-weight: 600 !important; font-size: 1.05rem !important; color: var(--text2) !important;
}
[data-testid="stWidgetLabel"] { margin-bottom: 3px !important; }

/* ---------- ช่องกรอกข้อความ/ตัวเลข/วันที่/ข้อความยาว ----------
   ไม่ผูกกับโครงสร้างภายในของ Streamlit (เปลี่ยนทุกรุ่น): ล้างพื้นหลังของกล่องที่ห่ออยู่ทั้งหมด
   แล้วใส่สีพื้น+ขอบให้ "กล่องที่ห่อ <input>/<textarea> โดยตรง" เพียงชั้นเดียว */
[data-testid="stTextInput"] div, [data-testid="stNumberInput"] div, [data-testid="stDateInput"] div, [data-testid="stTextArea"] div {
  background-color: transparent !important;
}
[data-testid="stTextInput"] div:has(> input), [data-testid="stNumberInput"] div:has(> input),
[data-testid="stDateInput"] div:has(> input), [data-testid="stTextArea"] div:has(> textarea) {
  background-color: #E9EFF8 !important; border: 1.5px solid #7E92B0 !important; border-radius: 9px !important;
  min-height: 2.75rem; box-sizing: border-box; align-items: center; transition: border-color .15s, box-shadow .15s, background-color .15s;
}
[data-testid="stTextInput"] div:has(> input):hover, [data-testid="stNumberInput"] div:has(> input):hover,
[data-testid="stDateInput"] div:has(> input):hover, [data-testid="stTextArea"] div:has(> textarea):hover { border-color: var(--accent) !important; }
[data-testid="stTextInput"] div:has(> input:focus), [data-testid="stNumberInput"] div:has(> input:focus),
[data-testid="stDateInput"] div:has(> input:focus), [data-testid="stTextArea"] div:has(> textarea:focus) {
  background-color: #FFFFFF !important; border-color: var(--accent) !important; box-shadow: 0 0 0 3px var(--accent-soft) !important;
}
[data-testid="stTextArea"] div:has(> textarea:disabled) { background-color: #DDE4EE !important; border-color: #A9B6CA !important; }
[data-testid="stTextInput"] input, [data-testid="stNumberInput"] input, [data-testid="stDateInput"] input, [data-testid="stTextArea"] textarea {
  background: transparent !important; color: var(--text) !important; font-size: 1.05rem !important; border: 0 !important;
}
[data-testid="stTextArea"] textarea { font-size: 1rem !important; line-height: 1.25 !important; padding: 8px 10px !important; }
textarea:disabled { -webkit-text-fill-color: var(--text2) !important; opacity: 1 !important; }
input::placeholder, textarea::placeholder { color: #6B7C93 !important; opacity: 1 !important; }

/* ---------- กล่องเลือก (selectbox) ---------- */
div[data-baseweb="select"] > div {
  min-height: 2.75rem; border-radius: 9px !important; background: #E9EFF8 !important;
  border: 1.5px solid #7E92B0 !important; align-items: center !important; transition: border-color .15s, box-shadow .15s, background .15s;
}
div[data-baseweb="select"]:hover > div { border-color: var(--accent) !important; }
div[data-baseweb="select"]:focus-within > div { background: #FFFFFF !important; border-color: var(--accent) !important; box-shadow: 0 0 0 3px var(--accent-soft) !important; }
div[data-baseweb="select"] input { font-size: 1.05rem !important; color: var(--text) !important; background: transparent !important; }

/* ---------- ปุ่ม ---------- */
.stButton > button, .stDownloadButton > button {
  min-height: 2.75rem; border-radius: 10px !important; font-weight: 600 !important; padding: .45rem 1.1rem !important;
  border: 1px solid var(--line-strong) !important; background: #FFFFFF; color: var(--text2); transition: all .15s;
}
.stButton > button:hover, .stDownloadButton > button:hover { border-color: var(--accent) !important; color: var(--accent) !important; }
.stButton > button[kind="primary"], .stDownloadButton > button[kind="primary"],
button[data-testid="stBaseButton-primary"], button[data-testid="stBaseButton-primary"]:hover {
  background: var(--accent) !important; border-color: var(--accent) !important; color: #FFFFFF !important;
  box-shadow: 0 4px 12px rgba(15,23,42,.16);
}
.stButton > button[kind="primary"]:hover, .stDownloadButton > button[kind="primary"]:hover { background: var(--accent-dark) !important; border-color: var(--accent-dark) !important; color: #FFFFFF !important; }
.stButton > button[kind="primary"] p, .stDownloadButton > button[kind="primary"] p { color: #FFFFFF !important; }
.stButton > button:disabled, .stDownloadButton > button:disabled { opacity: .45; box-shadow: none; cursor: not-allowed; }
.btn-spacer { height: 1.6rem; }

/* ---------- อื่นๆ ของ Streamlit ---------- */
div[data-testid="stAlert"] { border-radius: 10px; }
div[data-testid="stExpander"] { border-radius: 12px; border: 1px solid var(--line); background: #FFFFFF; }
div[data-testid="stDataFrame"], div[data-testid="stDataEditor"] { border-radius: 10px; overflow: hidden; border: 1px solid var(--line); }
div[data-testid="stDialog"] div[role="dialog"] { border-radius: 16px; }
div[data-testid="stDialog"] div[data-baseweb="modal"] { max-width: 900px !important; }

/* ---------- ส่วนประกอบที่ออกแบบเอง ---------- */
.hero { background: linear-gradient(135deg, var(--accent) 0%, var(--accent-dark) 100%); color: #FFFFFF; border-radius: 18px;
        padding: 1.3rem 1.6rem; margin: 0 0 .9rem; box-shadow: 0 8px 24px rgba(15,23,42,.14); }
.hero-title { font-size: 2.05rem; font-weight: 700; line-height: 1.15; color: #FFFFFF; }
.hero-sub { margin-top: .3rem; font-size: 1.05rem; color: rgba(255,255,255,.88); }
.stepper { display: flex; flex-wrap: wrap; gap: .4rem; margin: 0 0 .9rem; }
.step-chip { display: inline-flex; align-items: center; gap: .4rem; background: #FFFFFF; border: 1px solid var(--line);
             border-radius: 999px; padding: .15rem .75rem .15rem .2rem; font-size: .92rem; color: var(--text2); }
.step-chip b { display: inline-flex; width: 1.5rem; height: 1.5rem; align-items: center; justify-content: center; border-radius: 50%;
               background: var(--accent-soft); color: var(--accent-dark); font-size: .85rem; }
.sec-head { display: flex; align-items: center; gap: .75rem; margin: .15rem 0 .8rem; padding-bottom: .6rem; border-bottom: 1px solid var(--line); }
.sec-no { flex: 0 0 auto; width: 2.2rem; height: 2.2rem; border-radius: 50%; background: var(--accent); color: #FFFFFF;
          display: flex; align-items: center; justify-content: center; font-weight: 700; font-size: 1.05rem; box-shadow: 0 2px 6px rgba(15,23,42,.2); }
.sec-title { font-size: 1.45rem; font-weight: 700; color: var(--text); line-height: 1.15; }
.sec-desc { font-size: .95rem; color: var(--muted); margin-top: .1rem; }
.status { display: flex; gap: .8rem; align-items: center; border-radius: 12px; padding: .7rem 1rem; margin: 0 0 .9rem; border: 1px solid; }
.status-ico { font-size: 1.5rem; line-height: 1; }
.status-title { font-weight: 700; font-size: 1.1rem; }
.status-sub { font-size: .95rem; margin-top: .1rem; }
.status.ok { background: var(--ok-soft); border-color: #BBE5CA; color: var(--ok); }
.status.warn { background: var(--warn-soft); border-color: #F6D9A4; color: var(--warn); }
.status.bad { background: var(--bad-soft); border-color: #F4C2C2; color: var(--bad); }
.kv-card { background: #FAFBFD; border: 1px solid var(--line); border-radius: 12px; padding: .6rem .85rem .7rem; height: 100%; }
.kv-title { font-weight: 700; color: var(--accent-dark); font-size: 1.05rem; margin-bottom: .35rem; padding-bottom: .3rem; border-bottom: 2px solid var(--accent-soft); }
.kv-row { display: flex; flex-direction: column; padding: .28rem 0; border-bottom: 1px dashed var(--line); }
.kv-row:last-child { border-bottom: 0; }
.kv-k { font-size: .85rem; color: var(--muted); }
.kv-v { font-size: 1rem; color: var(--text); font-weight: 500; word-break: break-word; }
.kv-v.bad { color: var(--bad); font-weight: 700; }
.kv-head { font-size: .9rem; font-weight: 700; color: var(--text2); margin: .35rem 0 .1rem; }
.pill { display: inline-block; border-radius: 999px; padding: .02rem .6rem; font-size: .85rem; font-weight: 600; }
.pill.warn { background: var(--warn-soft); color: var(--warn); }
.pill.ok { background: var(--ok-soft); color: var(--ok); }
.pill.muted { background: #EEF2F7; color: var(--muted); }
.feature { background: #FFFFFF; border: 1px solid var(--line); border-top: 5px solid var(--accent); border-radius: var(--radius);
           padding: 1.1rem 1.3rem; box-shadow: 0 1px 2px rgba(15,23,42,.05), 0 6px 18px rgba(15,23,42,.05); margin-bottom: .6rem; min-height: 11.5rem; }
.feature-ico { font-size: 2.2rem; line-height: 1; }
.feature-title { font-size: 1.5rem; font-weight: 700; color: var(--text); margin: .3rem 0 .15rem; }
.feature-desc { color: var(--muted); font-size: 1rem; margin-bottom: .4rem; }
.feature ul { margin: 0; padding-left: 1.2rem; color: var(--text2); font-size: .98rem; }
.sys-grid { display: flex; flex-wrap: wrap; gap: .45rem; }
.sys-chip { border-radius: 999px; padding: .15rem .8rem; font-size: .93rem; font-weight: 600; border: 1px solid; }
.sys-chip.ok { background: var(--ok-soft); color: var(--ok); border-color: #BBE5CA; }
.sys-chip.bad { background: var(--warn-soft); color: var(--warn); border-color: #F6D9A4; }
.foot { text-align: center; color: var(--muted); font-size: .9rem; margin-top: 1.4rem; }
</style>
"""


# ------------------------------------------------------------------ ตั้งค่าขนาดตัวอักษร
def load_ui_prefs():
    try:
        with open(_PREFS, encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_ui_prefs(**values):
    if "scale" in values:
        st.session_state["_ui_scale_saved"] = values["scale"]   # คงอยู่ข้ามหน้า (ช่องเลือกจะหายเมื่อออกจากหน้าแรก)
    if storage.sheets_enabled():
        return                                                   # โฮสต์หลายคน: ห้ามเขียนไฟล์ร่วม ไม่งั้นค่าของคนหนึ่งไปทับของทุกคน
    prefs = load_ui_prefs()
    prefs.update(values)
    try:
        os.makedirs(APP_DATA_DIR, exist_ok=True)
        with open(_PREFS, "w", encoding="utf-8") as fh:
            json.dump(prefs, fh, ensure_ascii=False)
    except Exception:
        pass


def current_scale():
    name = (st.session_state.get("ui_scale") or st.session_state.get("_ui_scale_saved")
            or (DEFAULT_SCALE if storage.sheets_enabled() else load_ui_prefs().get("scale", DEFAULT_SCALE)))
    return name if name in SCALES else DEFAULT_SCALE


def build_css(accent="home", scale_name=DEFAULT_SCALE):
    main, dark, soft = ACCENTS.get(accent, ACCENTS["home"])
    return (_CSS.replace("%ACCENT_DARK%", dark).replace("%ACCENT_SOFT%", soft).replace("%ACCENT%", main)
            .replace("%SCALE%", SCALES.get(scale_name, SCALES[DEFAULT_SCALE])).replace("%FONT%", _FONT))


def inject_css(accent="home"):
    st.markdown(build_css(accent, current_scale()), unsafe_allow_html=True)
