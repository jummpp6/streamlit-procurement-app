"""ส่วนประกอบหน้าจอที่สร้างเอง (ตัวสร้าง HTML ล้วน + ตัวช่วยเรียก st.markdown)

ข้อความจากผู้ใช้ทุกจุดถูก html.escape ก่อนเสมอ
"""
import html
import re

try:
    import streamlit as st
except ImportError:  # ทดสอบตัวสร้าง HTML ได้โดยไม่ต้องมี Streamlit
    st = None


def esc(value):
    return html.escape(str(value), quote=True)


def _md(markup):
    st.markdown(markup, unsafe_allow_html=True)


# ------------------------------------------------------------------ ตัวสร้าง HTML
def hero_html(title, subtitle=""):
    sub = f'<div class="hero-sub">{esc(subtitle)}</div>' if subtitle else ""
    return f'<div class="hero"><div class="hero-title">{esc(title)}</div>{sub}</div>'


def stepper_html(labels):
    chips = "".join(f'<span class="step-chip"><b>{i}</b>{esc(t)}</span>' for i, t in enumerate(labels, 1))
    return f'<div class="stepper">{chips}</div>'


def section_header_html(no, title, desc=""):
    d = f'<div class="sec-desc">{esc(desc)}</div>' if desc else ""
    return (f'<div class="sec-head"><div class="sec-no">{esc(no)}</div>'
            f'<div><div class="sec-title">{esc(title)}</div>{d}</div></div>')


def parse_numbered_title(text):
    """'👥 2. คำสั่งคณะกรรมการ' -> ('2', 'คำสั่งคณะกรรมการ')  ไม่มีเลขนำหน้า -> ('•', ข้อความเดิม)"""
    m = re.match(r"^\W*?(\d+)\.\s*(.+)$", text.strip())
    return (m.group(1), m.group(2)) if m else ("•", text.strip())


def kv_card_html(title, rows):
    """rows: [(ป้าย, ค่า)] หรือ [(ป้าย, ค่า, kind)]  kind: '' | 'bad' | 'muted' | 'head'
    ค่าว่าง -> ป้าย 'ยังไม่ได้กรอก'"""
    out = [f'<div class="kv-card"><div class="kv-title">{esc(title)}</div>']
    for row in rows:
        label, value = row[0], row[1]
        kind = row[2] if len(row) > 2 else ""
        if kind == "head":
            out.append(f'<div class="kv-head">{esc(label)}</div>')
            continue
        if value is None or str(value).strip() == "":
            shown = '<span class="pill warn">ยังไม่ได้กรอก</span>'
        elif kind == "muted":
            shown = f'<span class="pill muted">{esc(value)}</span>'
        else:
            shown = esc(value)
        cls = " bad" if kind == "bad" else ""
        out.append(f'<div class="kv-row"><span class="kv-k">{esc(label)}</span><span class="kv-v{cls}">{shown}</span></div>')
    out.append("</div>")
    return "".join(out)


def status_html(errors, warnings):
    if errors:
        sub = " · ".join(errors[:2]) + (f" · และอีก {len(errors) - 2} รายการ" if len(errors) > 2 else "")
        extra = f" · ข้อควรตรวจสอบ {len(warnings)} รายการ" if warnings else ""
        return (f'<div class="status bad"><div class="status-ico">⛔</div><div>'
                f'<div class="status-title">ยังสร้างเอกสารไม่ได้ — ต้องแก้ไข {len(errors)} รายการ{esc(extra)}</div>'
                f'<div class="status-sub">{esc(sub)}</div></div></div>')
    if warnings:
        sub = " · ".join(warnings[:2]) + (f" · และอีก {len(warnings) - 2} รายการ" if len(warnings) > 2 else "")
        return (f'<div class="status warn"><div class="status-ico">⚠️</div><div>'
                f'<div class="status-title">พร้อมสร้างเอกสาร — มีข้อควรตรวจสอบ {len(warnings)} รายการ</div>'
                f'<div class="status-sub">{esc(sub)}</div></div></div>')
    return ('<div class="status ok"><div class="status-ico">✅</div><div>'
            '<div class="status-title">ข้อมูลครบถ้วน พร้อมสร้างเอกสาร</div></div></div>')


def feature_html(icon, title, desc, bullets):
    items = "".join(f"<li>{esc(b)}</li>" for b in bullets)
    return (f'<div class="feature"><div class="feature-ico">{esc(icon)}</div>'
            f'<div class="feature-title">{esc(title)}</div><div class="feature-desc">{esc(desc)}</div><ul>{items}</ul></div>')


def sys_chips_html(items):
    chips = "".join(f'<span class="sys-chip {"ok" if ok else "bad"}">{"✓" if ok else "!"} {esc(t)}</span>' for t, ok in items)
    return f'<div class="sys-grid">{chips}</div>'


# ------------------------------------------------------------------ ตัวช่วยเรียกใช้ในหน้า
def hero(title, subtitle=""):
    _md(hero_html(title, subtitle))


def stepper(labels):
    _md(stepper_html(labels))


def section_header(no, title, desc=""):
    _md(section_header_html(no, title, desc))


def section_header_text(text, desc=""):
    no, title = parse_numbered_title(text)
    _md(section_header_html(no, title, desc))


def kv_card(title, rows):
    _md(kv_card_html(title, rows))
