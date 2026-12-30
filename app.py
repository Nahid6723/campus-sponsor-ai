import hmac
import io
import json
import re
from urllib.parse import quote_plus

import streamlit as st
from google import genai
from google.genai import types
from PIL import Image
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# ---------------- Document Style & AI Settings ----------------

FONT_NAME = "Times New Roman"
NAVY_HEX = "1B365D"
LIGHT_BG_HEX = "F4F6F9"
BORDER_HEX = "CBD5E1"
MUTED_HEX = "4B5563"

NAVY_RGB = RGBColor(0x1B, 0x36, 0x5D)
TEXT_RGB = RGBColor(0x1F, 0x29, 0x37)
MUTED_RGB = RGBColor(0x4B, 0x55, 0x63)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)
WARN_RGB = RGBColor(0x99, 0x1B, 0x1B)

CONTENT_WIDTH_IN = 6.87  # A4 (8.27 in) - 0.7 in left - 0.7 in right

MODELS_TO_TRY = [
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-3.6-flash",
    "gemini-helium",
]

RETRYABLE_ERROR_CODES = (
    "503",
    "500",
    "429",
    "404",
    "NOT_FOUND",
    "UNAVAILABLE",
    "INTERNAL",
    "RESOURCE_EXHAUSTED",
)

AUTH_ERROR_CODES = (
    "401",
    "UNAUTHENTICATED",
    "API_KEY_INVALID",
)

SPONSOR_SCHEMA = {
    "type": "object",
    "properties": {
        "sponsorship_title": {"type": "string"},
        "executive_summary": {"type": "string"},
        "requirements": {"type": "array", "items": {"type": "string"}},
        "deliverables": {"type": "array", "items": {"type": "string"}},
        "companies": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "priority": {"type": "string"},
                    "brand_name": {"type": "string"},
                    "parent_company": {"type": "string"},
                    "fit_reason_bn": {"type": "string"},
                    "google_query": {"type": "string"},
                    "linkedin_query": {"type": "string"},
                    "email_subject": {"type": "string"},
                    "email_body": {"type": "string"},
                },
                "required": [
                    "priority",
                    "brand_name",
                    "parent_company",
                    "fit_reason_bn",
                    "google_query",
                    "linkedin_query",
                    "email_subject",
                    "email_body",
                ],
            },
        },
        "call_script_bn": {"type": "string"},
    },
    "required": [
        "sponsorship_title",
        "executive_summary",
        "requirements",
        "deliverables",
        "companies",
        "call_script_bn",
    ],
}

SYSTEM_INSTRUCTION = """You write practical sponsorship proposals and outreach emails for university events in Bangladesh.

STRICT WRITING RULES (follow every rule):
1. Level: Clear B2-level English. Short, direct sentences with common words. A real university faculty member or student organizer should sound natural reading it out loud.
2. Zero exaggeration and zero AI-style polish: Do not inflate small facts, do not flatter the company with empty praise, and do not add dramatic claims. Every sentence and every word must earn its place.
3. Banned words and phrases: "I hope this email finds you well", "flagship", "groundbreaking", "unparalleled", "vibrant", "high-energy", "fantastic", "incredible", "amazing", "exciting", "thrilling", "seamlessly", "leverage", "synergy", "elevate", "unlock", "dynamic", "unique opportunity", "thriving", "massive", "immense", "esteemed", "prestigious", "delve", "testament", "paramount", "vital", "crucial", "pivotal", "landscape", "foster", "empower", "game-changer", "reaching out to explore".
4. Facts and tentative numbers: If the breakdown marks any group (such as Alumni) as not finalized, state it carefully (for example: "including invited alumni who work in the industry") rather than promising a fixed count.
5. Honesty about companies: List 6 to 7 real, well-known brands operating in Bangladesh across "1st Priority" (2-3), "2nd Priority" (2), and "3rd Priority" (2). Never invent emails or phone numbers. If you are not sure of a brand's current parent company, write "Verify parent company" instead of guessing or mixing two unrelated groups.
6. Format of email_body: Plain English text only. No markdown asterisks, no brackets like [Your Name], no "Best regards" or signature at the end (the app adds the signature). Start with "Dear [Brand] Marketing Team," and keep each email short (about 110 to 150 words) and specific to that brand.
7. Bengali text ("fit_reason_bn" and "call_script_bn"): Plain, polite, natural Bengali. Avoid exaggerated words (no "দারুণ", "অবিশ্বাস্য", "চমৎকার সুযোগ").
8. Output format: Return strictly valid JSON only matching the requested schema, with no extra text or markdown fences."""


# ---------------- Secrets & Auth Helpers ----------------

def get_secret(key, default=""):
    try:
        val = st.secrets.get(key, default)
        return str(val).strip() if val is not None else default
    except Exception:
        return default


def require_password():
    app_password = get_secret("APP_PASSWORD")
    if not app_password:
        return False
    if st.session_state.get("authenticated", False):
        return True

    st.title("Campus Event Sponsorship Agent")
    st.info("অ্যাপটি ব্যবহার করতে পাসওয়ার্ড দিন।")
    with st.form("login_form"):
        entered_password = st.text_input("পাসওয়ার্ড", type="password")
        login_btn = st.form_submit_button("প্রবেশ করুন", use_container_width=True)
    if login_btn:
        if hmac.compare_digest(
            entered_password.encode("utf-8"),
            app_password.encode("utf-8"),
        ):
            st.session_state["authenticated"] = True
            st.rerun()
        else:
            st.error("পাসওয়ার্ড সঠিক নয়। আবার চেষ্টা করুন।")
    st.stop()


# ---------------- Word Formatting Helpers ----------------

def set_rfonts(rPr, font_name=FONT_NAME, set_cs=True):
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    if set_cs:
        rFonts.set(qn("w:cs"), font_name)


def set_run_size_xml(rPr, size_pt):
    val = str(int(size_pt * 2))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), val)


def style_run(run, size_pt=12, bold=False, italic=False, color=TEXT_RGB, set_cs=True):
    run.font.name = FONT_NAME
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    set_rfonts(rPr, FONT_NAME, set_cs=set_cs)
    set_run_size_xml(rPr, size_pt)
    return run


def configure_normal_style(doc):
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(12)
    normal.font.color.rgb = TEXT_RGB
    rPr = normal.element.get_or_add_rPr()
    set_rfonts(rPr, FONT_NAME, set_cs=True)
    set_run_size_xml(rPr, 12)


def set_table_col_widths(table, widths_in):
    table.autofit = False
    tblPr = table._tbl.tblPr

    total_dxa = int(round(sum(widths_in) * 1440))
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is None:
        tblLayout = OxmlElement("w:tblLayout")
        tblPr.append(tblLayout)
    tblLayout.set(qn("w:type"), "fixed")

    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w in widths_in:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w * 1440))))
            tblGrid.append(gc)

    for row in table.rows:
        for idx, w in enumerate(widths_in):
            cell = row.cells[idx]
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(int(round(w * 1440))))
            tcW.set(qn("w:type"), "dxa")


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:shd"))
    if old is not None:
        tcPr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def remove_table_borders(table):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def set_table_borders(table, color=BORDER_HEX, sz="4"):
    tblPr = table._tbl.tblPr
    old = tblPr.find(qn("w:tblBorders"))
    if old is not None:
        tblPr.remove(old)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def add_paragraph_border(paragraph, side="bottom", color=NAVY_HEX, sz="8", space="4"):
    pPr = paragraph._p.get_or_add_pPr()
    old = pPr.find(qn("w:pBdr"))
    if old is not None:
        pPr.remove(old)
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:{side} w:val="single" w:sz="{sz}" w:space="{space}" w:color="{color}"/>'
        '</w:pBdr>'
    )
    pPr.append(pBdr)


def set_cell_padding(cell, top=65, bottom=65, left=105, right=105):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:tcMar"))
    if old is not None:
        tcPr.remove(old)
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        '</w:tcMar>'
    )
    tcPr.append(tcMar)


def add_hyperlink(paragraph, text, url, color_hex="1B365D", size_pt=12):
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    set_rfonts(rPr, FONT_NAME, set_cs=True)
    set_run_size_xml(rPr, size_pt)

    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    rPr.append(c)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rPr.append(u)

    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def normalize_logo(raw_bytes, max_w_in=1.65, max_h_in=0.48):
    img = Image.open(io.BytesIO(raw_bytes)).convert("RGBA")
    w_px, h_px = img.size
    scale = min(max_w_in / max(w_px, 1), max_h_in / max(h_px, 1))
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf, Inches(w_px * scale), Inches(h_px * scale)


def build_signature_block(contact_name, contact_role, organizer, contact_phone, contact_email):
    lines = ["Best regards,", ""]
    if contact_name:
        lines.append(contact_name)
    if contact_role:
        lines.append(contact_role)
    if organizer:
        lines.append(organizer)
    if contact_phone:
        lines.append(f"Phone: {contact_phone}")
    if contact_email:
        lines.append(f"Email: {contact_email}")
    return "\n".join(lines)


def clean_plain_text(text):
    if text is None:
        return ""
    return str(text).replace("**", "").replace("__", "").strip()


# ---------------- AI Response Helpers ----------------

def parse_json_response(raw_text):
    if not raw_text or not raw_text.strip():
        raise ValueError("AI থেকে কোনো টেক্সট পাওয়া যায়নি। আবার চেষ্টা করুন।")
    cleaned = raw_text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start != -1 and end != -1 and end > start:
        cleaned = cleaned[start : end + 1]
    try:
        parsed = json.loads(cleaned, strict=False)
    except json.JSONDecodeError:
        fixed = re.sub(r",\s*([}\]])", r"\1", cleaned)
        parsed = json.loads(fixed, strict=False)

    if not isinstance(parsed, dict):
        raise ValueError("AI থেকে সঠিক JSON অবজেক্ট পাওয়া যায়নি।")
    if not isinstance(parsed.get("companies"), list) or not parsed.get("companies"):
        raise ValueError("AI থেকে স্পন্সর কোম্পানির তালিকা খালি এসেছে।")
    return parsed


def generate_sponsor_data(client, prompt):
    try:
        gen_config = types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
            response_json_schema=SPONSOR_SCHEMA,
        )
    except TypeError:
        gen_config = types.GenerateContentConfig(
            system_instruction=SYSTEM_INSTRUCTION,
            response_mime_type="application/json",
        )

    last_err = None
    failed_models = []
    for m_name in MODELS_TO_TRY:
        try:
            response = client.models.generate_content(
                model=m_name,
                contents=prompt,
                config=gen_config,
            )
            data = parse_json_response(response.text)
            return data, m_name
        except (json.JSONDecodeError, ValueError) as err:
            last_err = err
            failed_models.append(m_name)
            continue
        except Exception as err:
            last_err = err
            err_text = str(err)
            if any(code in err_text for code in AUTH_ERROR_CODES):
                raise
            if any(code in err_text for code in RETRYABLE_ERROR_CODES):
                failed_models.append(m_name)
