import io
import logging
import os
import re
import zipfile
from datetime import date

import docx
import openpyxl
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd
import pypdf
import streamlit as st

logging.getLogger("pypdf").setLevel(logging.ERROR)

try:
    import pytesseract
    from PIL import Image
    HAS_OCR = True
except Exception:
    HAS_OCR = False

st.set_page_config(
    page_title="Conversational CV Screener",
    page_icon="💬",
    layout="wide",
)

STOP_WORDS = {
    "a", "an", "and", "are", "as", "at", "be", "by", "for", "from", "has", "have",
    "in", "is", "it", "of", "on", "or", "that", "the", "to", "with", "who", "whom",
    "chahiye", "chahte", "chahta", "chara", "karna", "karein", "karo", "kardo",
    "ho", "hai", "hain", "mein", "me", "ka", "ki", "ke", "se", "aur", "bhi", "bhee",
    "wala", "wali", "wale", "kiya", "kiye", "jiska", "jiski", "jinke", "profile",
    "candidate", "candidates", "cv", "cvs", "resume", "resumes", "folder", "zip",
    "pdf", "image", "shortlist", "shortlisting", "score", "cut", "cutoff", "only",
    "minimum", "min", "years", "year", "yrs", "yr", "experience", "exp", "role",
    "city", "area", "top", "best", "batao", "batayein", "dikhao", "dikhaein", "kaun",
    "kya", "kitna", "kitne", "kiska", "kiski", "wale", "walo", "rakho", "rakhein",
}

CITIES_KNOWN = [
    "Karachi", "Lahore", "Multan", "Islamabad", "Peshawar", "Rawalpindi",
    "Faisalabad", "Hyderabad", "Quetta", "SITE Area", "Zia Colony"
]
VALID_EXTS = (".pdf", ".docx", ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff", ".txt")


@st.cache_data(show_spinner=False)
def ocr_image_cached(img_bytes: bytes) -> str:
    if not HAS_OCR:
        return ""
    try:
        img = Image.open(io.BytesIO(img_bytes))
        img.thumbnail((1600, 1600))
        return pytesseract.image_to_string(img, config="--psm 6") or ""
    except Exception:
        return ""


@st.cache_data(show_spinner=False)
def parse_single_cv_cached(bname: str, data: bytes, run_ocr: bool) -> dict:
    ext = os.path.splitext(bname)[1].lower()
    text_parts = []
    used_ocr = False
    try:
        if ext == ".pdf":
            reader = pypdf.PdfReader(io.BytesIO(data))
            for page in reader.pages[:6]:
                t = page.extract_text()
                if t and t.strip():
                    text_parts.append(t)
            joined = "\n".join(text_parts).strip()
            if len(joined) < 40 and run_ocr and HAS_OCR:
                for page in reader.pages[:3]:
                    for img_obj in getattr(page, "images", [])[:2]:
                        ocr_txt = ocr_image_cached(img_obj.data)
                        if ocr_txt.strip():
                            text_parts.append(ocr_txt)
                            used_ocr = True
        elif ext == ".docx":
            doc = docx.Document(io.BytesIO(data))
            for p in doc.paragraphs:
                if p.text.strip():
                    text_parts.append(p.text)
            for table in doc.tables:
                for row in table.rows:
                    row_txt = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                    if row_txt:
                        text_parts.append(row_txt)
        elif ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff"):
            if run_ocr and HAS_OCR:
                used_ocr = True
                ocr_txt = ocr_image_cached(data)
                if ocr_txt.strip():
                    text_parts.append(ocr_txt)
        elif ext == ".txt":
            text_parts.append(data.decode("utf-8", errors="ignore"))
    except Exception:
        return {
            "name": clean_candidate_name(bname),
            "text": "",
            "phone": "Not Listed",
            "email": "Not Listed",
            "exp": 0,
            "edu": "Not Specified",
            "city": "Not Specified",
            "used_ocr": used_ocr,
            "is_image_only": ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff", ".pdf"),
        }

    full_text = "\n".join(text_parts)
    return {
        "name": clean_candidate_name(bname),
        "text": full_text,
        "phone": extract_phone(full_text) if full_text.strip() else "Not Listed",
        "email": extract_email(full_text) if full_text.strip() else "Not Listed",
        "exp": extract_experience(full_text) if full_text.strip() else 0,
        "edu": extract_education(full_text) if full_text.strip() else "Not Specified",
        "city": extract_city_from_text(full_text) if full_text.strip() else "Not Specified",
        "used_ocr": used_ocr,
        "is_image_only": len(full_text.strip()) < 35,
    }


def clean_candidate_name(filename: str) -> str:
    base = os.path.splitext(filename)[0]
    base = re.sub(r"^resume[_\-\s]*", "", base, flags=re.IGNORECASE)
    base = re.sub(r"^(cv|profile)[_\-\s]*", "", base, flags=re.IGNORECASE)
    base = re.sub(r"[._\-]+", " ", base)
    base = re.sub(r"([a-z])([A-Z])", r"\1 \2", base)
    base = re.sub(r"\s+", " ", base).strip()
    return base.title() if base else "Unknown Candidate"


def extract_phone(text: str) -> str:
    collapsed = re.sub(r"(?<=\d)\s+(?=\d)", "", text)
    patterns = [
        r"(?:\+92|0092|92)?[\s\-\.]?0?3\d{2}[\s\-\.]?\d{7}",
        r"03\d{9}",
        r"021[\s\-]?\d{7,8}",
    ]
    for pat in patterns:
        m = re.search(pat, collapsed)
        if m:
            digits = re.sub(r"[^\d+]", "", m.group(0))
            if digits.startswith("0092"):
                digits = "+92" + digits[4:]
            elif digits.startswith("92") and len(digits) == 12:
                digits = "+" + digits
            if digits.startswith("03") and len(digits) == 11:
                return f"+92-{digits[1:4]}-{digits[4:]}"
            if digits.startswith("+923") and len(digits) == 13:
                return f"+92-{digits[3:6]}-{digits[6:]}"
            return digits
    return "Not Listed"


def extract_email(text: str) -> str:
    m = re.search(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", text)
    return m.group(0).lower() if m else "Not Listed"


def extract_experience(text: str) -> int:
    t = text.lower()
    exp_matches = re.findall(
        r"(\d{1,2})(?:\+)?\s*(?:years?|yrs?)(?:\s+of)?\s+(?:experience|exp|work|sales|marketing|operations|driving|accounting|warehouse|delivery)",
        t,
    )
    if exp_matches:
        nums = [int(x) for x in exp_matches if 0 <= int(x) <= 30]
        if nums:
            return max(nums)
    years = [int(y) for y in re.findall(r"\b(200\d|201\d|202[0-6])\b", t)]
    if len(years) >= 2:
        span = max(years) - min(years)
        if 1 <= span <= 25:
            return min(span, 15)
    return 0


def extract_education(text: str) -> str:
    t = text.lower()
    if re.search(r"\b(mba|master|ms\b|m\.com|msc|ma\b)\b", t):
        return "Masters / MBA"
    if re.search(r"\b(bba|b\.com|bcom|bs\b|bsc|ba\b|bachelor|graduate|graduation)\b", t):
        return "Bachelors / Graduate"
    if re.search(r"\b(inter|intermediate|f\.sc|fsc|fa\b|i\.com|icom|a-level|hsc|dae|d\.ae)\b", t):
        return "Intermediate / Diploma"
    if re.search(r"\b(matric|ssc|o-level)\b", t):
        return "Matriculation"
    return "Not Specified"


def extract_city_from_text(text: str) -> str:
    t = text.lower()
    for c in CITIES_KNOWN:
        if c.lower() in t:
            return c
    return "Not Specified"


def default_criteria() -> dict:
    return {
        "raw_prompt": "",
        "label": "Custom_Profile",
        "exp_min": 0,
        "cutoff": 70,
        "cities": [],
        "keywords": [],
        "top_n": None,
    }


def update_criteria_from_chat(current: dict, msg_text: str) -> tuple[dict, str]:
    p = (msg_text or "").strip()
    p_low = p.lower()
    crit = dict(current or default_criteria())
    crit["keywords"] = list(crit.get("keywords", []))
    crit["cities"] = list(crit.get("cities", []))

    is_reset = any(w in p_low for w in ["reset", "naya shuru", "naye sire", "clear filter", "sab hatao"])
    if is_reset:
        crit = default_criteria()
        p_low = re.sub(r"\b(reset|clear filter|sab hatao)\b", "", p_low).strip()

    is_refinement = any(w in p_low for w in [
        "aur ", "bhi ", "sirf ", "only ", "kar do", "kardo", "kar dein", "badha", "kam kar",
        "top ", "pehle ", "inmein se", "inme se", "inko ", "unko "
    ]) and not is_reset and bool(crit.get("raw_prompt"))

    m_top = re.search(r"\b(?:top|best|pehle)\s+(\d{1,2})\b", p_low)
    if m_top:
        crit["top_n"] = max(1, min(50, int(m_top.group(1))))
    elif any(w in p_low for w in ["sab dikhao", "all candidates", "no top limit"]):
        crit["top_n"] = None

    m_exp = re.search(r"(\d{1,2})\s*\+?\s*(?:years?|yrs?|year|yr|saal)", p_low)
    if m_exp:
        crit["exp_min"] = int(m_exp.group(1))

    m_cut = re.search(r"(?:score|cutoff|cut-off|above|over|at least|>=)\s*(\d{2,3})", p_low)
    if m_cut:
        val = int(m_cut.group(1))
        if 20 <= val <= 100:
            crit["cutoff"] = val

    mentioned_cities = [c for c in CITIES_KNOWN if c.lower() in p_low]
    if mentioned_cities:
        if is_refinement:
            for c in mentioned_cities:
                if c not in crit["cities"]:
                    crit["cities"].append(c)
        else:
            crit["cities"] = mentioned_cities
    elif not is_refinement:
        crit["cities"] = []

    phrases = re.findall(r"\"([^\"]+)\"|\x27([^\x27]+)\x27", p)
    quoted_terms = [a or b for a, b in phrases if (a or b).strip()]
    tokens = re.findall(r"[a-zA-Z0-9+#./&-]{2,}", p_low)
    new_kws = []
    for tok in tokens:
        if tok in STOP_WORDS or tok.isdigit():
            continue
        if tok not in new_kws:
            new_kws.append(tok)
    for qt in quoted_terms:
        ql = qt.strip().lower()
        if ql and ql not in new_kws:
            new_kws.insert(0, ql)

    if is_refinement:
        for k in new_kws:
            if k not in crit["keywords"]:
                crit["keywords"].append(k)
        crit["keywords"] = crit["keywords"][:20]
        crit["raw_prompt"] = (crit["raw_prompt"] + " | " + p).strip(" |")
    else:
        if new_kws or m_exp or mentioned_cities or m_cut:
            crit["keywords"] = new_kws[:20]
            if not m_exp:
                crit["exp_min"] = 0
            if not m_cut:
                crit["cutoff"] = 70
        crit["raw_prompt"] = p if p else crit.get("raw_prompt", "")

    label_src = crit["raw_prompt"] or "Custom_Profile"
    crit["label"] = re.sub(r"[^A-Za-z0-9]+", "_", label_src[:32]).strip("_") or "Custom_Profile"
    mode = "refined" if is_refinement else "fresh"
    return crit, mode


def is_lookup_question(msg_text: str, records: list[dict]) -> dict | None:
    low = (msg_text or "").strip().lower()
    if any(k in low for k in ["cutoff", "cut-off", "score above", "score over", "exp", "experience", "saal", "years", "yrs"]):
        return None
    for rec in records:
        name_low = rec["name"].lower()
        parts = [pt for pt in name_low.split() if len(pt) >= 3]
        if name_low in low or any(re.search(r"\b" + re.escape(pt) + r"\b", low) for pt in parts[:2]):
            if any(q in low for q in ["kaun", "kya", "kitna", "experience", "exp", "phone", "number", "contact", "email", "city", "education", "detail", "details", "batao", "batayein", "kahan", "where", "who"]):
                return rec
    return None


def score_against_chat(text: str, exp: int, city_found: str, criteria: dict) -> tuple[int, str]:
    t = text.lower()
    kws = criteria.get("keywords", [])
    exp_min = criteria.get("exp_min", 0)
    req_cities = criteria.get("cities", [])

    hits = [k for k in kws if k in t]
    city_ok = any(rc.lower() in t for rc in req_cities) if req_cities else (city_found != "Not Specified")

    if not kws:
        score = 72
    else:
        match_ratio = len(hits) / max(1, min(len(kws), 6))
        score = int(round(42 + min(match_ratio, 1.0) * 42 + min(len(hits) * 3, 12)))

    if exp_min > 0:
        score += 6 if exp >= exp_min else -10
    elif exp > 0:
        score += min(exp, 4)

    if req_cities:
        score += 5 if city_ok else -6

    score = max(25, min(99, score))
    parts = []
    parts.append("Matched: " + ", ".join(hits[:4]) if hits else "Low keyword match")
    parts.append(f"Exp: {exp} yrs")
    if req_cities:
        parts.append("City match" if city_ok else "City not matched")
    elif city_found != "Not Specified":
        parts.append(f"City: {city_found}")
    return score, "; ".join(parts) + "."


def build_fast_excel_bytes(df: pd.DataFrame, profile_title: str, source_name: str, zip_name: str, run_date_str: str) -> bytes:
    wb = openpyxl.Workbook()
    navy = "1B365D"
    teal = "2C5E8A"
    sub_bg = "E8EEF5"
    zebra = "F7F9FC"
    white = "FFFFFF"
    border_clr = "D0D7DE"

    thin = Side(style="thin", color=border_clr)
    med_navy = Side(style="medium", color=navy)
    grid_b = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_b = Border(left=thin, right=thin, top=med_navy, bottom=med_navy)

    f_title = Font(name="Calibri", size=13, bold=True, color=white)
    f_sub = Font(name="Calibri", size=10, italic=True, color="334155")
    f_hdr = Font(name="Calibri", size=11, bold=True, color=white)
    f_data = Font(name="Calibri", size=10, color="1E293B")
    f_bold = Font(name="Calibri", size=10, bold=True, color="1E293B")
    f_kpi_lbl = Font(name="Calibri", size=9, bold=True, color="475569")
    f_kpi_val = Font(name="Calibri", size=16, bold=True, color=navy)

    fill_navy = PatternFill("solid", fgColor=navy)
    fill_teal = PatternFill("solid", fgColor=teal)
    fill_sub = PatternFill("solid", fgColor=sub_bg)
    fill_zebra = PatternFill("solid", fgColor=zebra)
    fill_white = PatternFill("solid", fgColor=white)

    last_row = len(df) + 3
    short_df = df[df["Status"] == "Shortlisted"].reset_index(drop=True)
    short_last = len(short_df) + 3

    ws_d = wb.active
    ws_d.title = "Dashboard"
    ws_d.merge_cells("A1:H1")
    ws_d["A1"] = f"CHAT PROFILE SCREENING — {profile_title[:75]} ({run_date_str})"
    ws_d["A1"].font = f_title
    ws_d["A1"].fill = fill_navy
    ws_d["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_d.row_dimensions[1].height = 30

    ws_d.merge_cells("A2:H2")
    ws_d["A2"] = f"Source: {source_name} ({len(df)} CVs) | Paired Shortlist ZIP: {zip_name}"
    ws_d["A2"].font = f_sub
    ws_d["A2"].fill = fill_sub
    ws_d["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    q = chr(34)
    kpis = [
        ("A", "B", "TOTAL CVS SCREENED", "=COUNTA('Full Screening Log'!A4:A" + str(last_row) + ")"),
        ("C", "D", "SHORTLISTED (IN ZIP)", "=COUNTIF('Full Screening Log'!I4:I" + str(last_row) + "," + q + "Shortlisted" + q + ")"),
        ("E", "F", "AVG SHORTLIST SCORE", "=IFERROR(AVERAGEIF('Full Screening Log'!I4:I" + str(last_row) + "," + q + "Shortlisted" + q + ",'Full Screening Log'!H4:H" + str(last_row) + "),0)"),
        ("G", "H", "MANUAL OCR REVIEW", "=COUNTIF('Full Screening Log'!I4:I" + str(last_row) + "," + q + "Needs OCR / Manual Review" + q + ")"),
    ]
    for c1, c2, lbl, formula in kpis:
        ws_d.merge_cells(f"{c1}4:{c2}4")
        ws_d.merge_cells(f"{c1}5:{c2}5")
        ws_d[f"{c1}4"] = lbl
        ws_d[f"{c1}4"].font = f_kpi_lbl
        ws_d[f"{c1}4"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"{c1}4"].fill = fill_zebra
        ws_d[f"{c1}5"] = formula
        ws_d[f"{c1}5"].font = f_kpi_val
        ws_d[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"{c1}5"].fill = fill_white
        ws_d[f"{c1}5"].number_format = "0.0" if "AVERAGEIF" in formula else "#,##0"
        for r in (4, 5):
            for col_let in (c1, c2):
                ws_d[f"{col_let}{r}"].border = grid_b

    ws_d["A7"] = "Screening Status"
    ws_d["B7"] = "Count"
    ws_d["C7"] = "Share"
    for col_let in ("A", "B", "C"):
        cell = ws_d[f"{col_let}7"]
        cell.font = f_hdr
        cell.fill = fill_teal
        cell.alignment = Alignment(horizontal="center" if col_let != "A" else "left", vertical="center")
        cell.border = hdr_b

    status_list = ["Shortlisted", "Backup / Pool", "Needs OCR / Manual Review", "Not Shortlisted"]
    for idx, st_label in enumerate(status_list, start=8):
        ws_d[f"A{idx}"] = st_label
        ws_d[f"A{idx}"].font = f_bold
        ws_d[f"B{idx}"] = f"=COUNTIF('Full Screening Log'!$I$4:$I${last_row}, A{idx})"
        ws_d[f"B{idx}"].font = f_data
        ws_d[f"B{idx}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"B{idx}"].number_format = "#,##0"
        ws_d[f"C{idx}"] = f"=IF($B$12>0, B{idx}/$B$12, 0)"
        ws_d[f"C{idx}"].font = f_data
        ws_d[f"C{idx}"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"C{idx}"].number_format = "0.0%"
        for col_let in ("A", "B", "C"):
            ws_d[f"{col_let}{idx}"].border = grid_b

    ws_d["A12"] = "Total"
    ws_d["A12"].font = f_bold
    ws_d["A12"].fill = fill_sub
    ws_d["B12"] = "=SUM(B8:B11)"
    ws_d["B12"].font = f_bold
    ws_d["B12"].alignment = Alignment(horizontal="center", vertical="center")
    ws_d["B12"].fill = fill_sub
    ws_d["B12"].number_format = "#,##0"
    ws_d["C12"] = "=SUM(C8:C11)"
    ws_d["C12"].font = f_bold
    ws_d["C12"].alignment = Alignment(horizontal="center", vertical="center")
    ws_d["C12"].fill = fill_sub
    ws_d["C12"].number_format = "0.0%"
    for col_let in ("A", "B", "C"):
        ws_d[f"{col_let}12"].border = hdr_b

    for col_let, w in {"A": 28, "B": 16, "C": 14, "D": 4, "E": 16, "F": 16, "G": 16, "H": 16}.items():
        ws_d.column_dimensions[col_let].width = w

    s_headers = ["Candidate ID", "Full Name", "Contact Number", "Email Address", "City / Location", "Exp (Yrs)", "Education", "Score", "Pipeline Status", "CV File in ZIP", "Screening Notes"]
    badge_fills = {
        "Shortlisted": (PatternFill("solid", fgColor="DCFCE7"), Font(name="Calibri", size=10, bold=True, color="166534")),
        "Backup / Pool": (PatternFill("solid", fgColor="E0F2FE"), Font(name="Calibri", size=10, bold=True, color="075985")),
        "Needs OCR / Manual Review": (PatternFill("solid", fgColor="FEF3C7"), Font(name="Calibri", size=10, bold=True, color="92400E")),
        "Not Shortlisted": (PatternFill("solid", fgColor="FEE2E2"), Font(name="Calibri", size=10, bold=True, color="991B1B")),
    }

    ws_s = wb.create_sheet(title="Shortlisted Candidates")
    ws_s.merge_cells("A1:K1")
    ws_s["A1"] = f"SHORTLISTED CANDIDATES — {profile_title[:75]}"
    ws_s["A1"].font = f_title
    ws_s["A1"].fill = fill_navy
    ws_s["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for idx, h in enumerate(s_headers, start=1):
        c = ws_s.cell(row=3, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_teal
        c.alignment = Alignment(horizontal="center" if idx in (1, 6, 8, 9) else "left", vertical="center")
        c.border = hdr_b

    for r_i, row in short_df.iterrows():
        er = r_i + 4
        row_fill = fill_zebra if r_i % 2 == 1 else fill_white
        vals = [
            row["Candidate ID"], row["Full Name"], row["Contact Number"], row["Email Address"],
            row["City / Location"], row["Exp (Yrs)"], row["Education"], row["Score"],
            "Shortlisted", row["CV File in ZIP"], row["Screening Notes"]
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_s.cell(row=er, column=c_i, value=v)
            c.font = f_bold if c_i in (1, 2, 8) else f_data
            c.fill = row_fill
            c.border = grid_b
            c.alignment = Alignment(horizontal="center" if c_i in (1, 6, 8, 9) else "left", vertical="center")

    if len(short_df) > 0:
        ws_s.freeze_panes = "A4"
        ws_s.auto_filter.ref = f"A3:K{short_last}"
        dv = DataValidation(type="list", formula1=q + "Shortlisted,Called - Interested,Interview Scheduled,No Answer,Rejected" + q, allow_blank=True)
        ws_s.add_data_validation(dv)
        dv.add(f"I4:I{short_last}")
        ws_s.conditional_formatting.add(f"H4:H{short_last}", ColorScaleRule(start_type="num", start_value=70, start_color="FEF9C3", end_type="num", end_value=98, end_color="86EFAC"))

    ws_a = wb.create_sheet(title="Full Screening Log")
    ws_a.merge_cells("A1:K1")
    ws_a["A1"] = f"FULL SCREENING LOG ({len(df)} CVS) — {profile_title[:75]}"
    ws_a["A1"].font = f_title
    ws_a["A1"].fill = fill_navy
    ws_a["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for idx, h in enumerate(s_headers, start=1):
        c = ws_a.cell(row=3, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_teal
        c.alignment = Alignment(horizontal="center" if idx in (1, 6, 8, 9) else "left", vertical="center")
        c.border = hdr_b

    for r_i, row in df.iterrows():
        er = r_i + 4
        row_fill = fill_zebra if r_i % 2 == 1 else fill_white
        vals = [
            row["Candidate ID"], row["Full Name"], row["Contact Number"], row["Email Address"],
            row["City / Location"], row["Exp (Yrs)"], row["Education"], row["Score"],
            row["Status"], row["CV File in ZIP"], row["Screening Notes"]
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_a.cell(row=er, column=c_i, value=v)
            c.font = f_bold if c_i in (1, 2) else f_data
            c.fill = row_fill
            c.border = grid_b
            c.alignment = Alignment(horizontal="center" if c_i in (1, 6, 8, 9) else "left", vertical="center")
            if c_i == 9 and v in badge_fills:
                b_fill, b_font = badge_fills[v]
                c.fill = b_fill
                c.font = b_font

    ws_a.freeze_panes = "A4"
    ws_a.auto_filter.ref = f"A3:K{last_row}"

    ws_c = wb.create_sheet(title="Quick Call Sheet")
    ws_c.merge_cells("A1:G1")
    ws_c["A1"] = f"QUICK CALL SHEET — {profile_title[:75]}"
    ws_c["A1"].font = f_title
    ws_c["A1"].fill = fill_navy
    ws_c["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c_headers = ["Candidate ID", "Full Name", "Contact Number", "Exp (Yrs)", "Score", "Pipeline Status", "Call Remarks"]
    for idx, h in enumerate(c_headers, start=1):
        c = ws_c.cell(row=3, column=idx, value=h)
        c.font = f_hdr
        c.fill = fill_teal
        c.alignment = Alignment(horizontal="center" if idx in (1, 4, 5, 6) else "left", vertical="center")
        c.border = hdr_b

    for r_i in range(len(short_df)):
        er = r_i + 4
        row_fill = fill_zebra if r_i % 2 == 1 else fill_white
        formulas = [
            f"='Shortlisted Candidates'!A{er}",
            f"='Shortlisted Candidates'!B{er}",
            f"='Shortlisted Candidates'!C{er}",
            f"='Shortlisted Candidates'!F{er}",
            f"='Shortlisted Candidates'!H{er}",
            f"='Shortlisted Candidates'!I{er}",
            "",
        ]
        for c_i, f_str in enumerate(formulas, start=1):
            c = ws_c.cell(row=er, column=c_i, value=f_str)
            c.font = f_bold if c_i in (1, 2, 3) else f_data
            c.fill = row_fill
            c.border = grid_b
            c.alignment = Alignment(horizontal="center" if c_i in (1, 4, 5, 6) else "left", vertical="center")

    widths = [15, 26, 18, 28, 18, 11, 22, 9, 18, 38, 44]
    for ws in (ws_s, ws_a):
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
    for i, w in enumerate([15, 26, 20, 12, 10, 20, 45], start=1):
        ws_c.column_dimensions[get_column_letter(i)].width = w

    out_bio = io.BytesIO()
    wb.save(out_bio)
    return out_bio.getvalue()


st.title("💬 Conversational CV & Image/PDF Screener")
st.caption("One-on-one chat screening: filter profiles, refine criteria step by step (top 5, Karachi only, cutoff 80), and ask about individual candidates.")

if "chat_history" not in st.session_state:
    st.session_state.chat_history = [
        {
            "role": "assistant",
            "content": "Assalam-o-Alaikum! Pehle CVs/ZIP upload karein, phir batayein aapko kaisi profile chahiye. Aap baad mein chat mein hi refine bhi kar sakte hain (jaise: *top 5 dikhao*, *cutoff 80 kar do*, *sirf Karachi*, ya *Ali ka experience kya hai?*).",
        }
    ]
if "criteria" not in st.session_state:
    st.session_state.criteria = default_criteria()
if "latest_output" not in st.session_state:
    st.session_state.latest_output = None
if "latest_records" not in st.session_state:
    st.session_state.latest_records = []

c_up1, c_up2, c_opt = st.columns([2, 2, 1])
with c_up1:
    uploaded_zip = st.file_uploader("Upload CV Batch (.zip)", type=["zip"])
with c_up2:
    uploaded_files = st.file_uploader(
        "Or Upload CVs / Images (PDF, DOCX, PNG, JPG, TXT)",
        type=["pdf", "docx", "png", "jpg", "jpeg", "webp", "txt"],
        accept_multiple_files=True,
    )
with c_opt:
    run_ocr = st.checkbox("Run OCR on scanned/images", value=False, help="Turn ON only when you have scanned/image CVs. Turning OFF makes 166 CVs much faster.")

for msg in st.session_state.chat_history:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

user_chat = st.chat_input("Yahan baat karein: requirement likhein, top 5 / cutoff badlein, ya kisi candidate ka poochein...")

raw_items = []
source_label = "Uploaded CVs"
if uploaded_zip is not None:
    source_label = uploaded_zip.name
    with zipfile.ZipFile(io.BytesIO(uploaded_zip.getvalue()), "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            bname = os.path.basename(info.filename)
            if not bname or bname.startswith("._"):
                continue
            if os.path.splitext(bname)[1].lower() in VALID_EXTS:
                raw_items.append((bname, zf.read(info.filename)))
for uf in uploaded_files or []:
    bname = os.path.basename(uf.name)
    if os.path.splitext(bname)[1].lower() in VALID_EXTS:
        raw_items.append((bname, uf.getvalue()))

if user_chat:
    clean_msg = user_chat.strip()
    st.session_state.chat_history.append({"role": "user", "content": clean_msg})
    with st.chat_message("user"):
        st.markdown(clean_msg)

    matched_rec = is_lookup_question(clean_msg, st.session_state.latest_records)
    if matched_rec and not raw_items:
        reply = (
            f"**{matched_rec['name']}** (`{matched_rec['Candidate ID']}`) — "
            f"Score: **{matched_rec['Score']}**, Status: **{matched_rec['Status']}**, "
            f"Exp: **{matched_rec['Exp (Yrs)']} yrs**, City: **{matched_rec['City / Location']}**, "
            f"Phone: `{matched_rec['Contact Number']}`, Email: `{matched_rec['Email Address']}`. "
            f"Notes: {matched_rec['Screening Notes']}"
        )
        st.session_state.chat_history.append({"role": "assistant", "content": reply})
        with st.chat_message("assistant"):
            st.markdown(reply)
    else:
        updated_crit, mode = update_criteria_from_chat(st.session_state.criteria, clean_msg)
        st.session_state.criteria = updated_crit
        if not raw_items:
            active_desc = updated_crit.get("raw_prompt") or "Custom filter"
            reply = f"Requirement ({mode}) note kar li hai: *{active_desc}*. Ab `.zip` ya CV files upload karein taake main screening shuru karoon."
            st.session_state.chat_history.append({"role": "assistant", "content": reply})
            with st.chat_message("assistant"):
                st.markdown(reply)
        else:
            criteria = st.session_state.criteria
            cutoff = criteria["cutoff"]
            backup_cut = max(35, cutoff - 12)
            top_n = criteria.get("top_n")

            progress_bar = st.progress(0, text="Extracting & scoring CVs...")
            total_items = len(raw_items)
            rows = []

            for idx, (bname, data) in enumerate(raw_items, start=1):
                parsed = parse_single_cv_cached(bname, data, run_ocr)
                if parsed["is_image_only"]:
                    rows.append({
                        "orig_name": bname,
                        "raw_bytes": data,
                        "Full Name": parsed["name"],
                        "Contact Number": "Manual Check (Image/Scanned PDF)",
                        "Email Address": "Manual Check",
                        "City / Location": "Check File",
                        "Exp (Yrs)": 0,
                        "Education": "Image / Scanned PDF",
                        "Score": 0,
                        "Status": "Needs OCR / Manual Review",
                        "Screening Notes": "Scanned/image file with little or no text; enable OCR or inspect manually.",
                    })
                else:
                    sc, notes = score_against_chat(parsed["text"], parsed["exp"], parsed["city"], criteria)
                    if parsed["used_ocr"]:
                        notes = "[OCR] " + notes
                    if sc >= cutoff:
                        st_label = "Shortlisted"
                    elif sc >= backup_cut:
                        st_label = "Backup / Pool"
                    else:
                        st_label = "Not Shortlisted"
                    rows.append({
                        "orig_name": bname,
                        "raw_bytes": data,
                        "Full Name": parsed["name"],
                        "Contact Number": parsed["phone"],
                        "Email Address": parsed["email"],
                        "City / Location": parsed["city"],
                        "Exp (Yrs)": parsed["exp"],
                        "Education": parsed["edu"],
                        "Score": sc,
                        "Status": st_label,
                        "Screening Notes": notes,
                    })
                if idx % 10 == 0 or idx == total_items:
                    progress_bar.progress(idx / total_items, text=f"Processed {idx}/{total_items} CVs...")

            progress_bar.empty()

            df = pd.DataFrame(rows)
            rank_map = {"Shortlisted": 1, "Backup / Pool": 2, "Needs OCR / Manual Review": 3, "Not Shortlisted": 4}
            df["_r"] = df["Status"].map(rank_map)
            df = df.sort_values(by=["_r", "Score", "Exp (Yrs)", "Full Name"], ascending=[True, False, False, True]).reset_index(drop=True)

            if top_n is not None and len(df) > top_n:
                keep_idx = list(range(top_n))
                for i in range(len(df)):
                    if i not in keep_idx and df.loc[i, "Status"] == "Shortlisted":
                        df.loc[i, "Status"] = "Backup / Pool"

            date_slug = date.today().strftime("%Y-%m-%d")
            slug = criteria["label"]
            xlsx_filename = f"Screened_{slug}_{date_slug}.xlsx"
            zip_filename = f"Shortlisted_CVs_{slug}_{date_slug}.zip"

            zip_buf = io.BytesIO()
            cand_ids = []
            zip_entries = []
            s_counter = 1
            p_counter = 1
            m_counter = 1
            n_counter = 1

            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as out_zf:
                for _, r in df.iterrows():
                    ext = os.path.splitext(r["orig_name"])[1].lower()
                    safe_n = re.sub(r"[^A-Za-z0-9]+", "_", r["Full Name"]).strip("_") or "Candidate"
                    if r["Status"] == "Shortlisted":
                        cid = f"CV-{s_counter:03d}"
                        z_entry = f"{s_counter:02d}_{safe_n}_{slug}{ext}"
                        out_zf.writestr(z_entry, r["raw_bytes"])
                        s_counter += 1
                    elif r["Status"] == "Backup / Pool":
                        cid = f"CV-P{p_counter:03d}"
                        z_entry = "Not in Shortlist ZIP (" + r["orig_name"] + ")"
                        p_counter += 1
                    elif r["Status"] == "Needs OCR / Manual Review":
                        cid = f"CV-M{m_counter:03d}"
                        z_entry = "Manual Review (" + r["orig_name"] + ")"
                        m_counter += 1
                    else:
                        cid = f"CV-R{n_counter:03d}"
                        z_entry = "Not Shortlisted (" + r["orig_name"] + ")"
                        n_counter += 1
                    cand_ids.append(cid)
                    zip_entries.append(z_entry)

            df["Candidate ID"] = cand_ids
            df["CV File in ZIP"] = zip_entries

            xlsx_bytes = build_fast_excel_bytes(
                df=df,
                profile_title=criteria["raw_prompt"] or "Custom Profile",
                source_name=source_label,
                zip_name=zip_filename,
                run_date_str=date.today().strftime("%d %b %Y"),
            )

            n_short = int((df["Status"] == "Shortlisted").sum())
            n_back = int((df["Status"] == "Backup / Pool").sum())
            n_ocr = int((df["Status"] == "Needs OCR / Manual Review").sum())

            top_preview = df[df["Status"] == "Shortlisted"].head(5)
            if len(top_preview) == 0:
                top_preview = df.head(3)
            preview_lines = [
                f"- **{r['Full Name']}** (Score: {r['Score']}, Exp: {r['Exp (Yrs)']}y, City: {r['City / Location']})"
                for _, r in top_preview.iterrows()
            ]
            top_limit_note = f" | Top limit: {top_n}" if top_n else ""
            reply = (
                f"Batch update ({mode}) complete — **{len(df)} CVs** screen hue: "
                f"**Shortlisted: {n_short}**, **Backup: {n_back}**, **Manual/OCR: {n_ocr}** (Cutoff: {cutoff}{top_limit_note}).\n\n"
                + ("\n".join(preview_lines) if preview_lines else "")
            )
            st.session_state.chat_history.append({"role": "assistant", "content": reply})
            with st.chat_message("assistant"):
                st.markdown(reply)

            recs = []
            for _, r in df.iterrows():
                d_rec = r.to_dict()
                d_rec["name"] = r["Full Name"]
                recs.append(d_rec)
            st.session_state.latest_records = recs
            st.session_state.latest_output = {
                "df": df,
                "xlsx_filename": xlsx_filename,
                "xlsx_bytes": xlsx_bytes,
                "zip_filename": zip_filename,
                "zip_bytes": zip_buf.getvalue(),
            }

if st.session_state.latest_output is not None:
    out = st.session_state.latest_output
    d_col1, d_col2 = st.columns(2)
    with d_col1:
        st.download_button(
            label=f"⬇️ Download {out['xlsx_filename']}",
            data=out["xlsx_bytes"],
            file_name=out["xlsx_filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with d_col2:
        st.download_button(
            label=f"⬇️ Download {out['zip_filename']}",
            data=out["zip_bytes"],
            file_name=out["zip_filename"],
            mime="application/zip",
        )
    display_cols = [
        "Candidate ID", "Full Name", "Contact Number", "Email Address",
        "City / Location", "Exp (Yrs)", "Education", "Score",
        "Status", "CV File in ZIP", "Screening Notes"
    ]
    st.dataframe(out["df"][display_cols], use_container_width=True, hide_index=True)
