import io
import json
import logging
import os
import re
import zipfile
from datetime import date

import docx
import openpyxl
from openpyxl.chart import PieChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd
import pypdf
import streamlit as st

logging.getLogger("pypdf").setLevel(logging.ERROR)

st.set_page_config(
    page_title="HR CV Batch Screener",
    page_icon="📄",
    layout="wide",
)

CONFIG_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "roles_config.json")


@st.cache_data
def load_config(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def extract_text_from_bytes(filename: str, data: bytes) -> str:
    ext = os.path.splitext(filename)[1].lower()
    bio = io.BytesIO(data)
    text_parts = []
    try:
        if ext == ".pdf":
            reader = pypdf.PdfReader(bio)
            for page in reader.pages:
                t = page.extract_text()
                if t:
                    text_parts.append(t)
        elif ext == ".docx":
            doc = docx.Document(bio)
            for p in doc.paragraphs:
                if p.text.strip():
                    text_parts.append(p.text)
            for table in doc.tables:
                for row in table.rows:
                    row_txt = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                    if row_txt:
                        text_parts.append(row_txt)
        elif ext == ".txt":
            text_parts.append(data.decode("utf-8", errors="ignore"))
    except Exception:
        return ""
    return "\n".join(text_parts)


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
        r"(\d{1,2})(?:\+)?\s*(?:years?|yrs?)(?:\s+of)?\s+(?:experience|exp|work|sales|marketing|operations|driving|accounting)",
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


def score_resume(text: str, exp: int, city: str, role_rule: dict) -> tuple[int, str]:
    t = text.lower()
    pri_kw = [k.lower() for k in role_rule.get("primary_keywords", [])]
    sec_kw = [k.lower() for k in role_rule.get("secondary_keywords", [])]
    min_exp = int(role_rule.get("min_exp_years", 0))

    pri_hits = [k for k in pri_kw if k in t]
    sec_hits = [k for k in sec_kw if k in t]
    city_match = city.lower() in t if city else False

    score = 48
    score += min(len(pri_hits) * 7, 28)
    score += min(len(sec_hits) * 3, 12)
    if exp >= min_exp and exp > 0:
        score += min(exp * 2, 10)
    elif min_exp > 0 and exp < min_exp:
        score -= 8
    if city_match:
        score += 4
    if not pri_hits and not sec_hits:
        score -= 18

    score = max(30, min(98, score))
    note_bits = []
    if pri_hits:
        note_bits.append("Role match: " + ", ".join(pri_hits[:3]))
    elif sec_hits:
        note_bits.append("Related skills: " + ", ".join(sec_hits[:3]))
    note_bits.append(f"~{exp} yrs exp")
    if city_match:
        note_bits.append(f"{city} mentioned")
    return score, "; ".join(note_bits).capitalize() + "."


def build_excel_bytes(
    df: pd.DataFrame,
    role_name: str,
    city_name: str,
    batch_date_str: str,
    source_name: str,
    zip_name: str,
) -> bytes:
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

    f_title = Font(name="Calibri", size=14, bold=True, color=white)
    f_sub = Font(name="Calibri", size=10, italic=True, color="334155")
    f_hdr = Font(name="Calibri", size=11, bold=True, color=white)
    f_data = Font(name="Calibri", size=10, color="1E293B")
    f_bold = Font(name="Calibri", size=10, bold=True, color="1E293B")
    f_kpi_lbl = Font(name="Calibri", size=9, bold=True, color="475569")
    f_kpi_val = Font(name="Calibri", size=18, bold=True, color=navy)

    last_row = len(df) + 3
    short_df = df[df["Status"] == "Shortlisted"].reset_index(drop=True)
    short_last = len(short_df) + 3

    ws_d = wb.active
    ws_d.title = "Dashboard"
    ws_d.merge_cells("A1:H1")
    ws_d["A1"] = f"{role_name.upper()} SCREENING — {city_name.upper()} ({batch_date_str})"
    ws_d["A1"].font = f_title
    ws_d["A1"].fill = PatternFill("solid", fgColor=navy)
    ws_d["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_d.row_dimensions[1].height = 32

    ws_d.merge_cells("A2:H2")
    ws_d["A2"] = f"Source: {source_name} ({len(df)} CVs) | Paired Shortlist ZIP: {zip_name}"
    ws_d["A2"].font = f_sub
    ws_d["A2"].fill = PatternFill("solid", fgColor=sub_bg)
    ws_d["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_d.row_dimensions[2].height = 20

    q = chr(34)
    f_total = "=COUNTA('Full Screening Log'!A4:A" + str(last_row) + ")"
    f_short = "=COUNTIF('Full Screening Log'!I4:I" + str(last_row) + "," + q + "Shortlisted" + q + ")"
    f_avg = "=IFERROR(AVERAGEIF('Full Screening Log'!I4:I" + str(last_row) + "," + q + "Shortlisted" + q + ",'Full Screening Log'!H4:H" + str(last_row) + "),0)"
    f_ocr = "=COUNTIF('Full Screening Log'!I4:I" + str(last_row) + "," + q + "Needs OCR / Manual Review" + q + ")"

    kpis = [
        ("A", "B", "TOTAL CVS SCREENED", f_total),
        ("C", "D", "SHORTLISTED (IN ZIP)", f_short),
        ("E", "F", "AVG SHORTLIST SCORE", f_avg),
        ("G", "H", "MANUAL OCR REVIEW", f_ocr),
    ]
    ws_d.row_dimensions[4].height = 20
    ws_d.row_dimensions[5].height = 30
    for c1, c2, lbl, formula in kpis:
        ws_d.merge_cells(f"{c1}4:{c2}4")
        ws_d.merge_cells(f"{c1}5:{c2}5")
        ws_d[f"{c1}4"] = lbl
        ws_d[f"{c1}4"].font = f_kpi_lbl
        ws_d[f"{c1}4"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"{c1}4"].fill = PatternFill("solid", fgColor=zebra)

        ws_d[f"{c1}5"] = formula
        ws_d[f"{c1}5"].font = f_kpi_val
        ws_d[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws_d[f"{c1}5"].fill = PatternFill("solid", fgColor=white)
        ws_d[f"{c1}5"].number_format = "0.0" if "AVERAGEIF" in formula else "#,##0"
        for r in (4, 5):
            for col_let in (c1, c2):
                ws_d[f"{col_let}{r}"].border = grid_b

    ws_d["A7"] = "Screening Status"
    ws_d["B7"] = "Count"
    ws_d["C7"] = "Share"
    ws_d.row_dimensions[7].height = 24
    for col_let in ("A", "B", "C"):
        cell = ws_d[f"{col_let}7"]
        cell.font = f_hdr
        cell.fill = PatternFill("solid", fgColor=teal)
        cell.alignment = Alignment(horizontal="center" if col_let != "A" else "left", vertical="center", indent=1 if col_let == "A" else 0)
        cell.border = hdr_b

    status_list = ["Shortlisted", "Backup / Pool", "Needs OCR / Manual Review", "Not Shortlisted"]
    for idx, st_label in enumerate(status_list, start=8):
        ws_d.row_dimensions[idx].height = 21
        ws_d[f"A{idx}"] = st_label
        ws_d[f"A{idx}"].font = f_bold
        ws_d[f"A{idx}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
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

    ws_d.row_dimensions[12].height = 22
    ws_d["A12"] = "Total"
    ws_d["A12"].font = f_bold
    ws_d["A12"].fill = PatternFill("solid", fgColor=sub_bg)
    ws_d["B12"] = "=SUM(B8:B11)"
    ws_d["B12"].font = f_bold
    ws_d["B12"].alignment = Alignment(horizontal="center", vertical="center")
    ws_d["B12"].fill = PatternFill("solid", fgColor=sub_bg)
    ws_d["B12"].number_format = "#,##0"
    ws_d["C12"] = "=SUM(C8:C11)"
    ws_d["C12"].font = f_bold
    ws_d["C12"].alignment = Alignment(horizontal="center", vertical="center")
    ws_d["C12"].fill = PatternFill("solid", fgColor=sub_bg)
    ws_d["C12"].number_format = "0.0%"
    for col_let in ("A", "B", "C"):
        ws_d[f"{col_let}12"].border = hdr_b

    pie = PieChart()
    pie.title = "Screening Breakdown"
    pie.add_data(Reference(ws_d, min_col=2, min_row=7, max_row=11), titles_from_data=True)
    pie.set_categories(Reference(ws_d, min_col=1, min_row=8, max_row=11))
    pie.width = 14
    pie.height = 8
    ws_d.add_chart(pie, "E7")

    for col_let, w in {"A": 28, "B": 16, "C": 14, "D": 4, "E": 16, "F": 16, "G": 16, "H": 16}.items():
        ws_d.column_dimensions[col_let].width = w

    ws_s = wb.create_sheet(title="Shortlisted Candidates")
    ws_s.merge_cells("A1:K1")
    ws_s["A1"] = f"SHORTLISTED CANDIDATES — {role_name.upper()} ({city_name.upper()})"
    ws_s["A1"].font = f_title
    ws_s["A1"].fill = PatternFill("solid", fgColor=navy)
    ws_s["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_s.row_dimensions[1].height = 30

    s_headers = ["Candidate ID", "Full Name", "Contact Number", "Email Address", "City", "Exp (Yrs)", "Education", "Score", "Pipeline Status", "CV File in ZIP", "Screening Notes"]
    ws_s.row_dimensions[3].height = 25
    for idx, h in enumerate(s_headers, start=1):
        c = ws_s.cell(row=3, column=idx, value=h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor=teal)
        c.alignment = Alignment(horizontal="center" if idx in (1, 6, 8, 9) else "left", vertical="center")
        c.border = hdr_b

    for r_i, row in short_df.iterrows():
        er = r_i + 4
        ws_s.row_dimensions[er].height = 21
        bg = zebra if r_i % 2 == 1 else white
        vals = [
            row["Candidate ID"], row["Full Name"], row["Contact Number"], row["Email Address"],
            row["City"], row["Exp (Yrs)"], row["Education"], row["Score"],
            "Shortlisted", row["CV File in ZIP"], row["Screening Notes"]
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_s.cell(row=er, column=c_i, value=v)
            c.font = f_bold if c_i in (1, 2, 8) else f_data
            c.fill = PatternFill("solid", fgColor=bg)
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
    ws_a["A1"] = f"FULL SCREENING LOG ({len(df)} CVS) — {role_name.upper()} ({city_name.upper()})"
    ws_a["A1"].font = f_title
    ws_a["A1"].fill = PatternFill("solid", fgColor=navy)
    ws_a["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_a.row_dimensions[1].height = 30

    ws_a.row_dimensions[3].height = 25
    for idx, h in enumerate(s_headers, start=1):
        c = ws_a.cell(row=3, column=idx, value=h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor=teal)
        c.alignment = Alignment(horizontal="center" if idx in (1, 6, 8, 9) else "left", vertical="center")
        c.border = hdr_b

    badge_colors = {
        "Shortlisted": ("DCFCE7", "166534"),
        "Backup / Pool": ("E0F2FE", "075985"),
        "Needs OCR / Manual Review": ("FEF3C7", "92400E"),
        "Not Shortlisted": ("FEE2E2", "991B1B"),
    }

    for r_i, row in df.iterrows():
        er = r_i + 4
        ws_a.row_dimensions[er].height = 21
        bg = zebra if r_i % 2 == 1 else white
        vals = [
            row["Candidate ID"], row["Full Name"], row["Contact Number"], row["Email Address"],
            row["City"], row["Exp (Yrs)"], row["Education"], row["Score"],
            row["Status"], row["CV File in ZIP"], row["Screening Notes"]
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_a.cell(row=er, column=c_i, value=v)
            c.font = f_bold if c_i in (1, 2) else f_data
            c.fill = PatternFill("solid", fgColor=bg)
            c.border = grid_b
            c.alignment = Alignment(horizontal="center" if c_i in (1, 6, 8, 9) else "left", vertical="center")
            if c_i == 9 and v in badge_colors:
                f_bg, t_clr = badge_colors[v]
                c.fill = PatternFill("solid", fgColor=f_bg)
                c.font = Font(name="Calibri", size=10, bold=True, color=t_clr)

    ws_a.freeze_panes = "A4"
    ws_a.auto_filter.ref = f"A3:K{last_row}"

    ws_c = wb.create_sheet(title="Quick Call Sheet")
    ws_c.merge_cells("A1:G1")
    ws_c["A1"] = f"QUICK CALL SHEET — {role_name.upper()} ({city_name.upper()})"
    ws_c["A1"].font = f_title
    ws_c["A1"].fill = PatternFill("solid", fgColor=navy)
    ws_c["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_c.row_dimensions[1].height = 30

    c_headers = ["Candidate ID", "Full Name", "Contact Number", "Exp (Yrs)", "Score", "Pipeline Status", "Call Remarks"]
    ws_c.row_dimensions[3].height = 25
    for idx, h in enumerate(c_headers, start=1):
        c = ws_c.cell(row=3, column=idx, value=h)
        c.font = f_hdr
        c.fill = PatternFill("solid", fgColor=teal)
        c.alignment = Alignment(horizontal="center" if idx in (1, 4, 5, 6) else "left", vertical="center")
        c.border = hdr_b

    for r_i in range(len(short_df)):
        er = r_i + 4
        ws_c.row_dimensions[er].height = 21
        bg = zebra if r_i % 2 == 1 else white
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
            c.fill = PatternFill("solid", fgColor=bg)
            c.border = grid_b
            c.alignment = Alignment(horizontal="center" if c_i in (1, 4, 5, 6) else "left", vertical="center")

    widths = [15, 26, 18, 28, 16, 11, 22, 9, 18, 38, 42]
    for ws in (ws_s, ws_a):
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
    for i, w in enumerate([15, 26, 20, 12, 10, 20, 45], start=1):
        ws_c.column_dimensions[get_column_letter(i)].width = w

    out_bio = io.BytesIO()
    wb.save(out_bio)
    return out_bio.getvalue()


config = load_config(CONFIG_PATH)
st.title("📄 Role-Wise HR CV Batch Screener")
st.caption("Upload a role-wise CV `.zip` archive or select multiple resume files to generate a styled `.xlsx` workbook and a renamed shortlisted `.zip` archive.")

col1, col2, col3, col4 = st.columns(4)
with col1:
    role_name = st.selectbox("Target Role", list(config["roles"].keys()))
with col2:
    city_name = st.selectbox("Target City", config["cities"])
with col3:
    batch_date = st.date_input("Batch Date", value=date(2026, 12, 3))
with col4:
    role_rule = config["roles"][role_name]
    shortlist_cut = st.slider("Shortlist Score Cut-off", min_value=50, max_value=90, value=int(role_rule.get("shortlist_score", 75)))

uploaded_zip = st.file_uploader("Upload CV Batch (.zip)", type=["zip"])
uploaded_files = st.file_uploader("Or Upload Individual CVs (PDF / DOCX)", type=["pdf", "docx", "txt"], accept_multiple_files=True)

if st.button("Run Screening & Generate Files", type="primary"):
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
                if os.path.splitext(bname)[1].lower() in (".pdf", ".docx", ".txt"):
                    raw_items.append((bname, zf.read(info.filename)))

    for uf in uploaded_files or []:
        bname = os.path.basename(uf.name)
        if os.path.splitext(bname)[1].lower() in (".pdf", ".docx", ".txt"):
            raw_items.append((bname, uf.getvalue()))

    if not raw_items:
        st.warning("Please upload a `.zip` file or individual CV files first.")
    else:
        backup_cut = int(role_rule.get("backup_score", max(50, shortlist_cut - 13)))
        rows = []
        for bname, data in raw_items:
            cand_name = clean_candidate_name(bname)
            txt = extract_text_from_bytes(bname, data)
            if len(txt.strip()) < 50:
                rows.append({
                    "orig_name": bname,
                    "raw_bytes": data,
                    "Full Name": cand_name,
                    "Contact Number": "Manual Check (Scanned PDF)",
                    "Email Address": "Manual Check",
                    "City": city_name,
                    "Exp (Yrs)": 0,
                    "Education": "Unreadable / Image PDF",
                    "Score": 0,
                    "Status": "Needs OCR / Manual Review",
                    "Screening Notes": "Image-only or scanned file (<50 text chars); inspect manually.",
                })
            else:
                phone = extract_phone(txt)
                email = extract_email(txt)
                exp = extract_experience(txt)
                edu = extract_education(txt)
                sc, notes = score_resume(txt, exp, city_name, role_rule)
                if sc >= shortlist_cut:
                    st_label = "Shortlisted"
                elif sc >= backup_cut:
                    st_label = "Backup / Pool"
                else:
                    st_label = "Not Shortlisted"
                rows.append({
                    "orig_name": bname,
                    "raw_bytes": data,
                    "Full Name": cand_name,
                    "Contact Number": phone,
                    "Email Address": email,
                    "City": city_name,
                    "Exp (Yrs)": exp,
                    "Education": edu,
                    "Score": sc,
                    "Status": st_label,
                    "Screening Notes": notes,
                })

        df = pd.DataFrame(rows)
        rank_map = {"Shortlisted": 1, "Backup / Pool": 2, "Needs OCR / Manual Review": 3, "Not Shortlisted": 4}
        df["_r"] = df["Status"].map(rank_map)
        df = df.sort_values(by=["_r", "Score", "Exp (Yrs)", "Full Name"], ascending=[True, False, False, True]).reset_index(drop=True)

        role_slug = re.sub(r"[^A-Za-z0-9]+", "_", role_name).strip("_")
        city_slug = re.sub(r"[^A-Za-z0-9]+", "_", city_name).strip("_")
        date_slug = batch_date.strftime("%Y-%m-%d")

        xlsx_filename = f"Shortlisted_{role_slug}_{city_slug}_{date_slug}.xlsx"
        zip_filename = f"Shortlisted_CVs_{role_slug}_{city_slug}_{date_slug}.zip"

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
                    cid = f"{city_slug[:3].upper()}-{role_slug[:3].upper()}-{s_counter:03d}"
                    z_entry = f"{s_counter:02d}_{safe_n}_{role_slug}_{city_slug}{ext}"
                    out_zf.writestr(z_entry, r["raw_bytes"])
                    s_counter += 1
                elif r["Status"] == "Backup / Pool":
                    cid = f"{city_slug[:3].upper()}-{role_slug[:3].upper()}-P{p_counter:03d}"
                    z_entry = "Not in Shortlist ZIP (" + r["orig_name"] + ")"
                    p_counter += 1
                elif r["Status"] == "Needs OCR / Manual Review":
                    cid = f"{city_slug[:3].upper()}-{role_slug[:3].upper()}-M{m_counter:03d}"
                    z_entry = "Manual Review (" + r["orig_name"] + ")"
                    m_counter += 1
                else:
                    cid = f"{city_slug[:3].upper()}-{role_slug[:3].upper()}-R{n_counter:03d}"
                    z_entry = "Not Shortlisted (" + r["orig_name"] + ")"
                    n_counter += 1
                cand_ids.append(cid)
                zip_entries.append(z_entry)

        df["Candidate ID"] = cand_ids
        df["CV File in ZIP"] = zip_entries

        xlsx_bytes = build_excel_bytes(
            df=df,
            role_name=role_name,
            city_name=city_name,
            batch_date_str=batch_date.strftime("%d %b %Y"),
            source_name=source_label,
            zip_name=zip_filename,
        )

        n_short = int((df["Status"] == "Shortlisted").sum())
        n_back = int((df["Status"] == "Backup / Pool").sum())
        n_ocr = int((df["Status"] == "Needs OCR / Manual Review").sum())
        st.success(f"Screened {len(df)} CVs — Shortlisted: {n_short} | Backup: {n_back} | Needs OCR: {n_ocr}")

        d_col1, d_col2 = st.columns(2)
        with d_col1:
            st.download_button(
                label=f"⬇️ Download {xlsx_filename}",
                data=xlsx_bytes,
                file_name=xlsx_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        with d_col2:
            st.download_button(
                label=f"⬇️ Download {zip_filename}",
                data=zip_buf.getvalue(),
                file_name=zip_filename,
                mime="application/zip",
            )

        display_cols = ["Candidate ID", "Full Name", "Contact Number", "Email Address", "Exp (Yrs)", "Education", "Score", "Status", "CV File in ZIP", "Screening Notes"]
        st.dataframe(df[display_cols], use_container_width=True, hide_index=True)
