import io
import re
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle

st.set_page_config(page_title="HPV Vaccination Report", page_icon="📊", layout="centered")

ALIASES = {"ahmednagar": "ahilyanagar", "ahilyanagar": "ahilyanagar"}

def district_key(value):
    name = re.sub(r"\\s+", " ", str(value or "").strip()).lower()
    return ALIASES.get(name, name)

def district_label(value):
    value = re.sub(r"\\s+", " ", str(value or "").strip())
    return "Ahilyanagar" if district_key(value) == "ahilyanagar" else value

def read_excel(upload):
    upload.seek(0)
    if upload.name.lower().endswith(".xlsx"):
        return pd.read_excel(upload, sheet_name=0, header=0, dtype=object, engine="openpyxl")
    return pd.read_excel(upload, sheet_name=0, header=0, dtype=object, engine="xlrd")

def number(value, context):
    if pd.isna(value) or str(value).strip() == "":
        return 0.0
    try:
        n = float(str(value).replace(",", "").strip())
    except Exception:
        raise ValueError(f"Invalid number in {context}: {value}")
    if not pd.notna(n):
        raise ValueError(f"Invalid number in {context}: {value}")
    return n

def parse_source(upload, label):
    df = read_excel(upload)
    headers = [str(c).strip().lower() for c in df.columns]
    di = next((i for i, h in enumerate(headers) if h in ("district", "districts")), None)
    vi = next((i for i, h in enumerate(headers)
               if "number of adolescents" in h and "vaccinated with hpv vaccine" in h), None)
    if di is None:
        raise ValueError(f"{label}: District/Districts column not found in the first row.")
    if vi is None:
        raise ValueError(f"{label}: HPV vaccinated column not found. Its header must contain 'Number of adolescents' and 'vaccinated with HPV vaccine'.")
    result = {}
    for _, row in df.iterrows():
        raw = row.iloc[di]
        if pd.isna(raw) or str(raw).strip().lower() in ("", "total"):
            continue
        key = district_key(raw)
        if key in result:
            raise ValueError(f"{label}: Duplicate district after alias matching: {district_label(raw)}.")
        result[key] = number(row.iloc[vi], f"{label}, {district_label(raw)}")
    if not result:
        raise ValueError(f"{label}: No district records found.")
    return result

def parse_master(upload):
    upload.seek(0)
    engine = "openpyxl" if upload.name.lower().endswith(".xlsx") else "xlrd"
    df = pd.read_excel(upload, sheet_name=0, header=None, dtype=object, engine=engine)
    if df.shape[1] < 2 or len(df) < 4:
        raise ValueError("Master Template must have district names in column A and targets in column B, starting at row 4.")
    districts, seen = [], set()
    for i in range(3, len(df)):
        raw = df.iat[i, 0]
        if pd.isna(raw) or str(raw).strip().lower() in ("", "total", "state total"):
            continue
        key = district_key(raw)
        if key in seen:
            raise ValueError(f"Master Template has a duplicate district after alias matching: {district_label(raw)}.")
        seen.add(key)
        districts.append({"key": key, "district": district_label(raw),
                          "target": number(df.iat[i, 1], f"Master Template target for {raw}")})
    if not districts:
        raise ValueError("No districts found in Master Template columns A:B from row 4 onward.")
    return districts

def calculate(daily, cumulative, districts):
    missing = [d["district"] for d in districts if d["key"] not in cumulative]
    if missing:
        raise ValueError("Districts missing from Cumulative file: " + ", ".join(missing))
    missing_daily = [d["district"] for d in districts if d["key"] not in daily]
    rows = []
    for d in districts:
        today, cum, target = daily.get(d["key"], 0), cumulative[d["key"]], d["target"]
        rows.append({"District": d["district"], "Target": target,
                     "Vaccinated Today": today, "Cumulative Vaccinated": cum,
                     "Coverage": cum / target if target > 0 else 0})
    rows.sort(key=lambda r: (r["Coverage"], r["District"].lower()))
    total_target = sum(r["Target"] for r in rows)
    total_today = sum(r["Vaccinated Today"] for r in rows)
    total_cum = sum(r["Cumulative Vaccinated"] for r in rows)
    total = {"District": "State Total", "Target": total_target,
             "Vaccinated Today": total_today, "Cumulative Vaccinated": total_cum,
             "Coverage": total_cum / total_target if total_target else 0}
    return total, rows, missing_daily

def make_summary(total, rows, date_text):
    zero_today = [r["District"] for r in rows if r["Vaccinated Today"] == 0]
    zero_text = ", ".join(zero_today) if zero_today else "None"
    return (
        f"HPV Vaccination – District-Wise Coverage Report | {date_text}",
        f"Total Beneficiaries Vaccinated Today: {total['Vaccinated Today']:,.0f}",
        f"The overall state coverage stands at {total['Coverage']:.1%}, with "
        f"{total['Cumulative Vaccinated']:,.0f} girls vaccinated against the estimated "
        f"target of {total['Target']:,.0f}.",
        f"Districts with Zero Beneficiaries Vaccinated Today: {zero_text}",
    )

def make_pdf(total, rows, date_text):
    out = io.BytesIO()
    doc = SimpleDocTemplate(
        out, pagesize=landscape(A4), rightMargin=7*mm, leftMargin=7*mm,
        topMargin=6*mm, bottomMargin=7*mm,
        title=f"HPV Vaccination District-Wise Coverage Report - {date_text}"
    )
    styles = getSampleStyleSheet()
    title = ParagraphStyle(
        "HPVTitle", parent=styles["Title"], alignment=TA_CENTER,
        fontSize=12, leading=14, textColor=colors.HexColor("#163A5F"),
        spaceAfter=2
    )
    sub = ParagraphStyle(
        "HPVSub", parent=styles["Normal"], alignment=TA_CENTER,
        fontSize=7, leading=8, textColor=colors.HexColor("#526477"),
        spaceAfter=4
    )
    summary_style = ParagraphStyle(
        "Summary", parent=styles["Normal"], fontSize=7, leading=8.2,
        textColor=colors.HexColor("#243447")
    )
    summary_title, today_line, coverage_line, zero_line = make_summary(total, rows, date_text)
    story = [Paragraph(summary_title, title)]
    summary_data = [[Paragraph(
        f"<b>{today_line}</b><br/>{coverage_line}<br/><b>{zero_line}</b>",
        summary_style
    )]]
    summary_table = Table(summary_data, colWidths=[landscape(A4)[0] - 14*mm])
    summary_table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#EAF2F8")),
        ("BOX", (0,0), (-1,-1), 0.5, colors.HexColor("#B7C6D5")),
        ("LEFTPADDING", (0,0), (-1,-1), 5),
        ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING", (0,0), (-1,-1), 3),
        ("BOTTOMPADDING", (0,0), (-1,-1), 3),
    ]))
    story.extend([summary_table, Spacer(1, 2*mm)])

    headers = ["District", "Target", "Vaccinated Today", "Cumulative Vaccinated", "Coverage"]
    data = [headers]
    for r in [total] + rows:
        data.append([
            r["District"], f'{r["Target"]:,.0f}',
            f'{r["Vaccinated Today"]:,.0f}',
            f'{r["Cumulative Vaccinated"]:,.0f}',
            f'{r["Coverage"]:.2%}'
        ])

    # Compact row styling keeps all districts and the summary on one A4 landscape page.
    row_font = 6.2 if len(rows) <= 36 else max(4.5, 6.2 - (len(rows)-36)*0.08)
    pad = 2 if len(rows) <= 36 else 1.2
    available_width = landscape(A4)[0] - 14*mm
    col_widths = [available_width*0.27, available_width*0.15,
                  available_width*0.17, available_width*0.25,
                  available_width*0.16]
    table = Table(data, colWidths=col_widths, repeatRows=1, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#163A5F")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("BACKGROUND", (0,1), (-1,1), colors.HexColor("#DCEAF7")),
        ("FONTNAME", (0,1), (-1,1), "Helvetica-Bold"),
        ("ROWBACKGROUNDS", (0,2), (-1,-1), [colors.white, colors.HexColor("#F3F7FB")]),
        ("GRID", (0,0), (-1,-1), 0.25, colors.HexColor("#B7C6D5")),
        ("ALIGN", (1,1), (-1,-1), "RIGHT"),
        ("ALIGN", (0,0), (0,-1), "LEFT"),
        ("FONTSIZE", (0,0), (-1,-1), row_font),
        ("LEADING", (0,0), (-1,-1), row_font + 1),
        ("TOPPADDING", (0,0), (-1,-1), pad),
        ("BOTTOMPADDING", (0,0), (-1,-1), pad),
        ("LEFTPADDING", (0,0), (-1,-1), 4),
        ("RIGHTPADDING", (0,0), (-1,-1), 4),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
    ]))
    story.append(table)

    def footer(canvas, document):
        canvas.saveState()
        canvas.setFont("Helvetica", 6)
        canvas.setFillColor(colors.HexColor("#64748B"))
        canvas.drawRightString(landscape(A4)[0]-7*mm, 3*mm, "HPV Vaccination Report | Maharashtra")
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return out.getvalue()

st.markdown("### MAHARASHTRA • HPV VACCINATION")
st.title("HPV Report Generator")
st.write("Upload three Excel files to generate a district-wise PDF report.")
st.info("Files are processed in memory. This app does not upload them to Google Drive or retain report files.")
c1, c2 = st.columns(2)
with c1:
    daily_file = st.file_uploader("1. Daily HPV report", type=["xlsx", "xls"])
with c2:
    cumulative_file = st.file_uploader("2. Cumulative HPV report", type=["xlsx", "xls"])
master_file = st.file_uploader("3. Master Template Excel", type=["xlsx", "xls"])
st.caption("Master Template format: first worksheet, column A = district, column B = target population, district data starts at Excel row 4.")

if st.button("Generate HPV PDF Report", type="primary", use_container_width=True):
    if not all([daily_file, cumulative_file, master_file]):
        st.error("Please upload all three Excel files.")
    else:
        try:
            with st.spinner("Processing Excel files and creating PDF..."):
                daily = parse_source(daily_file, "Daily file")
                cumulative = parse_source(cumulative_file, "Cumulative file")
                districts = parse_master(master_file)
                total, rows, missing_daily = calculate(daily, cumulative, districts)
                report_date = datetime.now(ZoneInfo("Asia/Kolkata"))
                date_text = report_date.strftime("%d %b %Y")
                summary = make_summary(total, rows, date_text)
                pdf = make_pdf(total, rows, date_text)
            st.success("Report generated successfully.")
            st.subheader(summary[0])
            st.write(summary[1])
            st.write(summary[2])
            st.write(summary[3])
            m1, m2, m3 = st.columns(3)
            m1.metric("Districts", len(rows))
            m2.metric("Vaccinated today", f'{total["Vaccinated Today"]:,.0f}')
            m3.metric("Cumulative coverage", f'{total["Coverage"]:.2%}')
            if missing_daily:
                st.warning("Missing from Daily file; counted as zero: " + ", ".join(missing_daily))
            preview = pd.DataFrame([total] + rows)
            preview["Coverage"] = preview["Coverage"].map(lambda x: f"{x:.2%}")
            for col in ["Target", "Vaccinated Today", "Cumulative Vaccinated"]:
                preview[col] = preview[col].map(lambda x: f"{x:,.0f}")
            st.subheader("Report preview")
            st.dataframe(preview, use_container_width=True, hide_index=True)
            filename = f"District_Wise_HPV_Vaccination_Report_{datetime.now():%d_%b_%Y}.pdf"
            st.download_button("Download HPV Report (PDF)", pdf, filename,
                               mime="application/pdf", type="primary",
                               use_container_width=True)
        except Exception as e:
            st.error(str(e))

st.divider()
st.caption("For confidential programme data, use private, access-controlled hosting. Do not publish sensitive data through a public app link.")
