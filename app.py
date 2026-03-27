import streamlit as st
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import anthropic
import io
import os
import re
from datetime import datetime
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable

# ─── PAGE CONFIG ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Smart Meter Analyser",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─── STYLES ───────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Mono:wght@300;400;500&family=Syne:wght@400;600;700;800&display=swap');

:root {
    --navy:#0f1b2d; --ink:#1a2e46; --steel:#2c4a6e; --electric:#00d4ff;
    --amber:#ff8c00; --red:#e63946; --green:#2dc653; --muted:#8fa3bc;
    --surface:#162336; --card:#1e3352; --border:#2c4a6e; --text:#e8f0f9;
}
html,body,[class*="css"]{font-family:'Syne',sans-serif;background-color:var(--navy)!important;color:var(--text)!important;}
.stApp{background-color:var(--navy)!important;}
section[data-testid="stSidebar"]{background-color:var(--surface)!important;border-right:1px solid var(--border);}
.block-container{padding:1.5rem 2rem!important;}

.app-header{background:linear-gradient(135deg,var(--ink) 0%,var(--steel) 100%);border:1px solid var(--electric);border-radius:12px;padding:1.5rem 2rem;margin-bottom:1.5rem;position:relative;overflow:hidden;}
.app-header::before{content:'';position:absolute;top:0;left:0;right:0;height:3px;background:linear-gradient(90deg,var(--electric),var(--amber),var(--electric));animation:shimmer 3s ease-in-out infinite;}
@keyframes shimmer{0%,100%{opacity:1}50%{opacity:0.5}}
.app-header h1{font-family:'Syne',sans-serif;font-size:1.8rem;font-weight:800;color:#fff;margin:0;letter-spacing:-0.02em;}
.app-header p{color:var(--muted);margin:0.3rem 0 0;font-size:0.85rem;font-family:'DM Mono',monospace;}

.verdict-box{border-radius:12px;padding:1.4rem 1.8rem;margin:1rem 0 1.5rem;text-align:center;}
.verdict-investigate{background:rgba(230,57,70,0.15);border:2px solid var(--red);}
.verdict-monitor{background:rgba(255,140,0,0.15);border:2px solid var(--amber);}
.verdict-ok{background:rgba(45,198,83,0.15);border:2px solid var(--green);}
.verdict-title{font-family:'Syne',sans-serif;font-size:1.4rem;font-weight:800;margin-bottom:0.3rem;}
.verdict-sub{font-family:'DM Mono',monospace;font-size:0.82rem;color:var(--muted);}

.metric-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:1rem;margin-bottom:1.5rem;}
.metric-card{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:1.1rem 1.2rem;transition:border-color 0.2s;}
.metric-card:hover{border-color:var(--electric);}
.metric-card.danger{border-left:3px solid var(--red);}
.metric-card.warn{border-left:3px solid var(--amber);}
.metric-card.ok{border-left:3px solid var(--green);}
.metric-card.info{border-left:3px solid var(--electric);}
.metric-card .label{font-family:'DM Mono',monospace;font-size:0.7rem;color:var(--muted);text-transform:uppercase;letter-spacing:0.08em;margin-bottom:0.4rem;}
.metric-card .value{font-family:'Syne',sans-serif;font-size:1.5rem;font-weight:700;color:#fff;}
.metric-card .sub{font-family:'DM Mono',monospace;font-size:0.72rem;color:var(--muted);margin-top:0.2rem;}

.flag{border-radius:8px;padding:0.9rem 1.1rem;margin-bottom:0.7rem;border-left:4px solid;font-size:0.88rem;}
.flag.red{background:rgba(230,57,70,0.12);border-color:var(--red);color:#ffd0d3;}
.flag.amber{background:rgba(255,140,0,0.12);border-color:var(--amber);color:#ffe0b2;}
.flag.green{background:rgba(45,198,83,0.12);border-color:var(--green);color:#b7f5c8;}
.flag.blue{background:rgba(0,212,255,0.12);border-color:var(--electric);color:#c0f0ff;}
.flag-title{font-weight:700;font-size:0.82rem;letter-spacing:0.04em;margin-bottom:0.3rem;}

.chat-container{background:var(--surface);border:1px solid var(--border);border-radius:12px;padding:1.2rem;max-height:400px;overflow-y:auto;margin-bottom:1rem;}
.msg-user{background:var(--steel);border-radius:10px 10px 2px 10px;padding:0.7rem 1rem;margin:0.5rem 0 0.5rem 3rem;font-size:0.88rem;color:#fff;}
.msg-assistant{background:var(--card);border:1px solid var(--border);border-radius:10px 10px 10px 2px;padding:0.8rem 1rem;margin:0.5rem 3rem 0.5rem 0;font-size:0.88rem;color:var(--text);line-height:1.55;}
.msg-label{font-family:'DM Mono',monospace;font-size:0.68rem;color:var(--muted);text-transform:uppercase;letter-spacing:0.06em;margin-bottom:0.25rem;}

.section-head{font-family:'Syne',sans-serif;font-size:1rem;font-weight:700;color:var(--electric);text-transform:uppercase;letter-spacing:0.1em;border-bottom:1px solid var(--border);padding-bottom:0.5rem;margin:1.5rem 0 1rem;}

.stTextInput input,.stTextArea textarea{background:var(--card)!important;border:1px solid var(--border)!important;color:var(--text)!important;border-radius:8px!important;font-family:'DM Mono',monospace!important;}
.stTextInput input:focus,.stTextArea textarea:focus{border-color:var(--electric)!important;box-shadow:0 0 0 2px rgba(0,212,255,0.15)!important;}
.stButton>button{background:linear-gradient(135deg,var(--steel),var(--ink))!important;border:1px solid var(--electric)!important;color:var(--electric)!important;font-family:'Syne',sans-serif!important;font-weight:600!important;border-radius:8px!important;transition:all 0.2s!important;}
.stButton>button:hover{background:var(--electric)!important;color:var(--navy)!important;box-shadow:0 0 18px rgba(0,212,255,0.35)!important;}
hr{border:none;border-top:1px solid var(--border);margin:1rem 0;}
</style>
""", unsafe_allow_html=True)

# ─── CONSTANTS ────────────────────────────────────────────────────────────────
UK_AVG_DAILY      = 10.0   # kWh/day
HIGH_MULTIPLE     = 3.0    # flag if > 3x UK average
SPIKE_THRESHOLD   = 0.5    # flag if daily rate jumps/drops by 50%
NIGHT_PCT_NORMAL  = 32.0   # flag if night > 32% of day
RISING_MONTHS     = 3      # flag if rising for 3+ consecutive periods

# ─── SMART FILE PARSER ────────────────────────────────────────────────────────
def smart_parse(file, filename):
    """
    Intelligently parse any Excel or CSV file regardless of format.
    Detects R01 only vs R01+R02, finds columns by keyword matching.
    Returns structured dict with customer info and meter reads.
    """
    # Load file
    if filename.endswith(".csv"):
        raw = pd.read_csv(file, header=None)
    else:
        xl  = pd.read_excel(file, sheet_name=None, header=None)
        raw = list(xl.values())[0]

    result = {
        "customer_name": None,
        "meter_number":  None,
        "has_r02":       False,
        "day":           None,
        "night":         None,
        "raw":           raw,
    }

    # ── Extract customer name & meter number from anywhere in file ──
    flat_text = " ".join(str(v) for v in raw.values.flatten() if pd.notna(v))
    
    # Look for meter serial patterns (alphanumeric 8-12 chars)
    meter_match = re.findall(r'\b([A-Z0-9]{8,12})\b', flat_text)
    if meter_match:
        result["meter_number"] = meter_match[0]

    # ── Find the header row ──
    header_row = None
    for i, row in raw.iterrows():
        row_str = " ".join(str(v).lower() for v in row if pd.notna(v))
        if "reading" in row_str or "consumption" in row_str or "date" in row_str:
            header_row = i
            break

    if header_row is None:
        raise ValueError("Could not find header row. Make sure the file has column headers with Date, Reading and Consumption.")

    # Set header and data
    df         = raw.iloc[header_row:].copy()
    df.columns = [str(v).strip().lower() for v in df.iloc[0]]
    df         = df.iloc[1:].reset_index(drop=True)

    # ── Map columns by keyword ──
    def find_col(keywords, df_cols):
        for kw in keywords:
            for col in df_cols:
                if kw in str(col).lower():
                    return col
        return None

    cols = df.columns.tolist()

    # Detect if R01/R02 structure (side-by-side sections)
    # Count how many times "consumption" or "reading" appears in headers
    cons_count = sum(1 for c in cols if "consumption" in str(c).lower())
    result["has_r02"] = cons_count >= 2

    if result["has_r02"]:
        # Side-by-side format: find first and second date/reading/consumption groups
        date_cols = [c for c in cols if "date" in str(c).lower()]
        read_cols = [c for c in cols if "reading" in str(c).lower() or "meter reading" in str(c).lower()]
        cons_cols = [c for c in cols if "consumption" in str(c).lower()]

        def build_section(date_col, cons_col):
            if date_col and cons_col:
                sub = df[[date_col, cons_col]].copy()
                sub.columns = ["date", "consumption"]
                sub = sub.dropna(subset=["date"])
                sub["consumption"] = pd.to_numeric(sub["consumption"], errors="coerce")
                sub = sub[sub["consumption"].notna()]
                return sub.reset_index(drop=True)
            return None

        result["day"]   = build_section(date_cols[0] if len(date_cols) > 0 else None,
                                        cons_cols[0]  if len(cons_cols) > 0 else None)
        result["night"] = build_section(date_cols[1] if len(date_cols) > 1 else None,
                                        cons_cols[1]  if len(cons_cols) > 1 else None)
    else:
        # Single register format
        date_col = find_col(["date", "read date", "reading date"], cols)
        cons_col = find_col(["consumption", "kwh", "usage"], cols)

        if not date_col or not cons_col:
            raise ValueError("Could not find Date and Consumption columns. Please check your file.")

        sub = df[[date_col, cons_col]].copy()
        sub.columns = ["date", "consumption"]
        sub = sub.dropna(subset=["date"])
        sub["consumption"] = pd.to_numeric(sub["consumption"], errors="coerce")
        sub = sub[sub["consumption"].notna()]
        result["day"] = sub.reset_index(drop=True)

    return result


def build_timeline(parsed):
    """Build unified timeline from parsed data, compute daily rates."""
    day   = parsed["day"]
    night = parsed["night"]
    rows  = []

    for i, row in day.iterrows():
        label  = str(row["date"]).strip()
        d_cons = float(row["consumption"]) if pd.notna(row["consumption"]) else 0

        n_cons = 0
        if night is not None and i < len(night):
            n_val = night.iloc[i]["consumption"]
            n_cons = float(n_val) if pd.notna(n_val) else 0

        # Estimate days between reads (use index difference or default 30)
        if i + 1 < len(day):
            next_cons = float(day.iloc[i+1]["consumption"]) if pd.notna(day.iloc[i+1]["consumption"]) else 0
            # rough days based on typical billing cycles
            days = 1 if d_cons < 50 else 30
        else:
            days = 30

        # Try to parse actual days from dates
        try:
            curr_date = pd.to_datetime(label, dayfirst=True)
            if i + 1 < len(day):
                next_date = pd.to_datetime(str(day.iloc[i+1]["date"]).strip(), dayfirst=True)
                days = max(1, abs((curr_date - next_date).days))
            else:
                days = 30
        except:
            days = 30

        total = d_cons + n_cons
        rows.append({
            "label":      label,
            "days":       days,
            "day_kwh":    d_cons,
            "night_kwh":  n_cons,
            "total_kwh":  total,
            "daily_rate": round(total / days, 2) if days > 0 else 0,
            "r01_daily":  round(d_cons / days, 2) if days > 0 else 0,
            "r02_daily":  round(n_cons / days, 2) if days > 0 else 0,
            "night_pct":  round(n_cons / d_cons * 100, 1) if d_cons > 0 else 0,
        })

    return pd.DataFrame(rows)


# ─── ANOMALY ENGINE ───────────────────────────────────────────────────────────
def detect_anomalies(tl, has_r02):
    """
    Run all anomaly checks. Returns list of flags and overall verdict.
    Verdict: INVESTIGATE | MONITOR | OK
    """
    flags   = []
    score   = 0  # higher = more suspicious
    rates   = tl["daily_rate"].dropna().tolist()
    avg_rate = sum(rates) / len(rates) if rates else 0
    peak     = max(rates) if rates else 0
    recent   = sum(rates[-4:]) / min(4, len(rates)) if rates else 0

    # ── 1. Above UK average ──
    uk_multiple = round(peak / UK_AVG_DAILY, 1)
    if peak > UK_AVG_DAILY * HIGH_MULTIPLE:
        flags.append({
            "level": "red",
            "title": f"CONSUMPTION {uk_multiple}× UK HOUSEHOLD AVERAGE",
            "body":  f"Peak usage reached {peak:.1f} kWh/day against the UK average of ~{UK_AVG_DAILY} kWh/day. "
                     f"This is {uk_multiple}× higher than a typical household and cannot easily be explained by normal usage."
        })
        score += 3

    # ── 2. Unexplained spike or drop ──
    for i in range(1, len(rates)):
        prev, curr = rates[i-1], rates[i]
        if prev > 0:
            change = (curr - prev) / prev
            if abs(change) > SPIKE_THRESHOLD:
                direction = "spike" if change > 0 else "drop"
                flags.append({
                    "level": "red",
                    "title": f"UNEXPLAINED {direction.upper()} IN CONSUMPTION",
                    "body":  f"Consumption {direction}d by {abs(change)*100:.0f}% between consecutive periods "
                             f"({prev:.1f} → {curr:.1f} kWh/day) with no recorded supply change. "
                             f"This warrants investigation."
                })
                score += 2
                break

    # ── 3. Steadily rising trend ──
    rising_count = 0
    for i in range(1, len(rates)):
        if rates[i] > rates[i-1]:
            rising_count += 1
        else:
            rising_count = 0
    if rising_count >= RISING_MONTHS:
        flags.append({
            "level": "amber",
            "title": f"CONSUMPTION RISING STEADILY FOR {rising_count}+ CONSECUTIVE PERIODS",
            "body":  f"Usage has been climbing consistently without any obvious seasonal explanation. "
                     f"A steadily rising trend over {rising_count} periods is unusual and should be monitored."
        })
        score += 2

    # ── 4. Night rate unusually high (R02 only) ──
    if has_r02:
        high_night = tl[tl["night_pct"] > NIGHT_PCT_NORMAL]
        if not high_night.empty:
            avg_night_pct = tl["night_pct"].mean()
            flags.append({
                "level": "amber",
                "title": f"NIGHT RATE (R02) ABNORMALLY HIGH",
                "body":  f"Night consumption averaged {avg_night_pct:.0f}% of day consumption across flagged periods, "
                         f"compared to a normal range of 20–32%. High overnight usage with no obvious cause "
                         f"supports the case for an engineer investigation."
            })
            score += 2

    # ── 5. Consistent high — not a spike but still very high ──
    consistently_high = sum(1 for r in rates if r > UK_AVG_DAILY * 2)
    if consistently_high >= 3 and score < 3:
        flags.append({
            "level": "amber",
            "title": "CONSISTENTLY HIGH USAGE ACROSS MULTIPLE PERIODS",
            "body":  f"Consumption has been above 2× the UK average for {consistently_high} periods. "
                     f"Even if there is no single spike, the sustained high level is worth keeping an eye on."
        })
        score += 1

    # ── 6. All clear ──
    if not flags:
        flags.append({
            "level": "green",
            "title": "NO SIGNIFICANT ANOMALIES DETECTED",
            "body":  "Consumption appears within normal ranges. No immediate investigation is required."
        })

    # ── Verdict ──
    if score >= 4:
        verdict = "INVESTIGATE"
        verdict_text  = "🔴 Send Engineer with Check Meter"
        verdict_sub   = "Consumption pattern suggests the meter may not be measuring correctly. A site visit with a check meter is recommended."
        verdict_class = "verdict-investigate"
    elif score >= 2:
        verdict = "MONITOR"
        verdict_text  = "🟠 Monitor — Keep an Eye On This"
        verdict_sub   = "Some anomalies detected but not conclusive. Review again at next read."
        verdict_class = "verdict-monitor"
    else:
        verdict = "OK"
        verdict_text  = "✅ No Investigation Needed"
        verdict_sub   = "Consumption looks normal. No action required at this time."
        verdict_class = "verdict-ok"

    return flags, verdict, verdict_text, verdict_sub, verdict_class, score


# ─── CHARTS ───────────────────────────────────────────────────────────────────
def build_chart(tl, has_r02):
    if has_r02:
        fig = make_subplots(rows=2, cols=1,
            subplot_titles=["Daily Consumption Rate (kWh/day)", "R01 Day vs R02 Night Split"],
            vertical_spacing=0.14, row_heights=[0.6, 0.4])
    else:
        fig = make_subplots(rows=1, cols=1)

    fig.add_trace(go.Scatter(
        x=tl["label"], y=tl["daily_rate"], mode="lines+markers",
        name="Total kWh/day",
        line=dict(color="#00d4ff", width=2.5),
        marker=dict(size=8, color="#00d4ff", line=dict(color="#fff", width=1)),
        hovertemplate="<b>%{x}</b><br>%{y:.1f} kWh/day<extra></extra>",
    ), row=1, col=1)

    fig.add_hline(y=UK_AVG_DAILY, line_dash="dash", line_color="#2dc653",
                  annotation_text="UK Avg ~10 kWh/day", annotation_font_color="#2dc653", row=1, col=1)

    if has_r02:
        fig.add_trace(go.Bar(
            x=tl["label"], y=tl["r01_daily"], name="R01 Day",
            marker_color="rgba(44,74,110,0.9)",
            hovertemplate="<b>%{x}</b><br>R01: %{y:.1f} kWh/day<extra></extra>",
        ), row=2, col=1)
        fig.add_trace(go.Bar(
            x=tl["label"], y=tl["r02_daily"], name="R02 Night",
            marker_color="rgba(0,212,255,0.5)",
            hovertemplate="<b>%{x}</b><br>R02: %{y:.1f} kWh/day<extra></extra>",
        ), row=2, col=1)

    fig.update_layout(
        barmode="stack", height=480 if has_r02 else 360,
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="DM Mono", color="#8fa3bc", size=11),
        margin=dict(l=10, r=10, t=40, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="right", x=1,
                    bgcolor="rgba(0,0,0,0)", font=dict(color="#e8f0f9")),
        xaxis=dict(showgrid=False, tickangle=-45, tickfont=dict(size=9)),
        yaxis=dict(gridcolor="#1e3352", zeroline=False),
    )
    if has_r02:
        fig.update_layout(xaxis2=dict(showgrid=False, tickangle=-45, tickfont=dict(size=9)),
                          yaxis2=dict(gridcolor="#1e3352", zeroline=False))
    return fig


# ─── EXPORT: WORD ─────────────────────────────────────────────────────────────
def generate_word(customer_name, meter_number, verdict_text, verdict_sub, flags, tl, has_r02, siteworks_note):
    doc = Document()

    # Title
    title = doc.add_heading("Smart Meter Consumption Analysis", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph(f"Customer: {customer_name}")
    doc.add_paragraph(f"Meter: {meter_number}")
    doc.add_paragraph(f"Date: {datetime.today().strftime('%d %B %Y')}")
    doc.add_paragraph(f"Register: {'R01 Day + R02 Night' if has_r02 else 'R01 Day only'}")
    doc.add_paragraph("")

    # Verdict
    doc.add_heading("Verdict", level=1)
    p = doc.add_paragraph(verdict_text)
    p.runs[0].bold = True
    doc.add_paragraph(verdict_sub)
    doc.add_paragraph("")

    # Findings
    doc.add_heading("Anomaly Flags", level=1)
    for flag in flags:
        p = doc.add_paragraph()
        run = p.add_run(flag["title"])
        run.bold = True
        if flag["level"] == "red":
            run.font.color.rgb = RGBColor(0xE6, 0x39, 0x46)
        elif flag["level"] == "amber":
            run.font.color.rgb = RGBColor(0xFF, 0x8C, 0x00)
        else:
            run.font.color.rgb = RGBColor(0x2D, 0xC6, 0x53)
        doc.add_paragraph(flag["body"])

    doc.add_paragraph("")

    # Data table
    doc.add_heading("Consumption Data", level=1)
    cols = ["Period", "Days", "R01 Day (kWh)", "kWh/day"]
    if has_r02:
        cols += ["R02 Night (kWh)", "Night %"]
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    for i, h in enumerate(cols):
        table.rows[0].cells[i].text = h
    for _, row in tl.iterrows():
        cells = table.add_row().cells
        cells[0].text = str(row["label"])
        cells[1].text = str(row["days"])
        cells[2].text = f"{row['day_kwh']:.1f}"
        cells[3].text = f"{row['daily_rate']:.1f}"
        if has_r02:
            cells[4].text = f"{row['night_kwh']:.1f}"
            cells[5].text = f"{row['night_pct']:.0f}%"

    doc.add_paragraph("")

    # Siteworks note
    doc.add_heading("Siteworks Note", level=1)
    for line in siteworks_note.split("\n"):
        doc.add_paragraph(line)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


# ─── EXPORT: PDF ──────────────────────────────────────────────────────────────
def generate_pdf(customer_name, meter_number, verdict_text, verdict_sub, flags, tl, has_r02, siteworks_note):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
                            rightMargin=inch*0.8, leftMargin=inch*0.8,
                            topMargin=inch*0.8, bottomMargin=inch*0.8)
    styles = getSampleStyleSheet()
    story  = []

    NAVY  = colors.HexColor("#0f1b2d")
    BLUE  = colors.HexColor("#2E75B6")
    RED   = colors.HexColor("#e63946")
    AMBER = colors.HexColor("#ff8c00")
    GREEN = colors.HexColor("#2dc653")
    WHITE = colors.white

    title_style = ParagraphStyle("title", parent=styles["Title"],
                                 fontSize=18, textColor=WHITE, backColor=NAVY,
                                 spaceAfter=6, alignment=1, borderPad=10)
    h1_style    = ParagraphStyle("h1", parent=styles["Heading1"],
                                 fontSize=13, textColor=BLUE, spaceBefore=14, spaceAfter=4)
    body_style  = ParagraphStyle("body", parent=styles["Normal"],
                                 fontSize=10, spaceAfter=4, leading=14)
    flag_red    = ParagraphStyle("flag_red",   parent=body_style, textColor=RED,   fontName="Helvetica-Bold")
    flag_amber  = ParagraphStyle("flag_amber", parent=body_style, textColor=AMBER, fontName="Helvetica-Bold")
    flag_green  = ParagraphStyle("flag_green", parent=body_style, textColor=GREEN, fontName="Helvetica-Bold")

    story.append(Paragraph("Smart Meter Consumption Analysis", title_style))
    story.append(Spacer(1, 10))
    story.append(Paragraph(f"<b>Customer:</b> {customer_name}", body_style))
    story.append(Paragraph(f"<b>Meter:</b> {meter_number}", body_style))
    story.append(Paragraph(f"<b>Date:</b> {datetime.today().strftime('%d %B %Y')}", body_style))
    story.append(Paragraph(f"<b>Register:</b> {'R01 Day + R02 Night' if has_r02 else 'R01 Day only'}", body_style))
    story.append(HRFlowable(width="100%", color=BLUE, spaceAfter=8))

    story.append(Paragraph("Verdict", h1_style))
    story.append(Paragraph(f"<b>{verdict_text}</b>", body_style))
    story.append(Paragraph(verdict_sub, body_style))
    story.append(HRFlowable(width="100%", color=BLUE, spaceAfter=8))

    story.append(Paragraph("Anomaly Flags", h1_style))
    for flag in flags:
        style = flag_red if flag["level"] == "red" else (flag_amber if flag["level"] == "amber" else flag_green)
        story.append(Paragraph(flag["title"], style))
        story.append(Paragraph(flag["body"], body_style))
        story.append(Spacer(1, 6))

    story.append(HRFlowable(width="100%", color=BLUE, spaceAfter=8))
    story.append(Paragraph("Consumption Data", h1_style))

    col_headers = ["Period", "Days", "R01 Day\n(kWh)", "kWh/day"]
    if has_r02:
        col_headers += ["R02 Night\n(kWh)", "Night %"]
    table_data = [col_headers]
    for _, row in tl.iterrows():
        r = [str(row["label"]), str(row["days"]),
             f"{row['day_kwh']:.1f}", f"{row['daily_rate']:.1f}"]
        if has_r02:
            r += [f"{row['night_kwh']:.1f}", f"{row['night_pct']:.0f}%"]
        table_data.append(r)

    col_count = len(col_headers)
    col_width  = (A4[0] - inch * 1.6) / col_count
    t = Table(table_data, colWidths=[col_width] * col_count)
    t.setStyle(TableStyle([
        ("BACKGROUND",  (0,0), (-1,0), NAVY),
        ("TEXTCOLOR",   (0,0), (-1,0), WHITE),
        ("FONTNAME",    (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE",    (0,0), (-1,-1), 8),
        ("GRID",        (0,0), (-1,-1), 0.5, colors.HexColor("#2c4a6e")),
        ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#f2f6fa")]),
        ("ALIGN",       (0,0), (-1,-1), "CENTER"),
        ("VALIGN",      (0,0), (-1,-1), "MIDDLE"),
        ("PADDING",     (0,0), (-1,-1), 4),
    ]))
    story.append(t)
    story.append(Spacer(1, 14))

    story.append(HRFlowable(width="100%", color=BLUE, spaceAfter=8))
    story.append(Paragraph("Siteworks Note", h1_style))
    for line in siteworks_note.split("\n"):
        if line.strip():
            story.append(Paragraph(line, body_style))

    doc.build(story)
    buf.seek(0)
    return buf


# ─── AI ───────────────────────────────────────────────────────────────────────
def build_system_prompt(customer_name, meter_number, tl, flags, verdict, has_r02):
    timeline_str = tl[["label","daily_rate","day_kwh","night_kwh"]].to_string(index=False)
    flag_str     = "\n".join(f"[{f['level'].upper()}] {f['title']}: {f['body']}" for f in flags)
    return f"""You are an expert energy analyst assistant helping a utility company agent investigate customer smart meter consumption disputes.

CUSTOMER: {customer_name}
METER: {meter_number}
REGISTER TYPE: {'R01 Day + R02 Night' if has_r02 else 'R01 Day only'}
OVERALL VERDICT: {verdict}

ANOMALY FLAGS DETECTED:
{flag_str}

CONSUMPTION TIMELINE:
{timeline_str}

UK AVERAGE: ~{UK_AVG_DAILY} kWh/day for a typical household.

YOUR ROLE:
- Help the agent understand the consumption pattern in plain simple English
- Answer questions about whether the meter should be investigated
- Explain what a check meter investigation involves
- Draft siteworks notes or customer communications if asked
- Be concise, clear and jargon-free — your audience is a customer service agent, not an engineer
- Always base your answers on the data provided above"""


def build_siteworks_note(customer_name, meter_number, verdict, flags, tl, has_r02):
    peak = tl["daily_rate"].max()
    uk_x = round(peak / UK_AVG_DAILY, 1)
    flag_summary = " ".join(f["title"] + "." for f in flags if f["level"] in ["red", "amber"])
    register     = "R01 day rate only" if not has_r02 else "R01 day and R02 night rates"
    return f"""To: Siteworks Team
Re: Meter Accuracy Request — {customer_name} | Meter {meter_number}
Date: {datetime.today().strftime('%d %B %Y')}

Hi team,

I am writing to request a meter accuracy investigation for the above customer. The customer has raised concerns about their consumption being abnormally high and we would like an engineer to attend the property with a check meter to confirm whether the meter is running correctly.

Looking at the data, consumption peaked at around {peak:.0f} kWh/day which is approximately {uk_x}x the UK household average. The meter is on {register} and all reads are smart meter reads. The key findings from my analysis are set out below.

My Findings

{flag_summary}

Could you please arrange a site visit at your earliest convenience and let us know the outcome so we can update the customer accordingly?

Many thanks

[Your name]
[Your team]
[Your contact]"""


def stream_response(messages, system):
    client = anthropic.Anthropic()
    with client.messages.stream(
        model="claude-sonnet-4-20250514",
        max_tokens=1024,
        system=system,
        messages=messages,
    ) as stream:
        for text in stream.text_stream:
            yield text


# ─── SESSION STATE ─────────────────────────────────────────────────────────────
for key, default in [
    ("chat_history", []), ("parsed", None), ("timeline", None),
    ("flags", None), ("verdict", None), ("verdict_text", None),
    ("verdict_sub", None), ("verdict_class", None),
    ("customer_name", ""), ("meter_number", ""),
    ("has_r02", False), ("siteworks_note", ""), ("_quick_q", ""),
]:
    if key not in st.session_state:
        st.session_state[key] = default


# ─── SIDEBAR ──────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("<div style='font-family:Syne,sans-serif;font-size:1.1rem;font-weight:800;color:#00d4ff;padding:1rem 0 0.5rem'>⚡ Smart Meter Analyser</div>", unsafe_allow_html=True)
    st.markdown("<hr>", unsafe_allow_html=True)

    st.markdown("<div style='font-size:0.75rem;color:#8fa3bc;margin-bottom:0.4rem'>CUSTOMER DETAILS</div>", unsafe_allow_html=True)
    st.session_state.customer_name = st.text_input("Customer Name", value=st.session_state.customer_name, placeholder="e.g. Miss Farzana Alam")
    st.session_state.meter_number  = st.text_input("Meter Number",  value=st.session_state.meter_number,  placeholder="e.g. 24L3239287")

    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("<div style='font-size:0.75rem;color:#8fa3bc;margin-bottom:0.4rem'>UPLOAD METER DATA</div>", unsafe_allow_html=True)
    uploaded = st.file_uploader("Excel or CSV file", type=["xlsx", "csv"])

    if uploaded:
        with st.spinner("Analysing meter data…"):
            try:
                parsed = smart_parse(uploaded, uploaded.name)

                # Override meter number if found in file
                if parsed["meter_number"] and not st.session_state.meter_number:
                    st.session_state.meter_number = parsed["meter_number"]

                tl    = build_timeline(parsed)
                flags, verdict, verdict_text, verdict_sub, verdict_class, score = detect_anomalies(tl, parsed["has_r02"])
                note  = build_siteworks_note(
                    st.session_state.customer_name or "Customer",
                    st.session_state.meter_number  or "Unknown",
                    verdict, flags, tl, parsed["has_r02"]
                )

                st.session_state.parsed        = parsed
                st.session_state.timeline      = tl
                st.session_state.flags         = flags
                st.session_state.verdict       = verdict
                st.session_state.verdict_text  = verdict_text
                st.session_state.verdict_sub   = verdict_sub
                st.session_state.verdict_class = verdict_class
                st.session_state.has_r02       = parsed["has_r02"]
                st.session_state.siteworks_note = note
                st.session_state.chat_history  = []
                st.success(f"✓ Loaded · {'R01 + R02' if parsed['has_r02'] else 'R01 only'} detected")
            except Exception as e:
                st.error(f"Could not parse file: {e}")

    st.markdown("<hr>", unsafe_allow_html=True)
    api_key = st.text_input("Anthropic API Key", type="password", placeholder="sk-ant-…")
    if api_key:
        os.environ["ANTHROPIC_API_KEY"] = api_key

    st.markdown("<hr>", unsafe_allow_html=True)
    st.markdown("<div style='font-size:0.75rem;color:#8fa3bc;margin-bottom:0.5rem'>QUICK QUESTIONS</div>", unsafe_allow_html=True)
    for q in [
        "Is this meter faulty?",
        "Explain the findings in simple terms",
        "Should we send an engineer?",
        "Why might consumption have dropped suddenly?",
        "Draft a response to the customer",
        "What does a check meter investigation involve?",
    ]:
        if st.button(q, key=f"q_{q[:18]}", use_container_width=True):
            st.session_state._quick_q = q

    st.markdown("<hr>", unsafe_allow_html=True)
    if st.button("🗑 Clear & Start New Case", use_container_width=True):
        for key in ["parsed","timeline","flags","verdict","verdict_text","verdict_sub",
                    "verdict_class","has_r02","siteworks_note","chat_history","customer_name","meter_number"]:
            st.session_state[key] = None if key not in ["chat_history"] else []
        st.rerun()


# ─── MAIN ─────────────────────────────────────────────────────────────────────
name    = st.session_state.customer_name or "No customer loaded"
meter   = st.session_state.meter_number  or "—"
has_r02 = st.session_state.has_r02
tl      = st.session_state.timeline
flags   = st.session_state.flags
verdict = st.session_state.verdict

st.markdown(f"""
<div class='app-header'>
    <h1>⚡ Smart Meter Consumption Analyser</h1>
    <p>CUSTOMER: {name.upper()} &nbsp;·&nbsp; METER: {meter} &nbsp;·&nbsp; REGISTER: {'R01 + R02' if has_r02 else 'R01 DAY ONLY'}</p>
</div>
""", unsafe_allow_html=True)

if tl is None:
    st.info("👈 Upload a customer's meter data file in the sidebar to get started.")
    st.markdown("""
    <div class='flag blue'>
        <div class='flag-title'>ℹ HOW TO USE THIS TOOL</div>
        Upload any Excel or CSV file containing meter reads. The tool will automatically detect whether it is R01 only or R01 and R02, 
        analyse the consumption pattern, flag any anomalies, give a clear verdict on whether to investigate, 
        and generate a ready-to-send note to the siteworks team.
    </div>
    """, unsafe_allow_html=True)
else:
    # ── Verdict banner ──
    st.markdown(f"""
    <div class='verdict-box {st.session_state.verdict_class}'>
        <div class='verdict-title'>{st.session_state.verdict_text}</div>
        <div class='verdict-sub'>{st.session_state.verdict_sub}</div>
    </div>
    """, unsafe_allow_html=True)

    # ── KPI cards ──
    peak      = tl["daily_rate"].max()
    avg_rate  = tl["daily_rate"].mean()
    uk_mult   = round(peak / UK_AVG_DAILY, 1)
    recent    = tl.tail(4)["daily_rate"].mean()
    r02_label = f"{tl['night_pct'].mean():.0f}% of R01" if has_r02 else "N/A"
    r02_class = "warn" if has_r02 and tl["night_pct"].mean() > NIGHT_PCT_NORMAL else "info"

    st.markdown(f"""
    <div class='metric-grid'>
        <div class='metric-card danger'>
            <div class='label'>Peak Daily Rate</div>
            <div class='value'>{peak:.1f} kWh</div>
            <div class='sub'>{uk_mult}× UK average</div>
        </div>
        <div class='metric-card warn'>
            <div class='label'>Average Daily Rate</div>
            <div class='value'>{avg_rate:.1f} kWh</div>
            <div class='sub'>across all periods</div>
        </div>
        <div class='metric-card info'>
            <div class='label'>Recent Daily Rate</div>
            <div class='value'>{recent:.1f} kWh</div>
            <div class='sub'>last 4 periods</div>
        </div>
        <div class='metric-card {r02_class}'>
            <div class='label'>Night Rate (R02)</div>
            <div class='value'>{r02_label}</div>
            <div class='sub'>normal range 20–32%</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # ── Tabs ──
    tab1, tab2, tab3, tab4, tab5 = st.tabs(["📊 Charts", "🔍 Findings", "📋 Data", "📝 Siteworks Note", "🤖 AI Assistant"])

    with tab1:
        st.plotly_chart(build_chart(tl, has_r02), use_container_width=True)

    with tab2:
        st.markdown("<div class='section-head'>Anomaly Flags</div>", unsafe_allow_html=True)
        for flag in flags:
            st.markdown(f"""
            <div class='flag {flag["level"]}'>
                <div class='flag-title'>{flag["title"]}</div>
                {flag["body"]}
            </div>
            """, unsafe_allow_html=True)

    with tab3:
        cols = ["label","days","day_kwh","daily_rate"]
        col_names = ["Period","Days","R01 Day (kWh)","kWh/day"]
        if has_r02:
            cols     += ["night_kwh","night_pct"]
            col_names += ["R02 Night (kWh)","Night %"]
        display = tl[cols].copy()
        display.columns = col_names
        fmt = {"R01 Day (kWh)":"{:.1f}", "kWh/day":"{:.1f}"}
        if has_r02:
            fmt.update({"R02 Night (kWh)":"{:.1f}", "Night %":"{:.0f}%"})
        st.dataframe(display.style.format(fmt), use_container_width=True, height=460)

        buf = io.BytesIO()
        display.to_excel(buf, index=False)
        st.download_button("⬇ Download data as XLSX", buf.getvalue(), "meter_data.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    with tab4:
        st.markdown("<div class='section-head'>Siteworks Note</div>", unsafe_allow_html=True)
        note = st.text_area("", value=st.session_state.siteworks_note, height=340, label_visibility="collapsed")
        st.session_state.siteworks_note = note

        col1, col2 = st.columns(2)
        with col1:
            word_buf = generate_word(name, meter, st.session_state.verdict_text,
                                     st.session_state.verdict_sub, flags, tl, has_r02, note)
            st.download_button("⬇ Download as Word", word_buf.getvalue(),
                               f"siteworks_note_{name.replace(' ','_')}.docx",
                               "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        with col2:
            pdf_buf = generate_pdf(name, meter, st.session_state.verdict_text,
                                   st.session_state.verdict_sub, flags, tl, has_r02, note)
            st.download_button("⬇ Download as PDF", pdf_buf.getvalue(),
                               f"siteworks_note_{name.replace(' ','_')}.pdf", "application/pdf")

    with tab5:
        st.markdown("<div style='font-family:DM Mono,monospace;font-size:0.78rem;color:#8fa3bc;margin-bottom:1rem'>Ask anything about this customer's consumption pattern, what the findings mean, or what action to take.</div>", unsafe_allow_html=True)

        if st.session_state.chat_history:
            html = "<div class='chat-container'>"
            for msg in st.session_state.chat_history:
                if msg["role"] == "user":
                    html += f"<div class='msg-label'>You</div><div class='msg-user'>{msg['content']}</div>"
                else:
                    html += f"<div class='msg-label'>AI Analyst</div><div class='msg-assistant'>{msg['content'].replace(chr(10), '<br>')}</div>"
            html += "</div>"
            st.markdown(html, unsafe_allow_html=True)

        prefill = st.session_state._quick_q or ""
        st.session_state._quick_q = ""

        col1, col2 = st.columns([5,1])
        with col1:
            user_input = st.text_input("", placeholder="e.g. Is this meter faulty? Should we send an engineer?",
                                       label_visibility="collapsed", value=prefill)
        with col2:
            send = st.button("Send ⚡", use_container_width=True)

        if send and user_input.strip():
            if not os.environ.get("ANTHROPIC_API_KEY"):
                st.error("Enter your Anthropic API key in the sidebar.")
            else:
                st.session_state.chat_history.append({"role": "user", "content": user_input})
                system   = build_system_prompt(name, meter, tl, flags, verdict, has_r02)
                response = ""
                with st.spinner("Thinking…"):
                    try:
                        for chunk in stream_response(st.session_state.chat_history, system):
                            response += chunk
                        st.session_state.chat_history.append({"role": "assistant", "content": response})
                    except Exception as e:
                        st.error(f"API error: {e}")
                st.rerun()
