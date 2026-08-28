"""
Rwanda Mid-Year Calibration — Executive Dashboard
---------------------------------------------------
Streamlit dashboard for the "Rwanda_Mid_Year_Calibration_Analysis" workbook.

Run locally:
    pip install -r requirements.txt
    streamlit run app.py

Expects a workbook with these sheets (same names as the source file):
    - All Sraff Data          (raw employee-level data)
    - Calibration Summary
    - Overall Curve
    - Gender Analysis
    - Level Analysis
    - Department Analysis
    - Manager Analysis
"""

import base64
import io
import os
import re

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(
    page_title="Rwanda Mid-Year Calibration",
    page_icon="◆",
    layout="wide",
    initial_sidebar_state="expanded",
)


INK = "#11225B"       
INK_2 = "#1B3170"       
BG = "#F1F3F6"          
CARD = "#FFFFFF"
LINE = "#E2E5EB"
TEXT = "#182233"
TEXT_MUTE = "#69707F"
GOLD = "#D05940"        
GOLD_SOFT = "#F7E1DB"   
BRAND_BLUE = "#84C4E5"  

RATING_COLORS = {
    "Not Meeting": "#B23A2E",
    "Partially Meeting": "#C98A2C",
    "Fully Meeting": "#2E7D5B",
    "Exceeding": "#2B5F8A",
}
RATING_ORDER = ["Not Meeting", "Partially Meeting", "Fully Meeting", "Exceeding"]

RAW_SHEET = "All Sraff Data"
SEGMENT_SHEETS = {
    "Gender Analysis": "Gender",
    "Level Analysis": "Level",
    "Department Analysis": "Department",
    "Manager Analysis": "Manager",
}
RATING_COLS = [
    ("Not Meet #", "Not Meet %", "Not Meeting"),
    ("Partially #", "Partially %", "Partially Meeting"),
    ("Fully #", "Fully %", "Fully Meeting"),
    ("Exceed #", "Exceed %", "Exceeding"),
]

DEFAULT_FILE = os.path.join(os.path.dirname(__file__), "Rwanda_Mid_Year_Calibration_Analysis.xlsm")
LOGO_FILE = os.path.join(os.path.dirname(__file__), "inkomoko_logo.png")
FONT_BODY = "'Inter', -apple-system, sans-serif"
FONT_DISPLAY = "'Fraunces', Georgia, serif"
FONT_MONO = "'IBM Plex Mono', 'SFMono-Regular', monospace"


def inject_theme():
    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,400;9..144,500;9..144,600&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');

        html, body, [class*="css"] {{ font-family: {FONT_BODY}; color: {TEXT}; }}
        .stApp {{ background: {BG}; }}
        #MainMenu, footer, header {{ visibility: hidden; }}
        .block-container {{ padding-top: 1.6rem; padding-bottom: 3rem; max-width: 1500px; }}

        /* ---- Sidebar ---- */
        [data-testid="stSidebar"] {{
            background: {INK};
            border-right: 1px solid {INK_2};
        }}
        [data-testid="stSidebar"] * {{ color: #E7EAF2 !important; }}

        /* ---- File uploader: force dark, readable text on its white
           dropzone (it sits on a white card, not the navy sidebar, so the
           sidebar-wide light-text rule above was leaving it washed out) ---- */
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] {{
            background: {CARD};
            border: 2px dashed {BRAND_BLUE};
            border-radius: 10px;
        }}
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] * {{
            color: {TEXT} !important;
        }}
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] small {{
            color: {TEXT_MUTE} !important;
        }}
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button {{
            background: {GOLD} !important;
            color: #FFFFFF !important;
            border: none !important;
            font-weight: 600;
            border-radius: 8px;
        }}
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] button:hover {{
            background: #B94A34 !important;
        }}
        [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] svg {{
            fill: {BRAND_BLUE} !important;
        }}
        /* the "uploaded file" chip after a file is picked */
        [data-testid="stSidebar"] [data-testid="stFileUploaderFile"] {{
            color: #E7EAF2 !important;
        }}
        [data-testid="stSidebar"] .stRadio label {{
            font-family: {FONT_BODY}; font-size: 0.92rem; padding: 2px 0;
        }}
        [data-testid="stSidebar"] hr {{ border-color: #2A3E5F; }}
        .sb-eyebrow {{
            font-family: {FONT_MONO}; font-size: 0.68rem; letter-spacing: 0.14em;
            color: {GOLD} !important; text-transform: uppercase; margin-bottom: 2px;
        }}
        .sb-title {{
            font-family: {FONT_DISPLAY}; font-weight: 600; font-size: 1.35rem;
            line-height: 1.25; margin-bottom: 1.1rem; color: #FFFFFF !important;
        }}
        .sb-nav-label {{ margin-top: 0.4rem; margin-bottom: 0.5rem; }}

        /* ---- Sidebar navigation (styled radio list) ---- */
        [data-testid="stSidebar"] [data-testid="stRadio"] > div {{
            gap: 0.2rem;
        }}
        [data-testid="stSidebar"] [data-testid="stRadio"] label {{
            background: transparent;
            border-radius: 8px;
            border-left: 3px solid transparent;
            padding: 0.55rem 0.7rem 0.55rem 0.6rem;
            margin: 0;
            width: 100%;
            cursor: pointer;
            transition: background 0.15s ease, border-color 0.15s ease;
        }}
        [data-testid="stSidebar"] [data-testid="stRadio"] label:hover {{
            background: rgba(255, 255, 255, 0.06);
        }}
        [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) {{
            background: rgba(184, 132, 46, 0.16);
            border-left: 3px solid {GOLD};
        }}
        [data-testid="stSidebar"] [data-testid="stRadio"] label p {{
            font-size: 0.95rem !important;
            color: #C7CCDA !important;
            transition: color 0.15s ease;
        }}
        [data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) p {{
            color: #FFFFFF !important;
            font-weight: 600 !important;
        }}
        /* hide BaseWeb's default circle indicator — the left accent bar +
           background now carries the selected state */
        [data-testid="stSidebar"] [data-testid="stRadio"] label > div:first-child {{
            display: none;
        }}

        /* ---- Hero ---- */
        .hero {{
            background: linear-gradient(135deg, {INK} 0%, {INK_2} 100%);
            border-radius: 14px; padding: 2rem 2.2rem 1.6rem 2.2rem;
            margin-bottom: 1.4rem; color: #EFEFEF;
        }}
        .hero-eyebrow {{
            font-family: {FONT_MONO}; letter-spacing: 0.16em; font-size: 0.72rem;
            text-transform: uppercase; color: {GOLD}; margin-bottom: 0.5rem;
        }}
        .hero-title {{
            font-family: {FONT_DISPLAY}; font-weight: 600; font-size: 2.1rem;
            color: #FFFFFF; line-height: 1.15; margin-bottom: 0.3rem;
        }}
        .hero-sub {{ font-size: 0.95rem; color: #C7CCDA; max-width: 640px; }}

        /* ---- Page header (non-hero pages) ---- */
        .page-eyebrow {{
            font-family: {FONT_MONO}; letter-spacing: 0.14em; font-size: 0.7rem;
            text-transform: uppercase; color: {GOLD}; margin-bottom: 0.15rem;
        }}
        .page-title {{
            font-family: {FONT_DISPLAY}; font-weight: 600; font-size: 1.7rem;
            color: {INK}; margin-bottom: 1.1rem;
        }}

        /* ---- KPI cards ---- */
        .kpi-card {{
            background: {CARD}; border: 1px solid {LINE}; border-radius: 12px;
            padding: 0.95rem 1.1rem; height: 100%; min-height: 112px;
            display: flex; flex-direction: column; justify-content: space-between;
        }}
        .kpi-label {{
            font-size: 0.74rem; color: {TEXT_MUTE}; text-transform: uppercase;
            letter-spacing: 0.05em; margin-bottom: 0.35rem;
        }}
        .kpi-value {{
            font-family: {FONT_MONO}; font-weight: 600;
            font-size: clamp(1.05rem, 1.55vw, 1.55rem);
            color: {INK}; line-height: 1;
            white-space: nowrap;
        }}
        .kpi-target {{ font-size: 0.76rem; color: {TEXT_MUTE}; margin-top: 0.35rem; }}
        .kpi-flag-ok {{ color: #2E7D5B; font-weight: 600; }}
        .kpi-flag-risk {{ color: #B23A2E; font-weight: 600; }}

        /* ---- Risk / intel chips ---- */
        .chip {{
            border-radius: 10px; padding: 0.7rem 0.9rem; margin-bottom: 0.55rem;
            border-left: 3px solid; font-size: 0.86rem; background: {CARD};
            border-top: 1px solid {LINE}; border-right: 1px solid {LINE}; border-bottom: 1px solid {LINE};
        }}
        .chip-title {{ font-weight: 600; color: {INK}; margin-bottom: 0.15rem; }}
        .chip-risk {{ border-left-color: #B23A2E; }}
        .chip-watch {{ border-left-color: {GOLD}; }}
        .chip-ok {{ border-left-color: #2E7D5B; }}

        /* ---- Section card wrapper ---- */
        .panel {{
            background: {CARD}; border: 1px solid {LINE}; border-radius: 12px;
            padding: 1.1rem 1.2rem; margin-bottom: 1rem;
        }}
        .panel-title {{
            font-family: {FONT_DISPLAY}; font-weight: 600; font-size: 1.05rem;
            color: {INK}; margin-bottom: 0.6rem;
        }}

        /* ---- Manager flag badges ---- */
        .badge {{
            display: inline-block; padding: 0.15rem 0.55rem; border-radius: 100px;
            font-size: 0.74rem; font-weight: 600;
        }}
        .badge-mid {{ background: #E4F1EA; color: #2E7D5B; }}
        .badge-top {{ background: {GOLD_SOFT}; color: {GOLD}; }}
        .badge-low {{ background: #F5E1DE; color: #B23A2E; }}

        [data-testid="stMetricValue"] {{ font-family: {FONT_MONO}; color: {INK}; }}
        [data-testid="stMetricLabel"] {{ color: {TEXT_MUTE}; }}
        .stDataFrame {{ border: 1px solid {LINE}; border-radius: 10px; }}
        </style>
        """,
        unsafe_allow_html=True,
    )


def style_fig(fig, height=380, legend=True):
    fig.update_layout(
        height=height,
        font=dict(family=FONT_BODY, color=TEXT, size=12.5),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=10, r=10, t=48, b=10),
        title_font=dict(family=FONT_DISPLAY, size=16, color=INK),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0) if legend else None,
        showlegend=legend,
    )
    fig.update_xaxes(showgrid=False, linecolor=LINE)
    fig.update_yaxes(showgrid=True, gridcolor=LINE, zeroline=False)
    return fig


def kpi_card(label, value, target=None, flag=None):
    flag_html = ""
    if flag == "ok":
        flag_html = "<div class='kpi-target kpi-flag-ok'>On target</div>"
    elif flag == "risk":
        flag_html = "<div class='kpi-target kpi-flag-risk'>Off target</div>"
    target_html = f"<div class='kpi-target'>Target: {target}</div>" if target else ""
    card_html = (
        f'<div class="kpi-card"><div><div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div></div>'
        f'<div>{target_html}{flag_html}</div></div>'
    )
    st.markdown(card_html, unsafe_allow_html=True)


def page_header(eyebrow, title):
    st.markdown(
        f'<div class="page-eyebrow">{eyebrow}</div><div class="page-title">{title}</div>',
        unsafe_allow_html=True,
    )


def panel_title(text):
    st.markdown(f'<div class="panel-title">{text}</div>', unsafe_allow_html=True)


def render_logo():
    """White-lettered, transparent-background variant of the real Inkomoko
    logo (navy strokes recolored to white, coral/light-blue circles kept
    as-is) so it reads directly on the navy sidebar with no background
    plate needed."""
    if not os.path.exists(LOGO_FILE):
        st.markdown('<div class="sb-eyebrow">Inkomoko · Rwanda</div>', unsafe_allow_html=True)
        return
    with open(LOGO_FILE, "rb") as f:
        b64 = base64.b64encode(f.read()).decode()
    st.markdown(
        f'<div style="margin-bottom:0.6rem;">'
        f'<img src="data:image/png;base64,{b64}" width="170" /></div>',
        unsafe_allow_html=True,
    )


@st.cache_data(show_spinner=False)
def load_workbook(file_bytes: bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl")
    sheets = {}

    if RAW_SHEET in xls.sheet_names:
        raw = pd.read_excel(xls, sheet_name=RAW_SHEET)
        raw = raw.dropna(how="all")
        raw = raw.loc[:, ~raw.columns.astype(str).str.startswith("Unnamed")]
        sheets["raw"] = raw

    if "Calibration Summary" in xls.sheet_names:
        summ = pd.read_excel(xls, sheet_name="Calibration Summary", skiprows=2)
        summ = summ.dropna(how="all")
        sheets["summary"] = summ

    if "Overall Curve" in xls.sheet_names:
        curve_raw = pd.read_excel(xls, sheet_name="Overall Curve", skiprows=2)
        curve = curve_raw.dropna(subset=["Rating Category"])
        curve = curve.loc[:, ~curve.columns.astype(str).str.startswith("Unnamed")]
        sheets["curve"] = curve

        header_row = curve_raw[curve_raw.apply(lambda r: r.astype(str).str.contains("Completion Metric").any(), axis=1)]
        if not header_row.empty:
            start = header_row.index[0]
            sub = curve_raw.iloc[start + 1:].copy()
            metric_col = [c for c in curve_raw.columns if (curve_raw.loc[start] == "Completion Metric").get(c, False)]
            rate_col = [c for c in curve_raw.columns if (curve_raw.loc[start] == "Rate %").get(c, False)]
            if metric_col and rate_col:
                comp = sub[[metric_col[0], rate_col[0]]].dropna()
                comp.columns = ["Completion Metric", "Rate %"]
                sheets["completion"] = comp

    for sheet_name in SEGMENT_SHEETS:
        if sheet_name in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet_name, skiprows=2)
            blank_mask = df.isna().all(axis=1)
            end = blank_mask.idxmax() if blank_mask.any() else len(df)
            df = df.iloc[:end].dropna(how="all", subset=[df.columns[0]])
            cols = list(df.columns)
            cols[0] = "Segment" 
            cols = dedupe_columns(cols) 
            df.columns = cols
            sheets[sheet_name] = df

    return sheets


def dedupe_columns(cols):
    """Some sheets (Manager Analysis in particular) have a main table and a
    smaller recap table side by side that reuse a column name like
    'Completion %'. Silently dropping the second one — the old behaviour —
    quietly threw away the recap table's real values. Rename instead."""
    seen = {}
    out = []
    for c in cols:
        c = str(c)
        if c in seen:
            seen[c] += 1
            out.append(f"{c} (recap)" if seen[c] == 2 else f"{c} (recap {seen[c] - 1})")
        else:
            seen[c] = 1
            out.append(c)
    return out


def summary_lookup(summary_df, metric_substring):
    if summary_df is None:
        return None
    hit = summary_df[summary_df["Metric"].astype(str).str.contains(metric_substring, case=False, na=False)]
    return None if hit.empty else hit.iloc[0]


def bell_curve_hero(curve_df):
    """The signature visual: actual rating distribution as a filled curve
    against the target 'shape' the calibration is meant to follow."""
    df = curve_df.set_index("Rating Category").reindex(RATING_ORDER).reset_index()
    x = df["Rating Category"]
    y_max = max(df["Actual %"].max(), df["Target %"].max())

    peak_idx = df["Actual %"].idxmax()
    labels = ["" for _ in range(len(df))]
    labels[peak_idx] = f'{df["Actual %"].iloc[peak_idx]:.1f}%'
    last_idx = len(df) - 1
    if last_idx != peak_idx:
        labels[last_idx] = f'{df["Actual %"].iloc[last_idx]:.1f}%'

    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=x, y=df["Target %"], mode="lines", name="Target curve",
        line=dict(color=TEXT_MUTE, width=2, dash="dot"), fill=None,
        hovertemplate="Target: %{y:.1f}%<extra></extra>",
    ))
    fig.add_trace(go.Scatter(
        x=x, y=df["Actual %"], mode="lines+markers+text", name="Actual curve",
        line=dict(color=GOLD, width=3, shape="spline"),
        marker=dict(size=8, color=GOLD),
        fill="tozeroy", fillcolor="rgba(184,132,46,0.14)",
        text=labels,
        textposition="top center",
        textfont=dict(color=INK, size=13, family=FONT_MONO),
        cliponaxis=False,
        hovertemplate="%{x}: %{y:.1f}%<extra></extra>",
    ))
    fig.update_layout(
        height=340,
        margin=dict(l=10, r=10, t=64, b=10),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT_BODY, color=TEXT, size=12.5),
        legend=dict(orientation="h", yanchor="bottom", y=1.1, xanchor="left", x=0,
                    font=dict(color=TEXT_MUTE)),
        xaxis=dict(showgrid=False, color=TEXT_MUTE, linecolor=LINE),
        yaxis=dict(showgrid=True, gridcolor=LINE, zeroline=False, color=TEXT_MUTE,
                    title="% of employees", range=[0, y_max * 1.4]),
    )
    return fig


def curve_headline(curve_df):
    """Data-driven summary sentence: which band deviates most from target,
    and by how much — this is the number leadership actually needs to see."""
    if curve_df is None or curve_df.empty:
        return ("Actual rating distribution against the calibration target curve. "
                "A healthy bell should spread ratings across all four bands.")
    d = curve_df.set_index("Rating Category").reindex(RATING_ORDER)
    diffs = d["Actual %"] - d["Target %"]
    diffs = diffs.dropna()
    if diffs.empty:
        return "Actual rating distribution against the calibration target curve."
    top_cat = diffs.abs().idxmax()
    diff_val = diffs[top_cat]
    direction = "above" if diff_val > 0 else "below"
    return (f'"{top_cat}" sits at {d.loc[top_cat, "Actual %"]:.1f}% of employees — '
            f'{abs(diff_val):.0f} points {direction} the {d.loc[top_cat, "Target %"]:.0f}% target.')

def build_findings_and_recommendations(curve_df, summary_df, manager_df):
    """Derive plain-language findings + recommendations from the loaded data.
    Returns a list of (finding, recommendation) tuples."""
    items = []
    if curve_df is not None and not curve_df.empty:
        d = curve_df.set_index("Rating Category").reindex(RATING_ORDER)
        diffs = (d["Actual %"] - d["Target %"]).dropna()
        if not diffs.empty:
            top_cat = diffs.abs().idxmax()
            diff_val = diffs[top_cat]
            if abs(diff_val) >= 5:
                direction = "over-represented" if diff_val > 0 else "under-represented"
                items.append((
                    f'"{top_cat}" is {direction} — {d.loc[top_cat, "Actual %"]:.1f}% of employees '
                    f'vs a {d.loc[top_cat, "Target %"]:.0f}% target ({abs(diff_val):.0f}-point gap).',
                    f'Review calibration guidance for the "{top_cat}" band with managers before '
                    f'ratings are finalized, to pull the distribution back toward target.'
                ))

    if summary_df is not None and "Metric" in summary_df.columns:
        for label, keyword in [("Self-review", "self-review completion"), ("Manager review", "Manager review completion")]:
            row = summary_lookup(summary_df, keyword)
            if row is not None:
                pct = parse_pct(row["Actual"])
                if pct is not None and pct < 99.5:
                    items.append((
                        f'{label} completion is at {pct:.1f}%, below the 100% target.',
                        f'Follow up directly with outstanding {label.lower()}s — '
                        f'incomplete reviews distort the calibration curve.'
                    ))
    if manager_df is not None and "Calibration Flag" in manager_df.columns and "Manager" in manager_df.columns:
        recap = manager_df.dropna(subset=["Manager", "Calibration Flag"])
        flagged = recap[recap["Calibration Flag"].str.lower() != "100% middle curve"]
        if not flagged.empty:
            names = ", ".join(flagged["Manager"].astype(str).head(5))
            more = f" (+{len(flagged) - 5} more)" if len(flagged) > 5 else ""
            items.append((
                f'{len(flagged)} manager(s) fall outside the expected middle curve: {names}{more}.',
                'Schedule 1:1 calibration check-ins with these managers to confirm ratings '
                'reflect genuine performance rather than rating tendency.'
            ))

    if not items:
        items.append((
            "No significant deviations found — ratings, completion, and manager "
            "distributions all sit within expected ranges.",
            "No corrective action needed this cycle; continue monitoring at the next checkpoint."
        ))

    return items


def render_findings_panel(items):
    for finding, rec in items:
        st.markdown(
            f'<div class="chip chip-watch">'
            f'<div class="chip-title">Finding</div><div>{finding}</div>'
            f'<div class="chip-title" style="margin-top:0.5rem;">Recommendation</div><div>{rec}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )


def segment_stacked_chart(df):
    if df is None or df.empty:
        return None
    d = df.dropna(subset=["Segment"]) if "Segment" in df.columns else df.copy()
    if d.empty:
        return None
    fig = go.Figure()
    for count_col, pct_col, label in RATING_COLS:
        if pct_col not in d.columns:
            continue
        fig.add_bar(name=label, x=d["Segment"], y=d[pct_col], marker_color=RATING_COLORS[label])
    fig.update_layout(barmode="stack", yaxis_title="% of reviewed employees", xaxis_tickangle=-25)
    return style_fig(fig, height=380)


def completion_risk_color(pct):
    if pct >= 99.5:
        return "#2E7D5B"
    if pct >= 70:
        return "#C98A2C"
    return "#B23A2E"


def manager_completion_chart(d):
    """Horizontal bars, sorted worst-first, color-coded by completion risk.
    Rotated vertical labels stop being legible past ~10 categories — this
    scales to 60+ managers and stays readable."""
    if d is None or d.empty or "Completion %" not in d.columns:
        return None
    dd = d.sort_values("Completion %", ascending=True)
    colors = dd["Completion %"].map(completion_risk_color)
    fig = go.Figure()
    fig.add_bar(
        y=dd["Segment"], x=dd["Completion %"], orientation="h",
        marker_color=colors,
        text=dd["Completion %"].map(lambda v: f"{v:.0f}%"), textposition="outside",
    )
    fig.add_vline(x=100, line_dash="dot", line_color=GOLD)
    height = max(360, 24 * len(dd))
    fig.update_layout(
        height=height,
        xaxis_title="Completion %",
        margin=dict(l=10, r=30, t=10, b=10),
        font=dict(family=FONT_BODY, color=TEXT, size=12),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        showlegend=False,
    )
    fig.update_xaxes(showgrid=True, gridcolor=LINE, range=[0, 112])
    fig.update_yaxes(showgrid=False, automargin=True)
    return fig


def completion_chart(df):
    if df is None or df.empty or "Completion %" not in df.columns:
        return None
    d = df.dropna(subset=["Segment"]) if "Segment" in df.columns else df.copy()
    fig = go.Figure()
    fig.add_bar(
        x=d["Segment"], y=d["Completion %"], marker_color=INK_2,
        text=d["Completion %"].map(lambda v: f"{v:.0f}%"), textposition="outside",
    )
    fig.add_hline(y=100, line_dash="dot", line_color=GOLD)
    fig.update_layout(yaxis_title="Completion %", xaxis_tickangle=-25)
    return style_fig(fig, height=380, legend=False)


# ---------------------------------------------------------------------------
# Risk intelligence chips (Calibration Summary -> readable flags)
# ---------------------------------------------------------------------------
RISK_KEYWORDS_HIGH = ["significant", "well below", "well above", "heavily"]
RISK_KEYWORDS_WATCH = ["below", "above", "flag"]


def classify_intel(text):
    t = str(text).lower()
    if any(k in t for k in RISK_KEYWORDS_HIGH):
        return "risk"
    if any(k in t for k in RISK_KEYWORDS_WATCH):
        return "watch"
    return "ok"


def render_intel_chips(summary_df):
    if summary_df is None:
        return
    intel_col = next((c for c in summary_df.columns if "Intelligence" in str(c)), None)
    if intel_col is None:
        return
    rows = summary_df.dropna(subset=["Metric", intel_col])
    rows = rows[rows["Metric"].astype(str).isin(RATING_ORDER + ["Employee self-review completion", "Manager review completion"])]
    for _, r in rows.iterrows():
        metric = str(r["Metric"]).strip()
        note = str(r[intel_col]).strip()
        cls = classify_intel(note)
        css = {"risk": "chip-risk", "watch": "chip-watch", "ok": "chip-ok"}[cls]
        icon = {"risk": "▲", "watch": "●", "ok": "✓"}[cls]
        chip_html = f'<div class="chip {css}"><div class="chip-title">{icon} {metric}</div><div>{note}</div></div>'
        st.markdown(chip_html, unsafe_allow_html=True)


def badge_for_flag(flag_text):
    t = str(flag_text).lower()
    if "top-end" in t or "top end" in t:
        return f'<span class="badge badge-top">{flag_text}</span>'
    if "risk" in t or "low" in t or "bottom" in t:
        return f'<span class="badge badge-low">{flag_text}</span>'
    return f'<span class="badge badge-mid">{flag_text}</span>'


def parse_pct(value):
    """Pull a float percentage out of strings like '200/208 (96.2%)'."""
    m = re.search(r"([\d.]+)\s*%", str(value))
    return float(m.group(1)) if m else None


def strip_pct_brackets(value):
    """'200/208 (96.2%)' -> '200/208 96.2%' — keeps it on one line without
    the parentheses, instead of wrapping to a second line inside the card."""
    return re.sub(r"\s*\(([\d.]+%)\)", r" \1", str(value))


# ---------------------------------------------------------------------------
# App shell
# ---------------------------------------------------------------------------
inject_theme()

with st.sidebar:
    render_logo()
    st.markdown('<div class="sb-title">Mid-Year Calibration</div>', unsafe_allow_html=True)

    uploaded = st.file_uploader("Upload workbook (.xlsm / .xlsx)", type=["xlsm", "xlsx"])
    st.markdown("<hr/>", unsafe_allow_html=True)
    st.markdown('<div class="sb-eyebrow sb-nav-label">Navigate</div>', unsafe_allow_html=True)

    page = st.radio(
        "Section",
        ["Executive Summary", "Gender", "Level", "Department", "Manager", "Raw Data", "Findings & Recommendations"],
        label_visibility="collapsed",
    )

if uploaded is not None:
    file_bytes = uploaded.read()
    source_label = uploaded.name
elif os.path.exists(DEFAULT_FILE):
    with open(DEFAULT_FILE, "rb") as f:
        file_bytes = f.read()
    source_label = "sample_data.xlsm (bundled)"
else:
    st.sidebar.warning("Upload a workbook to get started.")
    st.stop()

st.sidebar.caption(f"Loaded: {source_label}")

with st.spinner("Reading workbook..."):
    data = load_workbook(file_bytes)

raw = data.get("raw")
summary = data.get("summary")
curve = data.get("curve")
completion = data.get("completion")
manager_df_full = data.get("Manager Analysis")


if page == "Executive Summary":
    pop_row = summary_lookup(summary, "Total Rwanda")
    self_row = summary_lookup(summary, "self-review completion")
    mgr_row = summary_lookup(summary, "Manager review completion")
    avg_mgr_row = summary_lookup(summary, "Average completed manager")
    avg_self_row = summary_lookup(summary, "Average completed self")

    headline_sub = curve_headline(curve)
    hero_html = (
        '<div class="hero"><div class="hero-eyebrow">H1 2026 · Performance Calibration</div>'
        '<div class="hero-title">Where Rwanda\'s ratings actually landed</div>'
        f'<div class="hero-sub">{headline_sub}</div></div>'
    )
    st.markdown(hero_html, unsafe_allow_html=True)

    st.write("")
    cols = st.columns(5)
    with cols[0]:
        kpi_card("Population", str(pop_row["Actual"]) if pop_row is not None else "—")
    with cols[1]:
        val = self_row["Actual"] if self_row is not None else "—"
        pct = parse_pct(val)
        kpi_card("Self-review completion", strip_pct_brackets(val), target="100%",
                  flag=None if pct is None else ("ok" if pct >= 99.5 else "risk"))
    with cols[2]:
        val = mgr_row["Actual"] if mgr_row is not None else "—"
        pct = parse_pct(val)
        kpi_card("Manager review completion", strip_pct_brackets(val), target="100%",
                  flag=None if pct is None else ("ok" if pct >= 99.5 else "risk"))
    with cols[3]:
        kpi_card("Avg manager rating", avg_mgr_row["Actual"] if avg_mgr_row is not None else "—")
    with cols[4]:
        kpi_card("Avg self rating", avg_self_row["Actual"] if avg_self_row is not None else "—")

    st.write("")
    if curve is not None and not curve.empty:
        with st.container(border=True):
            panel_title("Rating distribution")
            st.plotly_chart(bell_curve_hero(curve), use_container_width=True, config={"displayModeBar": False})

    st.write("")
    left, right = st.columns([1.4, 1])
    with left:
        with st.container(border=True):
            panel_title("Calibration intelligence")
            render_intel_chips(summary)
    with right:
        with st.container(border=True):
            panel_title("Review completion")
            if completion is not None and not completion.empty:
                for _, row in completion.iterrows():
                    st.metric(str(row["Completion Metric"]), f"{row['Rate %']:.1f}%")
            else:
                st.caption("No completion-rate table found.")

    if curve is not None and not curve.empty:
        with st.container(border=True):
            panel_title("Rating distribution — detail")
            st.dataframe(curve, use_container_width=True, hide_index=True)


elif page in ("Gender", "Level", "Department"):
    sheet_name = f"{page} Analysis"
    df = data.get(sheet_name)
    page_header("Segment analysis", f"{page} breakdown")

    if df is None or df.empty:
        st.info(f"No '{sheet_name}' data found in this workbook.")
    else:
        d = df.dropna(subset=["Segment"]) if "Segment" in df.columns else df.copy()
        cols = st.columns(3)
        with cols[0]:
            kpi_card("Segments", str(len(d)))
        with cols[1]:
            avg_completion = d["Completion %"].mean() if "Completion %" in d.columns else None
            kpi_card("Avg completion", f"{avg_completion:.0f}%" if avg_completion is not None else "—")
        with cols[2]:
            avg_rating = d["Avg Manager Rating"].mean() if "Avg Manager Rating" in d.columns else None
            kpi_card("Avg manager rating", f"{avg_rating:.2f}" if avg_rating is not None else "—")

        st.write("")
        c1, c2 = st.columns(2)
        with c1:
            with st.container(border=True):
                panel_title(f"Rating mix by {page.lower()}")
                fig = segment_stacked_chart(df)
                if fig:
                    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
                else:
                    st.caption("No rating-mix data found.")
        with c2:
            with st.container(border=True):
                panel_title(f"Review completion by {page.lower()}")
                fig = completion_chart(df)
                if fig:
                    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
                else:
                    st.caption("No completion data found.")

        with st.container(border=True):
            panel_title("Full breakdown")
            st.dataframe(d, use_container_width=True, hide_index=True)

# ---------------------------------------------------------------------------
# Manager page
# ---------------------------------------------------------------------------
elif page == "Manager":
    df = data.get("Manager Analysis")
    page_header("Segment analysis", "Manager breakdown")

    if df is None or df.empty:
        st.info("No 'Manager Analysis' data found in this workbook.")
    else:
        d = df.dropna(subset=["Segment"]) if "Segment" in df.columns else df.copy()

        # The sheet's recap table (Manager / Team Size / Completion %.1 /
        # Evidence / Calibration Flag) only exists for managers with enough
        # completed reviews to calibrate — that's the curated, "worth a
        # human's attention" subset, separate from the full manager list.
        has_recap = "Calibration Flag" in df.columns and "Manager" in df.columns
        recap = pd.DataFrame()
        if has_recap:
            recap_cols = ["Manager", "Team Size", "Calibration Flag", "Evidence"]
            if "Completion %.1" in df.columns:
                recap_cols.insert(2, "Completion %.1")
            recap = df.dropna(subset=["Manager", "Calibration Flag"])[recap_cols].copy()
            if "Completion %.1" in recap.columns:
                recap = recap.rename(columns={"Completion %.1": "Completion %"})

        cols = st.columns(3)
        with cols[0]:
            kpi_card("Managers with a team", str(len(d)))
        with cols[1]:
            avg_completion = d["Completion %"].mean() if "Completion %" in d.columns else None
            kpi_card("Avg team completion", f"{avg_completion:.0f}%" if avg_completion is not None else "—")
        with cols[2]:
            n_flagged = int((recap["Calibration Flag"].str.lower() != "100% middle curve").sum()) if not recap.empty else 0
            kpi_card("Flagged for review", str(n_flagged), flag="risk" if n_flagged else "ok")

        st.write("")
        if not recap.empty:
            notable = recap[recap["Calibration Flag"].str.lower() != "100% middle curve"]
            with st.container(border=True):
                panel_title("Managers worth a closer look")
                if notable.empty:
                    st.caption("No managers were flagged outside the expected middle curve.")
                else:
                    for _, r in notable.iterrows():
                        badge = badge_for_flag(r["Calibration Flag"])
                        team = f"team of {int(r['Team Size'])}" if pd.notna(r.get("Team Size")) else "team size n/a"
                        row_html = (
                            f'<div style="display:flex; justify-content:space-between; align-items:center; '
                            f'padding:0.5rem 0; border-bottom:1px solid {LINE};">'
                            f'<div><strong>{r["Manager"]}</strong> '
                            f'<span style="color:{TEXT_MUTE};">· {team} · {r.get("Evidence", "")}</span></div>'
                            f'<div>{badge}</div></div>'
                        )
                        st.markdown(row_html, unsafe_allow_html=True)

        st.write("")
        search = st.text_input("Search manager", placeholder="Type a manager name…")
        d_search = d[d["Segment"].str.contains(search, case=False, na=False)] if search else d

        with st.container(border=True):
            panel_title(f"Completion % by manager ({len(d_search)} shown)")
            fig = manager_completion_chart(d_search)
            if fig:
                st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
            else:
                st.caption("No completion data found.")

        with st.expander("Full manager breakdown (table)"):
            st.dataframe(d_search, use_container_width=True, hide_index=True)


elif page == "Findings & Recommendations":
    page_header("Analysis", "Findings & Recommendations")

    with st.container(border=True):
        findings_items = build_findings_and_recommendations(curve, summary, manager_df_full)
        render_findings_panel(findings_items)
        
elif page == "Raw Data":
    page_header("Source data", "Employee-level records")

    if raw is None:
        st.info("No raw staff data sheet found in this workbook.")
    else:
        with st.container(border=True):
            panel_title("Filters")
            f1, f2, f3 = st.columns(3)
            with f1:
                depts = sorted(raw["Department"].dropna().unique()) if "Department" in raw.columns else []
                dept_sel = st.multiselect("Department", depts)
            with f2:
                levels = sorted(raw["Level"].dropna().unique()) if "Level" in raw.columns else []
                level_sel = st.multiselect("Level", levels)
            with f3:
                genders = sorted(raw["Gender"].dropna().unique()) if "Gender" in raw.columns else []
                gender_sel = st.multiselect("Gender", genders)

        filtered = raw.copy()
        if dept_sel:
            filtered = filtered[filtered["Department"].isin(dept_sel)]
        if level_sel:
            filtered = filtered[filtered["Level"].isin(level_sel)]
        if gender_sel:
            filtered = filtered[filtered["Gender"].isin(gender_sel)]

        st.caption(f"{len(filtered)} of {len(raw)} employees shown")
        st.dataframe(filtered, use_container_width=True, hide_index=True, height=500)

        csv = filtered.to_csv(index=False).encode("utf-8")
        st.download_button(
            "Download filtered data as CSV",
            data=csv,
            file_name="filtered_calibration_data.csv",
            mime="text/csv",
        )
