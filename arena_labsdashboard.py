"""
ARENA | AI Labs Booking Intelligence
------------------------------------
Professional booking analytics dashboard (EY-inspired palette, dark + light mode).

Run:  python -m streamlit run arena_labsdashboard.py
Needs: streamlit>=1.40, pandas>=2.0, plotly>=5.18, openpyxl
"""
from __future__ import annotations

import io
import re
from datetime import date, datetime, timedelta
from html import escape

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

st.set_page_config(
    page_title="Arena | AI Labs Intelligence",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
    menu_items={"Get Help": None, "Report a bug": None, "About": "Arena AI Labs booking analytics"},
)

# =============================================================================
# Palette & themes
# =============================================================================
YELLOW = "#FFE600"
CHARCOAL = "#2E2E38"
EY = {
    "yellow": YELLOW, "charcoal": CHARCOAL, "grey": "#747480", "silver": "#C4C4CD",
    "blue": "#188CE5", "teal": "#27ACAA", "green": "#2DB757", "purple": "#9C82D4",
    "orange": "#FF9831", "red": "#FF4136", "pink": "#E7215E",
}
THEMES = {
    "dark": dict(
        bg="#14141B", surface="#1E1E27", surface2="#272732", border="#34343F", text="#F6F6FA",
        muted="#A3A3B2", grid="#2B2B36", good="#2DB757", bad="#FF5A4F", accent=YELLOW,
        bar=YELLOW, heat=["#272732", "#6E6A2E", YELLOW],
        series=[YELLOW, "#188CE5", "#27ACAA", "#9C82D4", "#FF9831", "#2DB757", "#E7215E", "#C4C4CD"],
    ),
    "light": dict(
        bg="#F3F3F6", surface="#FFFFFF", surface2="#F7F7FA", border="#E2E2E9", text=CHARCOAL,
        muted="#6B6B78", grid="#ECECF1", good="#168736", bad="#D92D20", accent=CHARCOAL,
        bar=CHARCOAL, heat=["#FAFAFC", "#FFF27A", "#E0C800"],
        series=[CHARCOAL, YELLOW, "#188CE5", "#27ACAA", "#9C82D4", "#FF9831", "#2DB757", "#E7215E"],
    ),
}
OUTCOME_COLORS = {"Not cancelled": "#188CE5", "Cancelled": "#FF4136"}
FONT = "Inter, 'Segoe UI', system-ui, -apple-system, Roboto, Arial, sans-serif"

# =============================================================================
# Appearance: drive BOTH our CSS and Streamlit's native theme (widgets, tables)
# =============================================================================
if "mode" not in st.session_state:
    try:
        st.session_state.mode = "Light" if st.context.theme.type == "light" else "Dark"
    except Exception:
        st.session_state.mode = "Dark"

with st.sidebar:
    st.markdown('<div class="sb-brand"><div class="mark"></div><div><div class="name">ARENA</div>'
                '<div class="tag">AI LABS INTELLIGENCE</div></div></div>', unsafe_allow_html=True)
    st.markdown('<div class="sb-title">Appearance</div>', unsafe_allow_html=True)
    if hasattr(st, "segmented_control"):
        picked = st.segmented_control(
            "Appearance", ["Light", "Dark"], default=st.session_state.mode,
            format_func=lambda m: ("☀️  " if m == "Light" else "🌙  ") + m,
            label_visibility="collapsed", key="mode_picker",
        )
    else:
        picked = st.radio("Appearance", ["Light", "Dark"], horizontal=True,
                          index=["Light", "Dark"].index(st.session_state.mode),
                          label_visibility="collapsed")
    if picked:  # segmented_control returns None when the active pill is clicked again
        st.session_state.mode = picked

MODE = st.session_state.mode.lower()
DARK = MODE == "dark"
T = THEMES[MODE]


def sync_native_theme() -> None:
    """Point Streamlit's own theme at our palette so widgets and grids match.

    Note: Streamlit's theme config is process-wide, so this suits a personal / local dashboard.
    """
    try:
        from streamlit import config as _config
    except Exception:
        return
    wanted = {
        "theme.base": MODE,
        "theme.primaryColor": YELLOW if DARK else CHARCOAL,
        "theme.backgroundColor": T["bg"],
        "theme.secondaryBackgroundColor": T["surface2"],
        "theme.textColor": T["text"],
        "theme.borderColor": T["border"],
        "theme.dataframeHeaderBackgroundColor": T["surface2"],
        "theme.baseRadius": "0.6rem",
        "theme.showSidebarBorder": True,
    }
    changed = False
    for key, value in wanted.items():
        try:
            if _config.get_option(key) != value:
                _config.set_option(key, value)
                changed = True
        except Exception:
            pass  # option not available in this Streamlit version
    if changed:
        st.rerun()


sync_native_theme()


def inject_css() -> None:
    chip_text = CHARCOAL
    st.markdown(f"""
<style>
:root {{
  --bg:{T['bg']}; --surface:{T['surface']}; --surface2:{T['surface2']}; --border:{T['border']};
  --text:{T['text']}; --muted:{T['muted']}; --good:{T['good']}; --bad:{T['bad']}; --y:{YELLOW};
}}
html, body, .stApp, .stApp :is(p,span,div,label,input,textarea,button,h1,h2,h3,h4,h5,h6,li,td,th,a):not([data-testid="stIconMaterial"]):not([class*="material-symbols"]):not([class*="material-icons"]) {{ font-family:{FONT}; }}
.stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"] {{ background:var(--bg) !important; color:var(--text); }}
[data-testid="stSidebar"], [data-testid="stSidebarContent"] {{ background:var(--surface) !important; }}
[data-testid="stSidebar"] {{ border-right:1px solid var(--border); }}
.block-container {{ padding-top:1.4rem; padding-bottom:3rem; max-width:1600px; }}
[data-testid="stAppDeployButton"], [data-testid="stMainMenu"], #MainMenu, [data-testid="stDecoration"],
[data-testid="stStatusWidget"], footer {{ display:none !important; }}
h1, h2, h3, h4 {{ color:var(--text); letter-spacing:-.01em; }}
[data-testid="stCaptionContainer"] p {{ color:var(--muted) !important; }}

/* sidebar */
.sb-brand {{ display:flex; align-items:center; gap:10px; padding:2px 0 14px; border-bottom:1px solid var(--border); margin-bottom:10px; }}
.sb-brand .mark {{ width:30px; height:30px; background:var(--y); clip-path:polygon(0 30%,100% 0,100% 100%,0 100%); }}
.sb-brand .name {{ font-weight:800; font-size:1.15rem; letter-spacing:.08em; color:var(--text); }}
.sb-brand .tag {{ font-size:.72rem; color:var(--muted); letter-spacing:.04em; }}
.sb-title {{ font-size:.70rem; font-weight:700; letter-spacing:.12em; text-transform:uppercase; color:var(--muted); margin:14px 0 6px; }}

/* hero */
.hero {{ box-sizing:border-box; padding-top:26px !important; position:relative; overflow:hidden; display:flex; justify-content:space-between; align-items:flex-end; gap:20px; flex-wrap:wrap;
  padding:24px 28px; border-radius:16px; margin-bottom:18px; background:{CHARCOAL}; color:#fff; }}
.hero:before {{ content:""; position:absolute; right:-60px; top:-70px; width:300px; height:220px; background:var(--y); opacity:.95;
  clip-path:polygon(35% 0,100% 0,100% 100%,0 62%); }}
.hero .eyebrow {{ font-size:.72rem; font-weight:700; letter-spacing:.16em; text-transform:uppercase; color:var(--y); }}
.hero h1 {{ color:#fff !important; margin:6px 0 4px; font-size:1.9rem; font-weight:750; padding:0; }}
.hero p {{ color:#C4C4CD; margin:0; font-size:.92rem; }}
.hero .meta {{ position:relative; z-index:1; display:flex; gap:8px; flex-wrap:wrap; margin-right:min(240px,18vw); }}
.pill {{ background:rgba(255,255,255,.08); border:1px solid rgba(255,255,255,.16); color:#F6F6FA; border-radius:999px; padding:5px 12px; font-size:.78rem; white-space:nowrap; }}
.pill b {{ color:var(--y); font-weight:700; }}

/* KPI cards */
.kpi-grid {{ display:grid; grid-template-columns:repeat(6,minmax(0,1fr)); gap:14px; margin:4px 0 18px; }}
@media (max-width:1300px) {{ .kpi-grid {{ grid-template-columns:repeat(3,minmax(0,1fr)); }} }}
@media (max-width:700px) {{ .kpi-grid {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} }}
.kpi {{ position:relative; background:var(--surface); border:1px solid var(--border); border-radius:14px; padding:16px 16px 10px; overflow:hidden;
  box-shadow:0 1px 2px rgba(0,0,0,{.35 if DARK else .04}); transition:transform .15s ease, box-shadow .15s ease; }}
.kpi:hover {{ transform:translateY(-2px); box-shadow:0 8px 22px rgba(0,0,0,{.45 if DARK else .08}); }}
.kpi:before {{ content:""; position:absolute; left:0; top:0; height:3px; width:100%; background:var(--y); }}
.kpi .lbl {{ white-space:nowrap; overflow:hidden; text-overflow:ellipsis; font-size:.72rem; font-weight:650; color:var(--muted); letter-spacing:.06em; text-transform:uppercase; }}
.kpi .val {{ font-size:1.75rem; font-weight:760; color:var(--text); margin:6px 0 4px; font-variant-numeric:tabular-nums; line-height:1.1; }}
.kpi .foot {{ display:flex; align-items:center; gap:6px; font-size:.74rem; color:var(--muted); min-height:20px; white-space:nowrap; overflow:hidden; }}
.delta {{ white-space:nowrap; flex:0 0 auto; font-weight:700; padding:1px 7px; border-radius:999px; font-size:.74rem; }}
.delta.good {{ color:var(--good); background:color-mix(in srgb, var(--good) 14%, transparent); }}
.delta.bad {{ color:var(--bad); background:color-mix(in srgb, var(--bad) 14%, transparent); }}
.delta.flat {{ color:var(--muted); background:var(--surface2); }}
.kpi svg {{ display:block; width:100%; height:34px; margin-top:6px; }}

/* section headings & cards */
.sec {{ margin:6px 0 10px; }}
.sec h3 {{ font-size:1.02rem; font-weight:700; margin:0; padding:0; color:var(--text); }}
.sec p {{ font-size:.8rem; color:var(--muted); margin:2px 0 0; }}
[class*="st-key-card"] {{ background:var(--surface) !important; border:1px solid var(--border) !important; border-radius:14px !important;
  padding:16px 16px 8px !important; box-shadow:0 1px 2px rgba(0,0,0,{.3 if DARK else .04}); }}
.insights {{ list-style:none; padding:0; margin:0; }}
.insights li {{ display:flex; gap:10px; padding:10px 0; border-bottom:1px dashed var(--border); font-size:.88rem; color:var(--text); line-height:1.45; }}
.insights li:last-child {{ border-bottom:none; }}
.insights .dot {{ flex:0 0 8px; height:8px; margin-top:7px; border-radius:2px; background:var(--y); }}
.insights b {{ font-weight:700; }}
.stat-row {{ display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:12px; margin-bottom:14px; }}
.stat {{ background:var(--surface); border:1px solid var(--border); border-radius:12px; padding:12px 14px; }}
.stat .l {{ font-size:.72rem; color:var(--muted); text-transform:uppercase; letter-spacing:.06em; font-weight:650; }}
.stat .v {{ font-size:1.3rem; font-weight:750; color:var(--text); margin-top:4px; }}

/* tabs */
.stTabs [role="tablist"] {{ gap:4px; background:var(--surface); border:1px solid var(--border); padding:5px; border-radius:12px;
  overflow-x:auto; box-shadow:0 1px 2px rgba(0,0,0,{.3 if DARK else .04}); }}
.stTabs [role="tab"] {{ height:38px; padding:0 18px; border-radius:9px; background:transparent; display:flex; align-items:center;
  border:none !important; transition:background .15s ease; cursor:pointer; }}
.stTabs [role="tab"] p {{ color:var(--muted) !important; font-weight:600; font-size:.86rem; margin:0; background:none !important; }}
.stTabs [role="tab"]:hover {{ background:var(--surface2); }}
.stTabs [role="tab"]:hover p {{ color:var(--text) !important; }}
.stTabs [role="tab"][aria-selected="true"] {{ background:var(--y) !important; }}
.stTabs [role="tab"][aria-selected="true"] p {{ color:{CHARCOAL} !important; }}
.stTabs .react-aria-SelectionIndicator, .stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display:none !important; }}
.stTabs [role="tabpanel"] {{ padding-top:16px; }}

/* widgets */
[data-baseweb="tag"] {{ background:var(--y) !important; }}
[data-baseweb="tag"] span, [data-baseweb="tag"] svg {{ color:{chip_text} !important; fill:{chip_text} !important; }}
button[kind="primary"], [data-testid="stBaseButton-primary"] {{ background:var(--y) !important; border-color:var(--y) !important; color:{CHARCOAL} !important; font-weight:700; }}
button[kind="primary"] p, [data-testid="stBaseButton-primary"] p {{ color:{CHARCOAL} !important; }}
[data-testid="stDataFrame"] {{ border:1px solid var(--border); border-radius:12px; overflow:hidden; }}
[data-testid="stFileUploaderDropzone"] {{ background:var(--surface2); border:1px dashed var(--border); }}
.empty {{ text-align:center; padding:70px 20px; background:var(--surface); border:1px dashed var(--border); border-radius:16px; }}
.empty h2 {{ margin:10px 0 6px; }} .empty p {{ color:var(--muted); max-width:560px; margin:0 auto; }}
.foot-note {{ color:var(--muted); font-size:.74rem; margin-top:26px; padding-top:12px; border-top:1px solid var(--border); }}
</style>""", unsafe_allow_html=True)


inject_css()

# =============================================================================
# Small UI helpers
# =============================================================================
_VER = tuple(int(x) for x in re.findall(r"\d+", st.__version__)[:2])
WIDE = {"width": "stretch"} if _VER >= (1, 50) else {"use_container_width": True}


def card(key: str):
    try:
        return st.container(border=True, key=f"card_{key}")
    except TypeError:
        return st.container(border=True)


def section(title: str, sub: str = "") -> None:
    st.markdown(f'<div class="sec"><h3>{escape(title)}</h3>{f"<p>{escape(sub)}</p>" if sub else ""}</div>',
                unsafe_allow_html=True)


def fmt_int(x) -> str:
    return "—" if x is None or pd.isna(x) else f"{x:,.0f}"


def fmt_num(x, d=1) -> str:
    return "—" if x is None or pd.isna(x) else f"{x:,.{d}f}"


def fmt_pct(x, d=1) -> str:
    return "—" if x is None or pd.isna(x) else f"{x:.{d}%}"


def style_fig(fig: go.Figure, height: int = 360, legend: bool = True, top: int | None = None) -> go.Figure:
    axis = dict(gridcolor=T["grid"], linecolor=T["border"], zerolinecolor=T["grid"],
                tickfont=dict(color=T["muted"], size=11), title_font=dict(color=T["muted"], size=11))
    fig.update_layout(
        template="plotly_dark" if DARK else "plotly_white",
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT, color=T["text"], size=12), colorway=T["series"],
        height=height, margin=dict(l=6, r=6, t=top if top is not None else (34 if legend else 12), b=6),
        showlegend=legend,
        legend=dict(orientation="h", yanchor="bottom", y=1.0, x=0, title_text="", font=dict(color=T["muted"])),
        hoverlabel=dict(bgcolor=T["surface"], bordercolor=T["border"], font=dict(color=T["text"], family=FONT)),
        bargap=0.28, coloraxis_colorbar=dict(tickfont=dict(color=T["muted"]), outlinewidth=0, thickness=10),
    )
    fig.update_xaxes(**axis)
    fig.update_yaxes(**axis)
    y2 = fig.to_plotly_json()["layout"].get("yaxis2") or {}
    if y2.get("overlaying"):
        fig.update_layout(yaxis2=dict(tickfont=dict(color=T["muted"], size=11), zeroline=False, rangemode="tozero"))
        if not y2.get("tickformat"):
            fig.update_layout(yaxis2=dict(tickformat=",.0f"))
    return fig


def pad_x(fig: go.Figure, values, both: bool = False) -> None:
    """Leave room for outside bar labels on horizontal bars."""
    v = pd.Series(values, dtype=float).dropna()
    if v.empty:
        return
    hi, lo = max(v.max(), 0), min(v.min(), 0)
    span = (hi - lo) or 1
    fig.update_xaxes(range=[lo - (span * .16 if both or lo < 0 else 0), hi + span * .16])


def show(fig: go.Figure, key: str, height: int = 360, legend: bool = True, top: int | None = None) -> None:
    style_fig(fig, height, legend, top)
    st.plotly_chart(fig, key=key, **WIDE, config={
        "displaylogo": False, "modeBarButtonsToRemove": ["lasso2d", "select2d", "autoScale2d"],
        "toImageButtonOptions": {"format": "png", "scale": 2, "filename": f"arena_{key}"}})


def table(df: pd.DataFrame, height: int | None = None, **cfg) -> None:
    kw = dict(hide_index=True, column_config=cfg or None, **WIDE)
    if height:
        kw["height"] = height
    st.dataframe(df, **kw)


def sparkline(values, color: str) -> str:
    v = [float(x) for x in values if pd.notna(x)]
    if len(v) < 2:
        return '<svg viewBox="0 0 100 30"></svg>'
    lo, hi = min(v), max(v)
    rng = (hi - lo) or 1
    pts = [(i * 100 / (len(v) - 1), 27 - (x - lo) / rng * 24) for i, x in enumerate(v)]
    line = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
    area = f"0,30 {line} 100,30"
    lx, ly = pts[-1]
    return (f'<svg viewBox="0 0 100 30" preserveAspectRatio="none">'
            f'<polygon points="{area}" fill="{color}" opacity=".13"/>'
            f'<polyline points="{line}" fill="none" stroke="{color}" stroke-width="1.8" vector-effect="non-scaling-stroke" '
            f'stroke-linejoin="round" stroke-linecap="round"/>'
            f'<circle cx="{lx:.1f}" cy="{ly:.1f}" r="1.8" fill="{color}"/></svg>')


# =============================================================================
# Data loading
# =============================================================================
CANON = {
    "Reference": ["reference", "booking reference", "booking ref", "booking id"],
    "Status": ["status", "booking status"],
    "Booking date": ["booking date", "session date", "date"],
    "Start": ["start", "start time"],
    "End": ["end", "end time"],
    "Duration (minutes)": ["duration (minutes)", "duration", "duration (mins)"],
    "Location": ["location", "lab", "venue"],
    "Service line": ["service line"],
    "Sub service line": ["sub service line", "sub-service line"],
    "Booked by": ["booked by", "requester"],
    "Cancelled at": ["cancelled at", "canceled at"],
    "Created at": ["created at", "created on"],
}
DATE_COLS = ["Booking date", "Start", "End", "Created at", "Cancelled at"]
REQUIRED = ["Status", "Booking date", "Location", "Service line"]


@st.cache_data(show_spinner="Reading booking export…")
def load(raw: bytes, name: str, sheet: str) -> pd.DataFrame:
    if name.lower().endswith(".csv"):
        try:
            df = pd.read_csv(io.BytesIO(raw), dtype=str, encoding="utf-8-sig")
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(raw), dtype=str, encoding="cp1252")
    else:
        df = pd.read_excel(io.BytesIO(raw), sheet_name=sheet, dtype=str, engine="openpyxl")
    df = df.dropna(how="all").copy()
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]
    cols = {c.lower(): c for c in df.columns}
    rename = {}
    for canonical, aliases in CANON.items():
        if canonical not in df:
            for alias in aliases:
                if alias in cols and cols[alias] not in rename:
                    rename[cols[alias]] = canonical
                    break
    df = df.rename(columns=rename)
    missing = [c for c in REQUIRED if c not in df]
    if missing:
        raise ValueError("Required columns missing: " + ", ".join(missing) +
                         f". Found: {', '.join(map(str, df.columns))}")
    if "Reference" not in df:
        df["Reference"] = [f"ROW-{i + 1}" for i in range(len(df))]
    for col in df.columns:
        if col not in DATE_COLS:
            df[col] = df[col].astype("string").str.strip().replace({"": pd.NA, "nan": pd.NA})
    for col in DATE_COLS:
        if col in df:
            df[col] = pd.to_datetime(df[col], errors="coerce", dayfirst=True, format="mixed")
            if getattr(df[col].dt, "tz", None) is not None:
                df[col] = df[col].dt.tz_localize(None)
    for col in ["Status", "Location", "Service line"]:
        df[col] = df[col].fillna("Unspecified")
    df["Cancelled"] = df["Status"].str.contains("cancel", case=False, na=False)
    if "Cancelled at" in df:
        df["Cancelled"] |= df["Cancelled at"].notna()
    df["Cancelled"] = df["Cancelled"].astype(bool)
    df["Outcome"] = np.where(df["Cancelled"], "Cancelled", "Not cancelled")
    df["Month"] = df["Booking date"].dt.strftime("%Y-%m").fillna("Unknown")
    dur = df["Duration (minutes)"] if "Duration (minutes)" in df else pd.Series(pd.NA, index=df.index)
    df["Hours"] = pd.to_numeric(dur, errors="coerce") / 60
    if "Start" in df and "End" in df:
        elapsed = (df["End"] - df["Start"]).dt.total_seconds() / 3600
        df["Hours"] = df["Hours"].fillna(elapsed.where(elapsed.between(0, 24)))
    df["Hours"] = df["Hours"].where(df["Hours"].between(0, 24)).astype(float)
    df["Net hours"] = df["Hours"].where(~df["Cancelled"])
    if "Created at" in df:
        lead = (df["Booking date"].dt.normalize() - df["Created at"].dt.normalize()).dt.days
        df["Lead time (days)"] = lead.where(lead.between(0, 365))
    return df


def breakdown(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    x = (df.groupby(cols, dropna=False, observed=True)
         .agg(Bookings=("Reference", "size"), Cancelled=("Cancelled", "sum"), Hours=("Net hours", "sum"))
         .reset_index())
    x["Cancelled"] = x["Cancelled"].astype(int)
    x["Net bookings"] = x["Bookings"] - x["Cancelled"]
    x["Cancellation %"] = (x["Cancelled"] * 100 / x["Bookings"]).round(1)
    x["Share %"] = (x["Bookings"] * 100 / max(len(df), 1)).round(1)
    x["Avg hours"] = (x["Hours"] / x["Net bookings"].replace(0, np.nan)).round(2)
    x["Hours"] = x["Hours"].round(1)
    order = cols + ["Bookings", "Net bookings", "Cancelled", "Cancellation %", "Share %", "Hours", "Avg hours"]
    return x[order].sort_values("Bookings", ascending=False)


def kpis(df: pd.DataFrame) -> dict:
    n = len(df)
    c = int(df["Cancelled"].sum())
    return {
        "total": n, "net": n - c, "cancelled": c, "rate": (c / n) if n else np.nan,
        "hours": df["Net hours"].sum(min_count=1),
        "bookers": df["Booked by"].nunique() if "Booked by" in df else np.nan,
        "avg": df["Net hours"].mean(),
    }


def excel_report(sheets: dict[str, pd.DataFrame], context: list[tuple[str, str]]) -> bytes:
    buf = io.BytesIO()
    head_fill, head_font = PatternFill("solid", fgColor="2E2E38"), Font(bold=True, color="FFE600")
    thin = Side(style="thin", color="E2E2E9")
    with pd.ExcelWriter(buf, engine="openpyxl", datetime_format="dd-mmm-yyyy hh:mm", date_format="dd-mmm-yyyy") as xw:
        pd.DataFrame(context, columns=["Report parameter", "Value"]).to_excel(xw, sheet_name="Report Info", index=False)
        for name, df in sheets.items():
            out = df.copy()
            for c in out.select_dtypes(include=["datetimetz"]).columns:
                out[c] = out[c].dt.tz_localize(None)
            out.to_excel(xw, sheet_name=name[:31], index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.sheet_view.showGridLines = False
            ws.row_dimensions[1].height = 22
            for cell in ws[1]:
                cell.fill, cell.font = head_fill, head_font
                cell.alignment = Alignment(vertical="center")
            headers = [c.value for c in ws[1]]
            for idx, col in enumerate(ws.columns):
                hdr = str(headers[idx] or "")
                width = max((len(str(c.value)) if c.value is not None else 0 for c in list(col)[:400]), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(48, max(12, width + 2))
                for cell in list(col)[1:]:
                    cell.border = Border(bottom=thin)
                    if "%" in hdr and isinstance(cell.value, (int, float)):
                        cell.number_format = '0.0"%"'
                    elif hdr in ("Hours", "Avg hours") and isinstance(cell.value, (int, float)):
                        cell.number_format = "#,##0.0"
                    elif isinstance(cell.value, int):
                        cell.number_format = "#,##0"
    return buf.getvalue()


# =============================================================================
# Sidebar: brand, source, filters
# =============================================================================
with st.sidebar:
    st.markdown('<div class="sb-title">Data source</div>', unsafe_allow_html=True)
    file = st.file_uploader("Upload booking export", type=["xlsx", "csv"], label_visibility="collapsed")

if file is None:
    st.markdown(f"""
<div class="hero"><div><div class="eyebrow">Arena · AI Labs</div><h1>Booking Intelligence</h1>
<p>Bookings · Cancellations · Service lines · Locations · Utilisation trends</p></div></div>
<div class="empty"><div style="font-size:2.4rem">📂</div><h2>Upload a booking export to begin</h2>
<p>Drop your booking-portal <b>Excel (.xlsx)</b> or <b>CSV</b> export in the sidebar. Required columns:
<b>Status</b>, <b>Booking date</b>, <b>Location</b> and <b>Service line</b>. Optional: Reference, Start/End, Duration,
Booked by, Created at, Cancelled at, Sub service line.</p></div>""", unsafe_allow_html=True)
    st.stop()

sheet = ""
if file.name.lower().endswith(".xlsx"):
    try:
        sheets_available = pd.ExcelFile(io.BytesIO(file.getvalue()), engine="openpyxl").sheet_names
    except Exception as e:
        st.error(f"Cannot open workbook: {e}")
        st.stop()
    if len(sheets_available) > 1:
        sheet = st.sidebar.selectbox("Worksheet", sheets_available)
    else:
        sheet = sheets_available[0]
try:
    raw = load(file.getvalue(), file.name, sheet)
except Exception as e:
    st.error(f"Cannot read booking export — {e}")
    st.stop()

with st.sidebar:
    st.markdown('<div class="sb-title">Data hygiene</div>', unsafe_allow_html=True)
    duplicate_count = int(raw["Reference"].duplicated().sum())
    dedupe = st.toggle("Remove duplicate references", value=True,
                       help=f"{duplicate_count:,} repeated reference(s) found; keeps the last occurrence.")
    data = raw.drop_duplicates("Reference", keep="last") if dedupe else raw

    st.markdown('<div class="sb-title">Period</div>', unsafe_allow_html=True)
    dates = data["Booking date"].dropna()
    start_d = end_d = None
    period_label = "All time"
    if not dates.empty:
        dmin, dmax = dates.min().date(), dates.max().date()
        preset = st.selectbox("Period", ["All time", "Last 30 days", "Last 90 days", "Last 6 months",
                                         "Last 12 months", "Year to date", "Custom range"],
                              label_visibility="collapsed",
                              help="Relative periods are anchored on the latest booking date in the file.")
        span = {"Last 30 days": 30, "Last 90 days": 90, "Last 6 months": 182, "Last 12 months": 365}
        if preset == "All time":
            start_d, end_d = dmin, dmax
        elif preset in span:
            start_d, end_d = max(dmin, dmax - timedelta(days=span[preset] - 1)), dmax
        elif preset == "Year to date":
            start_d, end_d = max(dmin, date(dmax.year, 1, 1)), dmax
        else:
            rng_sel = st.date_input("Custom range", value=(dmin, dmax), min_value=dmin, max_value=dmax,
                                    format="DD/MM/YYYY", label_visibility="collapsed")
            if isinstance(rng_sel, (tuple, list)) and len(rng_sel) == 2:
                start_d, end_d = rng_sel
            else:
                start_d, end_d = dmin, dmax
        period_label = preset if preset != "Custom range" else "Custom"
        compare = preset != "All time"
    else:
        compare = False
    include_undated = st.toggle("Include records without a date", value=False)

    st.markdown('<div class="sb-title">Filters</div>', unsafe_allow_html=True)
    opts = lambda c: sorted(data[c].astype(str).unique().tolist())
    loc = st.multiselect("Location", opts("Location"), placeholder="All locations")
    service = st.multiselect("Service line", opts("Service line"), placeholder="All service lines")
    status = st.multiselect("Portal status", opts("Status"), placeholder="All statuses")
    st.caption("Leave a filter empty to include everything.")


def apply_dims(df: pd.DataFrame) -> pd.DataFrame:
    m = pd.Series(True, index=df.index)
    if loc:
        m &= df["Location"].isin(loc)
    if service:
        m &= df["Service line"].isin(service)
    if status:
        m &= df["Status"].isin(status)
    return df[m]


def in_range(df: pd.DataFrame, a: date, b: date, undated: bool) -> pd.DataFrame:
    d = df["Booking date"].dt.date
    m = d.between(a, b).fillna(False).astype(bool)
    if undated:
        m |= df["Booking date"].isna()
    return df[m]


dimmed = apply_dims(data)
if start_d:
    filtered = in_range(dimmed, start_d, end_d, include_undated)
else:
    filtered = dimmed if include_undated or dates.empty else dimmed[dimmed["Booking date"].notna()]
prior = None
if compare and start_d:
    length = (end_d - start_d).days + 1
    p_end = start_d - timedelta(days=1)
    prior = in_range(dimmed, p_end - timedelta(days=length - 1), p_end, False)
    if prior.empty:
        prior = None

# =============================================================================
# Header
# =============================================================================
range_txt = f"{start_d:%d %b %Y} – {end_d:%d %b %Y}" if start_d else "No dated records"
active_filters = sum(bool(x) for x in (loc, service, status))
st.markdown(f"""
<div class="hero"><div style="position:relative;z-index:1">
  <div class="eyebrow">Arena · AI Labs Intelligence</div>
  <h1>Booking Performance Dashboard</h1>
  <p>Demand, cancellations, capacity use and service-line mix across AI Lab locations</p></div>
  <div class="meta">
    <span class="pill">Period <b>{escape(period_label)}</b></span>
    <span class="pill">{escape(range_txt)}</span>
    <span class="pill">Filters <b>{active_filters}</b></span>
    <span class="pill">Source <b>{escape(file.name[:32])}</b></span>
  </div></div>""", unsafe_allow_html=True)

if filtered.empty:
    st.warning("No bookings match the current period and filters. Widen the period or clear a filter in the sidebar.")
    st.stop()

# =============================================================================
# KPI strip
# =============================================================================
K = kpis(filtered)
P = kpis(prior) if prior is not None else None
monthly = (filtered.dropna(subset=["Booking date"])
           .assign(_m=lambda d: d["Booking date"].dt.to_period("M"))
           .groupby("_m").agg(total=("Reference", "size"), cancelled=("Cancelled", "sum"),
                              hours=("Net hours", "sum"),
                              bookers=("Booked by", "nunique") if "Booked by" in filtered else ("Reference", "size"))
           .tail(12))
monthly["net"] = monthly["total"] - monthly["cancelled"]
monthly["rate"] = monthly["cancelled"] / monthly["total"]
_last_day = filtered["Booking date"].max()
PARTIAL = bool(len(monthly)) and pd.notna(_last_day) and \
    _last_day.normalize() < (_last_day + pd.offsets.MonthEnd(0)).normalize()
monthly_full = monthly.iloc[:-1] if PARTIAL and len(monthly) > 2 else monthly  # for trend sparklines


def delta_html(key: str, higher_is_good: bool = True, as_points: bool = False) -> str:
    if pd.isna(K.get(key)):
        return '<span class="kpi-sub">not in source file</span>'
    if P is None or pd.isna(P.get(key)):
        return '<span class="kpi-sub">no comparison period</span>' if prior is None and compare else \
               '<span class="kpi-sub">all-time view</span>'
    cur, prev = K[key], P[key]
    if as_points:
        diff = (cur - prev) * 100
        txt = f"{diff:+.1f} pp"
    else:
        if prev == 0:
            return '<span class="kpi-sub">new vs prior</span>'
        diff = (cur - prev) / prev * 100
        txt = f"{diff:+.1f}%"
    arrow = "▲" if diff > 0 else ("▼" if diff < 0 else "■")
    cls = "flat" if abs(diff) < 0.05 else ("good" if (diff > 0) == higher_is_good else "bad")
    return f'<span class="delta {cls}">{arrow} {txt.lstrip("+-")}</span><span>vs prior</span>'


spark_c = YELLOW if DARK else CHARCOAL
cards = [
    ("Total bookings", fmt_int(K["total"]), delta_html("total"), monthly_full["total"], spark_c),
    ("Net bookings", fmt_int(K["net"]), delta_html("net"), monthly_full["net"], EY["blue"]),
    ("Cancelled", fmt_int(K["cancelled"]), delta_html("cancelled", higher_is_good=False), monthly_full["cancelled"], T["bad"]),
    ("Cancel rate", fmt_pct(K["rate"]), delta_html("rate", higher_is_good=False, as_points=True), monthly_full["rate"], EY["orange"]),
    ("Booked hours", fmt_num(K["hours"], 0), delta_html("hours"), monthly_full["hours"], EY["teal"]),
]
if "Booked by" in filtered:
    cards.append(("Unique bookers", fmt_int(K["bookers"]), delta_html("bookers"), monthly_full["bookers"], EY["purple"]))
else:
    cards.append(("Avg session (h)", fmt_num(K["avg"], 2), delta_html("avg"), [], EY["purple"]))
st.markdown('<div class="kpi-grid">' + "".join(
    f'<div class="kpi"><div class="lbl">{lbl}</div><div class="val">{val}</div><div class="foot">{dl}</div>{sparkline(sp, col)}</div>'
    for lbl, val, dl, sp, col in cards) + "</div>", unsafe_allow_html=True)

loc_df = breakdown(filtered, ["Location"])
service_df = breakdown(filtered, ["Service line"])
dated = filtered.dropna(subset=["Booking date"])

# =============================================================================
# Auto-generated commentary
# =============================================================================
def insights() -> list[str]:
    out = []
    top = loc_df.iloc[0]
    out.append(f"<b>{escape(str(top['Location']))}</b> leads demand with <b>{top['Bookings']:,}</b> bookings "
               f"({top['Share %']:.1f}% of total).")
    big = loc_df[loc_df["Bookings"] >= max(10, 0.03 * K["total"])]
    if len(big) > 1:
        worst = big.sort_values("Cancellation %", ascending=False).iloc[0]
        gap = worst["Cancellation %"] - K["rate"] * 100
        out.append(f"Highest cancellation rate: <b>{escape(str(worst['Location']))}</b> at <b>{worst['Cancellation %']:.1f}%</b> "
                   f"({gap:+.1f} pp vs the {K['rate']:.1%} average).")
    cum = service_df["Bookings"].cumsum() / service_df["Bookings"].sum()
    n80 = int((cum < 0.8).sum()) + 1
    out.append(f"<b>{n80}</b> of {len(service_df)} service line(s) generate 80% of bookings; "
               f"<b>{escape(str(service_df.iloc[0]['Service line']))}</b> is the largest.")
    full = monthly.iloc[:-1] if PARTIAL else monthly  # compare complete months only
    if len(full) >= 2:
        last, prev = full.iloc[-1], full.iloc[-2]
        if prev["total"]:
            ch = (last["total"] - prev["total"]) / prev["total"]
            out.append(f"<b>{full.index[-1].strftime('%b %Y')}</b> bookings {'rose' if ch >= 0 else 'fell'} "
                       f"<b>{abs(ch):.1%}</b> vs {full.index[-2].strftime('%b %Y')} "
                       f"({int(last['total']):,} vs {int(prev['total']):,}).")
    if not dated.empty:
        wd = dated["Booking date"].dt.day_name().value_counts()
        out.append(f"Busiest weekday is <b>{wd.index[0]}</b> ({wd.iloc[0] / wd.sum():.0%} of dated bookings).")
    if "Lead time (days)" in filtered and filtered["Lead time (days)"].notna().any():
        out.append(f"Median booking lead time is <b>{filtered['Lead time (days)'].median():.0f} days</b>.")
    return out


# =============================================================================
# Tabs
# =============================================================================
tabs = st.tabs(["Overview", "Locations", "Service lines", "Trends", "Time patterns",
                "Booking explorer", "Data quality", "Export"])

# ---- Overview ---------------------------------------------------------------
with tabs[0]:
    a, b = st.columns([2.1, 1], gap="medium")
    with a, card("ov_trend"):
        section("Monthly bookings & cancellation rate", "Stacked volume by outcome with cancellation % on the right axis")
        m = monthly.reset_index()
        m["label"] = m["_m"].dt.strftime("%b %y")
        if PARTIAL:
            m.loc[m.index[-1], "label"] += "*"
        fig = go.Figure()
        fig.add_bar(x=m["label"], y=m["net"], name="Not cancelled", marker_color=OUTCOME_COLORS["Not cancelled"])
        fig.add_bar(x=m["label"], y=m["cancelled"], name="Cancelled", marker_color=OUTCOME_COLORS["Cancelled"])
        fig.add_scatter(x=m["label"], y=m["rate"] * 100, name="Cancellation %", yaxis="y2", mode="lines+markers",
                        line=dict(color=YELLOW if DARK else CHARCOAL, width=2.5), marker=dict(size=6))
        fig.update_layout(barmode="stack", yaxis2=dict(overlaying="y", side="right", ticksuffix="%", showgrid=False, tickformat=".0f",
                                                       rangemode="tozero", tickfont=dict(color=T["muted"])))
        show(fig, "ov_trend", 360)
        if PARTIAL:
            st.caption(f"\\* Partial month — data runs to {_last_day:%d %b %Y}.")
    with b, card("ov_insights"):
        section("Executive commentary", "Auto-generated from the current selection")
        st.markdown('<ul class="insights">' + "".join(f'<li><span class="dot"></span><span>{s}</span></li>'
                                                      for s in insights()) + "</ul>", unsafe_allow_html=True)

    a, b, c = st.columns(3, gap="medium")
    with a, card("ov_donut"):
        section("Booking outcomes")
        counts = filtered["Outcome"].value_counts().reindex(["Not cancelled", "Cancelled"]).fillna(0)
        fig = go.Figure(go.Pie(labels=counts.index, values=counts.values, hole=.68, sort=False,
                               marker=dict(colors=[OUTCOME_COLORS[k] for k in counts.index],
                                           line=dict(color=T["surface"], width=3)),
                               textinfo="percent", textfont=dict(color="#fff")))
        fig.add_annotation(text=f"<b>{fmt_pct(K['rate'])}</b><br><span style='font-size:11px'>cancelled</span>",
                           showarrow=False, font=dict(size=20, color=T["text"]))
        show(fig, "ov_donut", 300)
    with b, card("ov_waterfall"):
        section("Booking bridge", "Gross bookings to net bookings")
        fig = go.Figure(go.Waterfall(
            x=["Gross", "Cancelled", "Net"], y=[K["total"], -K["cancelled"], K["net"]],
            measure=["absolute", "relative", "total"], text=[fmt_int(K["total"]), f"−{K['cancelled']:,}", fmt_int(K["net"])],
            textposition="outside", connector=dict(line=dict(color=T["border"], dash="dot")),
            increasing=dict(marker=dict(color=EY["blue"])), decreasing=dict(marker=dict(color=EY["red"])),
            totals=dict(marker=dict(color=YELLOW if DARK else CHARCOAL))))
        fig.update_yaxes(range=[0, K["total"] * 1.18])
        show(fig, "ov_waterfall", 300, legend=False)
    with c, card("ov_loc"):
        section("Top locations", "Net bookings")
        top = loc_df.head(8).sort_values("Net bookings")
        fig = px.bar(top, x="Net bookings", y="Location", orientation="h", text="Net bookings")
        fig.update_traces(marker_color=T["bar"], textposition="outside", cliponaxis=False)
        fig.update_layout(yaxis_title=None, xaxis_title=None)
        pad_x(fig, top["Net bookings"])
        show(fig, "ov_loc", 300, legend=False)

# ---- Locations --------------------------------------------------------------
with tabs[1]:
    with card("loc_table"):
        section("Location performance", f"{len(loc_df)} location(s) · sorted by volume")
        table(loc_df, None,
              **{"Share %": st.column_config.ProgressColumn("Share", format="%.1f%%", min_value=0, max_value=100),
                 "Cancellation %": st.column_config.NumberColumn("Cancellation", format="%.1f%%"),
                 "Hours": st.column_config.NumberColumn("Booked hours", format="%.1f"),
                 "Avg hours": st.column_config.NumberColumn("Avg hrs / booking", format="%.2f")})
    a, b = st.columns(2, gap="medium")
    with a, card("loc_var"):
        section("Cancellation variance vs average", "Percentage points above (red) or below (green) the overall rate")
        v = loc_df.assign(Variance=lambda d: d["Cancellation %"] - K["rate"] * 100).sort_values("Variance")
        fig = go.Figure(go.Bar(x=v["Variance"], y=v["Location"], orientation="h",
                               marker_color=[T["bad"] if x > 0 else T["good"] for x in v["Variance"]],
                               text=[f"{x:+.1f} pp" for x in v["Variance"]], textposition="outside", cliponaxis=False,
                               customdata=v[["Cancellation %"]], hovertemplate="%{y}: %{customdata[0]:.1f}% (%{x:+.1f} pp)<extra></extra>"))
        fig.add_vline(x=0, line_color=T["muted"], line_width=1)
        fig.update_xaxes(ticksuffix=" pp")
        pad_x(fig, v["Variance"], both=True)
        show(fig, "loc_var", 340, legend=False)
    with b, card("loc_hours"):
        section("Booked hours by location", "Non-cancelled sessions")
        h = loc_df.sort_values("Hours")
        fig = px.bar(h, x="Hours", y="Location", orientation="h", text="Hours")
        fig.update_traces(marker_color=EY["teal"], texttemplate="%{text:,.0f}", textposition="outside", cliponaxis=False)
        fig.update_layout(yaxis_title=None, xaxis_title=None)
        pad_x(fig, h["Hours"])
        show(fig, "loc_hours", 340, legend=False)
    with card("loc_tree"):
        section("Location → service-line mix", "Click a location to drill in")
        mix = breakdown(filtered, ["Location", "Service line"])
        fig = px.treemap(mix, path=[px.Constant("All locations"), "Location", "Service line"], values="Bookings",
                         color="Location", color_discrete_sequence=T["series"],
                         hover_data={"Cancellation %": ":.1f"})
        fig.update_traces(root_color=T["surface2"], marker=dict(line=dict(color=T["surface"], width=2)),
                          textinfo="label+value+percent parent", textfont=dict(family=FONT))
        show(fig, "loc_tree", 440, legend=False)

# ---- Service lines ----------------------------------------------------------
with tabs[2]:
    a, b = st.columns([1.35, 1], gap="medium")
    with a, card("svc_pareto"):
        section("Service-line Pareto", "Volume with cumulative share; dashed line marks 80%")
        s = service_df.head(20).copy()
        s["Cumulative %"] = s["Bookings"].cumsum() / service_df["Bookings"].sum() * 100
        fig = go.Figure()
        fig.add_bar(x=s["Service line"], y=s["Bookings"], name="Bookings", marker_color=T["bar"])
        fig.add_scatter(x=s["Service line"], y=s["Cumulative %"], name="Cumulative %", yaxis="y2",
                        mode="lines+markers", line=dict(color=EY["orange"], width=2.5))
        fig.add_hline(y=80, yref="y2", line_dash="dash", line_color=T["muted"], line_width=1)
        fig.update_layout(yaxis2=dict(overlaying="y", side="right", range=[0, 105], ticksuffix="%", showgrid=False,
                                      tickvals=[0, 20, 40, 60, 80, 100]))
        show(fig, "svc_pareto", 380)
    with b, card("svc_outcome"):
        section("Outcome by service line")
        so = breakdown(filtered, ["Service line", "Outcome"])
        order = service_df["Service line"].head(12).tolist()[::-1]
        so = so[so["Service line"].isin(order)]
        fig = px.bar(so, x="Bookings", y="Service line", color="Outcome", orientation="h",
                     color_discrete_map=OUTCOME_COLORS,
                     category_orders={"Service line": order[::-1], "Outcome": ["Not cancelled", "Cancelled"]})
        fig.update_layout(barmode="stack", yaxis_title=None, xaxis_title=None)
        show(fig, "svc_outcome", 380)
    with card("svc_table"):
        section("Service-line performance")
        table(service_df,
              **{"Share %": st.column_config.ProgressColumn("Share", format="%.1f%%", min_value=0, max_value=100),
                 "Cancellation %": st.column_config.NumberColumn("Cancellation", format="%.1f%%"),
                 "Hours": st.column_config.NumberColumn("Booked hours", format="%.1f"),
                 "Avg hours": st.column_config.NumberColumn("Avg hrs / booking", format="%.2f")})
    with card("svc_heat"):
        section("Demand matrix", "Bookings by service line × location")
        matrix = filtered.pivot_table(index="Service line", columns="Location", values="Reference",
                                      aggfunc="size", fill_value=0)
        matrix = matrix.loc[matrix.sum(axis=1).sort_values(ascending=False).index,
                            matrix.sum().sort_values(ascending=False).index]
        fig = px.imshow(matrix, text_auto=True, aspect="auto", color_continuous_scale=T["heat"])
        fig.update_layout(xaxis_title=None, yaxis_title=None)
        fig.update_xaxes(side="top", showgrid=False)
        fig.update_yaxes(showgrid=False)
        show(fig, "svc_heat", max(320, min(820, 46 * len(matrix) + 110)), legend=False)
    if "Sub service line" in filtered and filtered["Sub service line"].notna().any():
        with card("svc_sub"):
            section("Top sub service lines", "Top 15 by bookings")
            sub = breakdown(filtered, ["Service line", "Sub service line"]).head(15).sort_values("Bookings")
            fig = px.bar(sub, x="Bookings", y="Sub service line", color="Service line", orientation="h",
                         color_discrete_sequence=T["series"], text="Bookings",
                         category_orders={"Sub service line": sub["Sub service line"].tolist()[::-1]})
            fig.update_traces(textposition="outside", cliponaxis=False)
            fig.update_layout(yaxis_title=None, xaxis_title=None)
            pad_x(fig, sub["Bookings"])
            show(fig, "svc_sub", 480, top=64)

# ---- Trends -----------------------------------------------------------------
with tabs[3]:
    if dated.empty:
        st.info("No dated bookings in the current selection.")
    else:
        g1, g2, _ = st.columns([1.6, 1.2, 2.6])
        gran = g1.segmented_control("Granularity", ["Day", "Week", "Month", "Quarter"], default="Month",
                                    key="gran") if hasattr(st, "segmented_control") else \
            g1.radio("Granularity", ["Day", "Week", "Month", "Quarter"], index=2, horizontal=True)
        gran = gran or "Month"
        split = g2.selectbox("Split by", ["Outcome", "Location", "Service line"])
        freq = {"Day": "D", "Week": "W", "Month": "M", "Quarter": "Q"}[gran]
        tf = dated.assign(Period=dated["Booking date"].dt.to_period(freq).dt.start_time)
        with card("tr_split"):
            section(f"Bookings by {gran.lower()}", f"Split by {split.lower()}")
            sp = tf.groupby(["Period", split], observed=True).size().reset_index(name="Bookings")
            if split != "Outcome":
                keep = tf[split].value_counts().head(7).index
                sp[split] = sp[split].where(sp[split].isin(keep), "Other")
                sp = sp.groupby(["Period", split], observed=True)["Bookings"].sum().reset_index()
            fig = px.bar(sp, x="Period", y="Bookings", color=split,
                         color_discrete_map=OUTCOME_COLORS if split == "Outcome" else None,
                         color_discrete_sequence=T["series"],
                         category_orders={"Outcome": ["Not cancelled", "Cancelled"]})
            fig.update_layout(barmode="stack", xaxis_title=None, yaxis_title=None)
            show(fig, "tr_split", 380)
            last_start = tf["Period"].max()
            if tf["Booking date"].max() < last_start + pd.tseries.frequencies.to_offset(
                    {"D": "D", "W": "W", "M": "MS", "Q": "QS"}[freq]) - pd.Timedelta(days=1):
                st.caption(f"Latest {gran.lower()} is partial — data runs to {tf['Booking date'].max():%d %b %Y}.")
        per = breakdown(tf, ["Period"]).sort_values("Period")
        a, b = st.columns(2, gap="medium")
        with a, card("tr_ma"):
            section("Net bookings & moving average", "3-period rolling mean")
            fig = go.Figure()
            fig.add_scatter(x=per["Period"], y=per["Net bookings"], name="Net bookings", mode="lines",
                            line=dict(color=EY["blue"], width=2), fill="tozeroy",
                            fillcolor="rgba(24,140,229,0.12)")
            fig.add_scatter(x=per["Period"], y=per["Net bookings"].rolling(3, min_periods=1).mean(),
                            name="3-period avg", mode="lines", line=dict(color=YELLOW if DARK else CHARCOAL, width=2.5, dash="dot"))
            show(fig, "tr_ma", 330)
        with b, card("tr_cum"):
            section("Cumulative bookings & hours")
            fig = go.Figure()
            fig.add_scatter(x=per["Period"], y=per["Bookings"].cumsum(), name="Cumulative bookings",
                            line=dict(color=T["series"][0], width=2.5))
            fig.add_scatter(x=per["Period"], y=per["Hours"].cumsum(), name="Cumulative hours", yaxis="y2",
                            line=dict(color=EY["teal"], width=2.5))
            fig.update_layout(yaxis2=dict(overlaying="y", side="right", showgrid=False))
            show(fig, "tr_cum", 330)
        with card("tr_table"):
            section("Period-over-period summary")
            per["Growth %"] = (per["Bookings"].pct_change() * 100).round(1)
            label_fmt = {"D": "%d %b %Y", "W": "w/c %d %b %Y", "M": "%b %Y", "Q": None}[freq]
            per_show = per.copy()
            per_show["Period"] = (per_show["Period"].dt.to_period("Q").astype(str) if freq == "Q"
                                  else per_show["Period"].dt.strftime(label_fmt))
            table(per_show.iloc[::-1][["Period", "Bookings", "Growth %", "Net bookings", "Cancelled",
                                       "Cancellation %", "Hours", "Avg hours"]], height=380,
                  **{"Growth %": st.column_config.NumberColumn("Growth", format="%+.1f%%"),
                     "Cancellation %": st.column_config.NumberColumn("Cancellation", format="%.1f%%"),
                     "Hours": st.column_config.NumberColumn("Booked hours", format="%.1f")})

# ---- Time patterns ----------------------------------------------------------
with tabs[4]:
    days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    has_time = "Start" in filtered and filtered["Start"].notna().any() and \
        (filtered["Start"].dt.hour.fillna(0) != 0).any()
    with card("tp_heat"):
        if has_time:
            section("When are labs booked?", "Session starts by weekday and hour")
            s = filtered.dropna(subset=["Start"])
            hm = (s.assign(Day=s["Start"].dt.day_name(), Hour=s["Start"].dt.hour)
                  .pivot_table(index="Day", columns="Hour", values="Reference", aggfunc="size", fill_value=0)
                  .reindex(days).dropna(how="all").fillna(0).astype(int))
            hm.columns = [f"{h:02d}:00" for h in hm.columns]
        else:
            section("When are labs booked?", "Bookings by weekday and month (no start times available)")
            hm = (dated.assign(Day=dated["Booking date"].dt.day_name(), Mon=dated["Booking date"].dt.strftime("%Y-%m"))
                  .pivot_table(index="Day", columns="Mon", values="Reference", aggfunc="size", fill_value=0)
                  .reindex(days).dropna(how="all").fillna(0).astype(int))
        fig = px.imshow(hm, text_auto=True, aspect="auto", color_continuous_scale=T["heat"])
        fig.update_layout(xaxis_title=None, yaxis_title=None)
        fig.update_xaxes(showgrid=False)
        fig.update_yaxes(showgrid=False)
        show(fig, "tp_heat", 340, legend=False)
    a, b = st.columns(2, gap="medium")
    with a, card("tp_dur"):
        section("Session length distribution", "Non-cancelled bookings")
        hrs = filtered.loc[~filtered["Cancelled"], "Hours"].dropna()
        if hrs.empty:
            st.info("No duration data available.")
        else:
            vc = hrs.round(2).value_counts().sort_index()
            if len(vc) <= 16:  # typical slot-based durations → one bar per slot length
                lab = [f"{h:g} h" for h in vc.index]
                fig = go.Figure(go.Bar(x=lab, y=vc.values, marker_color=T["bar"], text=vc.values,
                                       textposition="outside", cliponaxis=False))
                fig.update_xaxes(type="category")
                fig.update_yaxes(range=[0, vc.max() * 1.18])
            else:
                fig = px.histogram(hrs, nbins=24)
                fig.update_traces(marker_color=T["bar"], marker_line=dict(color=T["surface"], width=1))
            fig.update_layout(xaxis_title=None, yaxis_title="Bookings")
            st.caption(f"Median session **{hrs.median():.2g} h** · mean {hrs.mean():.2f} h")
            show(fig, "tp_dur", 320, legend=False)
    with b, card("tp_lead"):
        section("Lead time vs cancellation", "Days between booking creation and session date")
        if "Lead time (days)" in filtered and filtered["Lead time (days)"].notna().any():
            bins = [-0.1, 0, 3, 7, 14, 30, 366]
            labels = ["Same day", "1–3 d", "4–7 d", "8–14 d", "15–30 d", "30+ d"]
            lt = filtered.dropna(subset=["Lead time (days)"]).assign(
                Bucket=lambda d: pd.cut(d["Lead time (days)"], bins=bins, labels=labels))
            lb = lt.groupby("Bucket", observed=False).agg(Bookings=("Reference", "size"),
                                                          Cancelled=("Cancelled", "sum")).reset_index()
            lb["Cancellation %"] = (lb["Cancelled"] / lb["Bookings"].replace(0, np.nan) * 100).round(1)
            fig = go.Figure()
            fig.add_bar(x=lb["Bucket"].astype(str), y=lb["Bookings"], name="Bookings", marker_color=EY["blue"])
            fig.add_scatter(x=lb["Bucket"].astype(str), y=lb["Cancellation %"], name="Cancellation %", yaxis="y2",
                            mode="lines+markers", line=dict(color=EY["red"], width=2.5))
            fig.update_layout(yaxis2=dict(overlaying="y", side="right", ticksuffix="%", showgrid=False, rangemode="tozero",
                                          tickformat=".0f"))
            show(fig, "tp_lead", 320)
        else:
            st.info("Add a **Created at** column to the export to analyse booking lead time.")

# ---- Booking explorer -------------------------------------------------------
with tabs[5]:
    with card("ex"):
        section("Booking explorer", "Search and inspect individual records")
        q1, q2 = st.columns([2, 1.2])
        q = q1.text_input("Search", placeholder="Reference, person, purpose, service line, AI tool, engagement…",
                          label_visibility="collapsed")
        hidden = {"Month", "Net hours", "Outcome"}
        all_cols = [c for c in filtered.columns if c not in hidden]
        default_cols = [c for c in ["Reference", "Status", "Booking date", "Start", "Location", "Service line",
                                    "Sub service line", "Booked by", "Hours", "Cancelled"] if c in all_cols]
        show_cols = q2.multiselect("Columns", all_cols, default=default_cols, label_visibility="collapsed",
                                   placeholder="Choose columns")
        details = filtered
        if q.strip():
            mask = pd.Series(False, index=details.index)
            for c in ["Reference", "Booked by", "Purpose", "Service line", "Sub service line", "AI tools",
                      "Engagement ID", "Email", "Location", "Status"]:
                if c in details:
                    mask |= details[c].astype("string").str.contains(re.escape(q.strip()), case=False, na=False)
            details = details[mask]
        details = details.sort_values("Booking date", ascending=False)
        st.caption(f"{len(details):,} record(s)")
        cfg = {c: st.column_config.DatetimeColumn(c, format="DD MMM YYYY HH:mm") for c in DATE_COLS if c in details}
        if "Booking date" in details:
            cfg["Booking date"] = st.column_config.DateColumn("Booking date", format="DD MMM YYYY")
        cfg["Hours"] = st.column_config.NumberColumn("Hours", format="%.2f")
        cfg["Cancelled"] = st.column_config.CheckboxColumn("Cancelled")
        table(details[show_cols or default_cols], height=520, **cfg)
        st.download_button("⬇  Download these records (CSV)", details.to_csv(index=False).encode("utf-8-sig"),
                           "Arena_Bookings.csv", "text/csv")

# ---- Data quality -----------------------------------------------------------
with tabs[6]:
    undated = int(raw["Booking date"].isna().sum())
    no_hours = int(data["Hours"].isna().sum())
    st.markdown(f"""<div class="stat-row">
      <div class="stat"><div class="l">Rows in file</div><div class="v">{len(raw):,}</div></div>
      <div class="stat"><div class="l">Duplicate references</div><div class="v">{duplicate_count:,}</div></div>
      <div class="stat"><div class="l">Rows without valid date</div><div class="v">{undated:,}</div></div>
      <div class="stat"><div class="l">Rows without duration</div><div class="v">{no_hours:,}</div></div></div>""",
                unsafe_allow_html=True)
    with card("dq"):
        section("Field completeness", "Share of populated values per column in the loaded file")
        src_cols = [c for c in raw.columns if c not in {"Cancelled", "Outcome", "Month", "Net hours"}]
        comp = pd.DataFrame({"Column": src_cols,
                             "Populated %": [raw[c].notna().mean() * 100 for c in src_cols]}).sort_values("Populated %")
        fig = px.bar(comp, x="Populated %", y="Column", orientation="h", text="Populated %")
        sparse_ok = {"Cancelled at", "Lead time (days)", "Email"}
        fig.update_traces(marker_color=[EY["grey"] if c in sparse_ok else
                                        (T["good"] if v >= 95 else (EY["orange"] if v >= 70 else T["bad"]))
                                        for c, v in zip(comp["Column"], comp["Populated %"])],
                          texttemplate="%{x:.0f}%", textposition="outside", cliponaxis=False)
        fig.update_xaxes(range=[0, 112], ticksuffix="%")
        fig.update_layout(yaxis_title=None, xaxis_title=None)
        show(fig, "dq", max(300, 26 * len(comp) + 60), legend=False)
        st.caption("Green ≥ 95% · Amber ≥ 70% · Red < 70% · Grey = expected to be sparse (e.g. Cancelled at is only set on cancellations).")

# ---- Export -----------------------------------------------------------------
with tabs[7]:
    with card("exp"):
        section("Management Excel report", "Formatted workbook reflecting the current period and filters")
        summary = pd.DataFrame({
            "Metric": ["Total bookings", "Net bookings (not cancelled)", "Cancelled", "Cancellation rate %",
                       "Booked hours (non-cancelled)", "Average session hours", "Unique bookers",
                       "Duplicate references in source"],
            "Value": [K["total"], K["net"], K["cancelled"], round(K["rate"] * 100, 1), None if pd.isna(K["hours"]) else round(K["hours"], 1),
                      round(K["avg"], 2) if pd.notna(K["avg"]) else None,
                      None if pd.isna(K["bookers"]) else int(K["bookers"]), duplicate_count]})
        if P is not None:
            summary["Prior period"] = [P["total"], P["net"], P["cancelled"], round(P["rate"] * 100, 1),
                                       None if pd.isna(P["hours"]) else round(P["hours"], 1), round(P["avg"], 2) if pd.notna(P["avg"]) else None,
                                       None if pd.isna(P["bookers"]) else int(P["bookers"]), None]
        context = [("Generated", datetime.now().strftime("%d %b %Y %H:%M")), ("Source file", file.name),
                   ("Period", f"{period_label} ({range_txt})"),
                   ("Locations", ", ".join(loc) or "All"), ("Service lines", ", ".join(service) or "All"),
                   ("Statuses", ", ".join(status) or "All"),
                   ("Duplicates removed", "Yes" if dedupe else "No"),
                   ("Undated records included", "Yes" if include_undated else "No")]
        month_df = breakdown(filtered, ["Month"]).sort_values("Month")
        detail_cols = [c for c in filtered.columns if c not in {"Net hours"}]
        report = excel_report({"Executive Summary": summary, "By Location": loc_df, "By Service Line": service_df,
                               "Location x Service": breakdown(filtered, ["Location", "Service line"]),
                               "Monthly Trend": month_df, "Booking Details": filtered[detail_cols]}, context)
        c1, c2, _ = st.columns([1, 1, 3.2])
        c1.download_button("⬇  Download Excel report", report, "Arena_AI_Labs_Report.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
        c2.download_button("⬇  Download raw CSV", filtered[detail_cols].to_csv(index=False).encode("utf-8-sig"),
                           "Arena_Bookings_Filtered.csv", "text/csv")
        st.markdown('<p style="font-size:.85rem;color:var(--muted);margin-top:8px"><b style="color:var(--text)">'
                    'Workbook contents:</b> Report Info · Executive Summary · By Location · By Service Line · '
                    'Location x Service · Monthly Trend · Booking Details</p>', unsafe_allow_html=True)
        st.caption("⚠️ Booking Details may contain personal data (names, emails). Review before sharing externally.")

st.markdown('<div class="foot-note">Arena AI Labs Intelligence · "Net bookings" = not cancelled (not necessarily '
            'confirmed or attended) · Booked hours are non-cancelled session hours, not utilisation % · '
            'EY-inspired palette; official brand compliance not verified.</div>', unsafe_allow_html=True)
