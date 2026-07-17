"""
Europe SBU — P&L Performance Dashboard
========================================
A professional, interactive Streamlit dashboard built on the "Base Data"
extract of the Europe SBU P&L workbook.

Data source: a P&L workbook (.xlsb or .xlsx) uploaded by the user in the sidebar.
Nothing is bundled, cached to disk, or hardcoded — every number on this
dashboard is computed live, in-session, from the uploaded file only.

Run:
    streamlit run app.py
"""

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from data_loader import (
    load_uploaded_file,
    aggregate_kpis,
    MONTH_ORDER,
    HIERARCHY,
)
from pnl_summary_reader import (
    PNL_SUMMARY_ROW_MAP,
    HIGHLIGHT_COLORS,
    build_pnl_summary_from_base,
)

# ----------------------------------------------------------------------------
# PAGE CONFIG & THEME
# ----------------------------------------------------------------------------
st.set_page_config(
    page_title="Europe SBU | P&L Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

PRIMARY = "#0B5CAB"      # header blue
PRIMARY_DARK = "#08386B"
ACCENT_GREEN = "#3F8F29"
ACCENT_GREEN_LIGHT = "#8CC63F"
ACCENT_RED = "#E4572E"
ACCENT_PURPLE = "#7B5EA7"
NEUTRAL_GREY = "#5C6B7A"
BG_CARD = "#FFFFFF"
BG_PAGE = "#F2F5F9"

PLOTLY_TEMPLATE = "plotly_white"
FONT_FAMILY = "'Segoe UI', Arial, sans-serif"

CUSTOM_CSS = f"""
<style>
    .stApp {{ background-color: {BG_PAGE}; }}
    html, body, [class*="css"] {{ font-family: {FONT_FAMILY}; }}

    /* Top banner */
    .dash-header {{
        background: linear-gradient(90deg, {PRIMARY_DARK} 0%, {PRIMARY} 100%);
        padding: 22px 28px;
        border-radius: 10px;
        margin-bottom: 18px;
        color: white;
        box-shadow: 0 3px 10px rgba(0,0,0,0.12);
    }}
    .dash-header h1 {{
        margin: 0; font-size: 26px; font-weight: 700; letter-spacing: 0.3px;
    }}
    .dash-header p {{
        margin: 4px 0 0 0; font-size: 13.5px; opacity: 0.92;
    }}

    /* KPI cards */
    .kpi-card {{
        background: {BG_CARD};
        border-radius: 10px;
        padding: 14px 18px 12px 18px;
        box-shadow: 0 1px 6px rgba(20,40,70,0.08);
        border-left: 5px solid {PRIMARY};
        height: 100%;
    }}
    .kpi-label {{
        font-size: 12.5px; color: {NEUTRAL_GREY}; text-transform: uppercase;
        letter-spacing: 0.6px; font-weight: 600; margin-bottom: 4px;
    }}
    .kpi-value {{
        font-size: 24px; font-weight: 700; color: {PRIMARY_DARK}; line-height: 1.15;
    }}
    .kpi-delta-pos {{ color: {ACCENT_GREEN}; font-size: 12.5px; font-weight: 600; }}
    .kpi-delta-neg {{ color: {ACCENT_RED}; font-size: 12.5px; font-weight: 600; }}

    .section-title {{
        background: {PRIMARY};
        color: white; padding: 8px 14px; border-radius: 6px;
        font-size: 14.5px; font-weight: 700; letter-spacing: 0.3px;
        margin: 6px 0 12px 0;
    }}

    div[data-testid="stMetricValue"] {{ color: {PRIMARY_DARK}; }}

    section[data-testid="stSidebar"] {{
        background-color: #FFFFFF;
        border-right: 1px solid #E3E8EF;
    }}

    .breadcrumb {{
        font-size: 14px; color: {NEUTRAL_GREY}; margin-bottom: 10px;
    }}
    .breadcrumb b {{ color: {PRIMARY_DARK}; }}

    /* Landing page (no file uploaded yet) */
    .landing-wrap {{
        display: flex; align-items: center; justify-content: center;
        min-height: 62vh;
    }}
    .landing-card {{
        background: {BG_CARD};
        border-radius: 16px;
        padding: 48px 56px;
        max-width: 620px;
        text-align: center;
        box-shadow: 0 8px 30px rgba(20,40,70,0.12);
        border-top: 6px solid {PRIMARY};
    }}
    .landing-icon {{ font-size: 44px; margin-bottom: 10px; }}
    .landing-card h2 {{
        color: {PRIMARY_DARK}; font-size: 22px; font-weight: 700; margin: 6px 0 10px 0;
    }}
    .landing-card p {{
        color: {NEUTRAL_GREY}; font-size: 15px; line-height: 1.55; margin: 0 0 4px 0;
    }}
    .landing-badges {{
        margin-top: 22px; display: flex; gap: 10px; justify-content: center; flex-wrap: wrap;
    }}
    .landing-badge {{
        background: {BG_PAGE}; color: {PRIMARY_DARK}; font-size: 12.5px; font-weight: 600;
        padding: 6px 14px; border-radius: 20px; border: 1px solid #E3E8EF;
    }}
</style>
"""
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)


def section_title(text: str):
    st.markdown(f'<div class="section-title">{text}</div>', unsafe_allow_html=True)


def money(x: float, suffix: str = " $") -> str:
    """Compact currency formatting: $1.20M / $950K / $12K."""
    sign = "-" if x < 0 else ""
    x = abs(x)
    if x >= 1_000_000:
        return f"{sign}${x/1_000_000:,.2f}M"
    if x >= 1_000:
        return f"{sign}${x/1_000:,.1f}K"
    return f"{sign}${x:,.0f}"


def pct(x: float) -> str:
    return f"{x:,.1f}%"


# ----------------------------------------------------------------------------
# SIDEBAR — DATA SOURCE
# ----------------------------------------------------------------------------
st.sidebar.markdown("## 📁 Data Source")
uploaded = st.sidebar.file_uploader(
    "Upload P&L workbook (.xlsb or .xlsx)",
    type=["xlsb", "xlsx"],
    help="Upload the Europe SBU P&L workbook as .xlsb or .xlsx. The dashboard "
         "reads the 'Base Data' sheet (hierarchy, period, and revenue/cost "
         "measures) from this file, and every figure across all tabs — "
         "including Expense Structure — is computed live from it. "
         "Nothing is stored between sessions.",
)

# ----------------------------------------------------------------------------
# LANDING PAGE — shown until a file is uploaded
# ----------------------------------------------------------------------------
if uploaded is None:
    st.markdown(
        """
        <div class="landing-wrap">
            <div class="landing-card">
                <div class="landing-icon">📊</div>
                <h2>Europe SBU — P&amp;L Performance Dashboard</h2>
                <p><b>Please upload a P&amp;L (.xlsb or .xlsx) file to begin analysis.</b></p>
                <p>Use the uploader in the sidebar to load your workbook. Once
                uploaded, the Executive KPIs, Customer Group → Engagement →
                Program drilldown, margin analysis, monthly trends, and all
                other views will populate automatically.</p>
                <div class="landing-badges">
                    <span class="landing-badge">Executive KPI Cards</span>
                    <span class="landing-badge">Hierarchy Drilldown</span>
                    <span class="landing-badge">Revenue &amp; Margin Analysis</span>
                    <span class="landing-badge">Monthly Trends</span>
                    <span class="landing-badge">Expense Structure</span>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

try:
    df_raw = load_uploaded_file(uploaded.getvalue(), uploaded.name)
    st.sidebar.success(f"Loaded **{uploaded.name}** — {len(df_raw):,} rows")
except Exception as e:
    st.sidebar.error(f"Could not read file: {e}")
    st.markdown(
        f"""
        <div class="landing-wrap">
            <div class="landing-card">
                <div class="landing-icon">⚠️</div>
                <h2>Couldn't read that file</h2>
                <p><b>Please upload a P&amp;L (.xlsb or .xlsx) file to begin analysis.</b></p>
                <p>{e}</p>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

# ----------------------------------------------------------------------------
# SIDEBAR — FILTERS
# ----------------------------------------------------------------------------
st.sidebar.markdown("---")
st.sidebar.markdown("## 🔎 Filters")

# Period filter -----------------------------------------------------------
period_lookup = (
    df_raw[["Period", "Period Label", "_period_sort"]]
    .drop_duplicates()
    .sort_values("_period_sort")
)
all_periods = period_lookup["Period"].tolist()
period_label_map = dict(zip(period_lookup["Period"], period_lookup["Period Label"]))

sel_periods = st.sidebar.multiselect(
    "Period (Month / Fiscal Year)",
    options=all_periods,
    default=all_periods,
    format_func=lambda p: period_label_map.get(p, p),
)
if not sel_periods:
    sel_periods = all_periods

# Org filters ---------------------------------------------------------------
def multi(label, col):
    opts = sorted(df_raw[col].unique().tolist())
    return st.sidebar.multiselect(label, opts, default=opts)

sel_ibu = multi("IBU Name", "IBU Name")
sel_sl = multi("Service Line", "Service Line Description")

def cascading_multiselect(label, options, key):
    """A multiselect whose stored selection is safely re-clamped whenever
    its option list shrinks because of an upstream (parent-level) filter
    change — avoids the 'value not in options' error and resets to
    'select all' when the previous choice no longer applies."""
    if key not in st.session_state:
        st.session_state[key] = list(options)
    else:
        kept = [v for v in st.session_state[key] if v in options]
        st.session_state[key] = kept if kept else list(options)
    return st.sidebar.multiselect(label, options, key=key)


st.sidebar.markdown("#### Hierarchy filter")
cg_opts = sorted(df_raw["Customer Group Description"].unique().tolist())
sel_cg = cascading_multiselect("Customer Group", cg_opts, "sel_cg_filter")

eng_opts = sorted(df_raw.loc[df_raw["Customer Group Description"].isin(sel_cg), "Engagement Name"].unique().tolist())
sel_eng = cascading_multiselect("Engagement Name", eng_opts, "sel_eng_filter")

prog_opts = sorted(df_raw.loc[df_raw["Engagement Name"].isin(sel_eng), "Program Name"].unique().tolist())
sel_prog = cascading_multiselect("Program Name", prog_opts, "sel_prog_filter")

if st.sidebar.button("↺ Reset all filters", use_container_width=True):
    for k in ["sel_cg_filter", "sel_eng_filter", "sel_prog_filter"]:
        st.session_state.pop(k, None)
    st.rerun()

# Apply filters ---------------------------------------------------------------
df = df_raw[
    df_raw["Period"].isin(sel_periods)
    & df_raw["IBU Name"].isin(sel_ibu)
    & df_raw["Service Line Description"].isin(sel_sl)
    & df_raw["Customer Group Description"].isin(sel_cg)
    & df_raw["Engagement Name"].isin(sel_eng)
    & df_raw["Program Name"].isin(sel_prog)
].copy()

if df.empty:
    st.warning("No data matches the current filters — widen your selection in the sidebar.")
    st.stop()

# Previous-period comparison slice (same number of periods, immediately preceding)
sorted_all = period_lookup["Period"].tolist()
sel_sorted = [p for p in sorted_all if p in sel_periods]
n = len(sel_sorted)
first_idx = sorted_all.index(sel_sorted[0])
prev_periods = sorted_all[max(0, first_idx - n):first_idx]
df_prev = df_raw[
    df_raw["Period"].isin(prev_periods)
    & df_raw["IBU Name"].isin(sel_ibu)
    & df_raw["Service Line Description"].isin(sel_sl)
    & df_raw["Customer Group Description"].isin(sel_cg)
    & df_raw["Engagement Name"].isin(sel_eng)
    & df_raw["Program Name"].isin(sel_prog)
].copy()

kpi_now = aggregate_kpis(df)
kpi_prev = aggregate_kpis(df_prev) if not df_prev.empty else {k: 0 for k in kpi_now}

# ----------------------------------------------------------------------------
# HEADER
# ----------------------------------------------------------------------------
period_range_txt = (
    f"{period_label_map.get(sel_sorted[0], sel_sorted[0])} → {period_label_map.get(sel_sorted[-1], sel_sorted[-1])}"
    if sel_sorted else "—"
)
st.markdown(
    f"""
    <div class="dash-header">
        <h1>📊 Europe SBU — P&amp;L Performance Dashboard</h1>
        <p>Period in view: <b>{period_range_txt}</b> &nbsp;|&nbsp;
        {len(sel_cg)} customer group(s) · {len(sel_eng)} engagement(s) · {len(sel_prog)} program(s) &nbsp;|&nbsp;
        {len(df):,} project-month records</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ----------------------------------------------------------------------------
# KPI ROW
# ----------------------------------------------------------------------------
def delta_html(now, prev, positive_good=True, is_pct=False):
    if prev == 0:
      return ""
    d = now - prev
    d_pct = (d / abs(prev)) * 100 if prev != 0 else 0
    good = (d >= 0) if positive_good else (d <= 0)
    cls = "kpi-delta-pos" if good else "kpi-delta-neg"
    arrow = "▲" if d >= 0 else "▼"
    unit = "pts" if is_pct else "%"
    val = f"{abs(d):,.1f}" if is_pct else f"{abs(d_pct):,.1f}"
    return f'<span class="{cls}">{arrow} {val}{unit} vs prior period</span>'


kpi_defs = [
    ("Revenue", kpi_now["Revenue Total"], kpi_prev["Revenue Total"], money, True, False),
    ("Gross Margin", kpi_now["Gross Margin"], kpi_prev["Gross Margin"], money, True, False),
    ("Managed Margin", kpi_now["Managed Margin"], kpi_prev["Managed Margin"], money, True, False),
    ("Managed Margin %", kpi_now["Managed Margin %"], kpi_prev["Managed Margin %"], pct, True, True),
    ("Total Direct Cost", kpi_now["Total Direct Cost"], kpi_prev["Total Direct Cost"], money, False, False),
]

cols = st.columns(len(kpi_defs))
for c, (label, now_v, prev_v, fmt, pos_good, is_pct) in zip(cols, kpi_defs):
    with c:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">{label}</div>
                <div class="kpi-value">{fmt(now_v)}</div>
                {delta_html(now_v, prev_v, pos_good, is_pct)}
            </div>
            """,
            unsafe_allow_html=True,
        )

st.write("")

# ----------------------------------------------------------------------------
# GAUGE ROW (Sales / Margin / Profitability — echoes reference dashboard)
# ----------------------------------------------------------------------------
def gauge(value, ref, title, color, is_pct=False, max_hint=None):
    vmax = max_hint if max_hint else max(value, ref, 1) * 1.3
    fig = go.Figure(go.Indicator(
        mode="gauge+number+delta",
        value=value,
        number={
            "valueformat": ",.2s" if not is_pct else ",.1f",
            "prefix": "$" if not is_pct else "",
            "suffix": "%" if is_pct else ""
        },
        delta={"reference": ref, "valueformat": ",.1f"},
        title={"text": title, "font": {"size": 14, "color": PRIMARY_DARK}},
        gauge={
            "axis": {"range": [0, vmax], "tickfont": {"size": 9}},
            "bar": {"color": color},
            "bgcolor": "white",
            "borderwidth": 0,
            "threshold": {"line": {"color": ACCENT_RED, "width": 3}, "thickness": 0.8, "value": ref},
        },
    ))
    fig.update_layout(height=200, margin=dict(l=20, r=20, t=40, b=10), font_family=FONT_FAMILY)
    return fig


    # ---------------- Gauge Filter ----------------
# ---------------- Gauge Filters ----------------
f1, f2 = st.columns(2)

with f1:
    gauge_group = st.selectbox(
        "Customer Group",
        ["Overall"] + sorted(df["Customer Group Description"].dropna().unique()),
        key="gauge_filter"
    )

with f2:
    gauge_service = st.selectbox(
        "Service Line",
        ["Overall"] + sorted(df["Service Line Description"].dropna().unique()),
        key="gauge_service_filter"
    )

# Apply filters
gauge_df = df.copy()
gauge_prev_df = df_prev.copy()

if gauge_group != "Overall":
    gauge_df = gauge_df[gauge_df["Customer Group Description"] == gauge_group]
    gauge_prev_df = gauge_prev_df[
        gauge_prev_df["Customer Group Description"] == gauge_group
    ]

if gauge_service != "Overall":
    gauge_df = gauge_df[gauge_df["Service Line Description"] == gauge_service]
    gauge_prev_df = gauge_prev_df[
        gauge_prev_df["Service Line Description"] == gauge_service
    ]

gauge_now = aggregate_kpis(gauge_df)

if len(gauge_prev_df):
    gauge_prev = aggregate_kpis(gauge_prev_df)
else:
    gauge_prev = {k: 0 for k in gauge_now}


gc1, gc2, gc3 = st.columns(3)

with gc1:
    st.plotly_chart(
        gauge(
            gauge_now["Revenue Total"],
            gauge_prev["Revenue Total"],
            "Revenue",
            PRIMARY
        ),
        use_container_width=True
    )

with gc2:
    st.plotly_chart(
        gauge(
            gauge_now["Managed Margin"],
            gauge_prev["Managed Margin"],
            "Managed Margin",
            ACCENT_PURPLE
        ),
        use_container_width=True
    )

with gc3:
    st.plotly_chart(
        gauge(
            gauge_now["Managed Margin %"],
            gauge_prev["Managed Margin %"],
            "Profitability %",
            PRIMARY_DARK,
            is_pct=True,
            max_hint=100
        ),
        use_container_width=True
    )
# ----------------------------------------------------------------------------
# TABS
# ----------------------------------------------------------------------------
tab_overview, tab_drill, tab_expense, tab_data = st.tabs(
    ["📈 Overview & Dynamics", "🧭 Hierarchy Drilldown", "📑 Expense Structure", "📋 Data Explorer"]
)

# =============================================================================
# TAB 1 — OVERVIEW & DYNAMICS
# =============================================================================
with tab_overview:
    # ---- Dynamics of Revenue, Cost & Margin — by Quarter (month-level) ---
    section_title("Dynamics of Revenue, Cost & Margin by Quarter")

    import re

    # ==========================================================
    # Filters
    # ==========================================================
    f1, f2 = st.columns(2)

    with f1:
        sel_cg_graph = st.selectbox(
            "Customer Group",
            ["Overall"] + sorted(df["Customer Group Description"].dropna().unique()),
            key="graph_customer_group",
        )

    with f2:
        sel_sl_graph = st.selectbox(
            "Service Line",
            ["Overall"] + sorted(df["Service Line Description"].dropna().unique()),
            key="graph_service_line",
        )

    # Apply filters
    graph_df = df.copy()

    if sel_cg_graph != "Overall":
        graph_df = graph_df[
            graph_df["Customer Group Description"] == sel_cg_graph
        ]

    if sel_sl_graph != "Overall":
        graph_df = graph_df[
            graph_df["Service Line Description"] == sel_sl_graph
        ]

    # ==========================================================
    def _qtr_sort_key(q: str):
        m = re.match(r"Q(\d)'?(\d+)", str(q).strip())
        if not m:
            return (0, 0)
        qtr_num, yr = int(m.group(1)), int(m.group(2))
        return (yr, qtr_num)

    if "Qtr" in graph_df.columns:

        qtr_opts = sorted(
            graph_df["Qtr"].dropna().unique().tolist(),
            key=_qtr_sort_key,
        )

        sel_qtr = st.selectbox(
            "Select Quarter",
            options=["Overall (All Quarters)"] + qtr_opts,
            index=0,
            key="qtr_dynamics_select",
        )

        qdf = (
            graph_df
            if sel_qtr == "Overall (All Quarters)"
            else graph_df[graph_df["Qtr"] == sel_qtr]
        )

        qmonthly = (
            qdf.groupby(
                ["Period", "Period Label", "_period_sort"],
                as_index=False,
            )[
                [
                    "Revenue Total",
                    "Total Direct Cost",
                    "Gross Margin",
                    "Managed Margin",
                    "SG&A",
                ]
            ]
            .sum()
            .sort_values("_period_sort")
        )

        qmonthly["Managed Margin %"] = (
            qmonthly["Managed Margin"]
            / qmonthly["Revenue Total"].replace(0, pd.NA)
            * 100
        ).fillna(0)

        fig_q = go.Figure()

        # Revenue
        fig_q.add_bar(
            x=qmonthly["Period Label"],
            y=qmonthly["Revenue Total"],
            name="Revenue",
            marker_color=ACCENT_GREEN_LIGHT,
            text=[
                f"${v/1_000_000:.2f}M"
                for v in qmonthly["Revenue Total"]
            ],
            textposition="outside",
            textfont=dict(
                size=14,
                color="#2B2B2B",
                family="Arial",
            ),
            cliponaxis=False,
        )

        # Margin %
        fig_q.add_trace(
            go.Scatter(
                x=qmonthly["Period Label"],
                y=qmonthly["Managed Margin %"],
                name="Margin %",
                mode="lines+markers+text",
                yaxis="y2",
                line=dict(color=PRIMARY_DARK, width=3),
                marker=dict(size=8),
                text=[
                    f"{v:.1f}%"
                    for v in qmonthly["Managed Margin %"]
                ],
                textposition="top center",
                textfont=dict(
                    size=14,
                    color="#2B2B2B",
                    family="Arial",
                ),
            )
        )

        fig_q.update_layout(
            barmode="group",
            template=PLOTLY_TEMPLATE,
            height=430,
            font_family=FONT_FAMILY,
            yaxis=dict(title="Amount in $"),
            yaxis2=dict(
                title="Margin %",
                overlaying="y",
                side="right",
                showgrid=False,
            ),
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                x=0,
            ),
            margin=dict(
                l=10,
                r=10,
                t=40,
                b=10,
            ),
        )

        st.plotly_chart(fig_q, use_container_width=True)

    else:
        st.info(
            "No **Qtr** column found in the uploaded Base Data, so the quarterly view can't be built."
        )

    # ==========================================================
    # Revenue & Margin % by Customer Group
    # ==========================================================
    col1 = st.container()

    with col1:

        section_title("Revenue & Margin % by Customer Group")

        # Service Line Filter
        sel_hls = st.selectbox(
            "Service Line",
            ["Overall"] + sorted(df["Service Line Description"].dropna().unique()),
            key="customer_group_hls",
        )

        # Apply filter
        cg_df = df.copy()

        if sel_hls != "Overall":
            cg_df = cg_df[
                cg_df["Service Line Description"] == sel_hls
            ]

        # Summary table
        cg_tbl = (
            cg_df.groupby(
                "Customer Group Description",
                as_index=False,
            )[["Revenue Total", "Managed Margin"]]
            .sum()
            .sort_values(
                "Revenue Total",
                ascending=False,
            )
        )

        cg_tbl["Managed Margin %"] = (
            cg_tbl["Managed Margin"]
            / cg_tbl["Revenue Total"].replace(0, pd.NA)
            * 100
        ).fillna(0)

        fig2 = go.Figure()

        # Revenue bars
        fig2.add_bar(
            x=cg_tbl["Customer Group Description"],
            y=cg_tbl["Revenue Total"],
            name="Revenue",
            marker_color=PRIMARY,
            text=cg_tbl["Revenue Total"].apply(
                lambda x: f"${x/1e6:.2f}M"
            ),
            textposition="outside",
            textfont=dict(
                size=15,
                color="#303030",
                family="Arial",
            ),
            cliponaxis=False,
        )

        # Margin % line
        fig2.add_trace(
            go.Scatter(
                x=cg_tbl["Customer Group Description"],
                y=cg_tbl["Managed Margin %"],
                name="Managed Margin %",
                mode="lines+markers+text",
                yaxis="y2",
                line=dict(
                    color=ACCENT_GREEN,
                    width=3,
                ),
                marker=dict(size=8),
                text=[
                    f"{v:.1f}%"
                    for v in cg_tbl["Managed Margin %"]
                ],
                textposition="top center",
                textfont=dict(
                    size=15,
                    color="#303030",
                    family="Arial",
                ),
            )
        )

        fig2.update_layout(
            template=PLOTLY_TEMPLATE,
            height=430,
            font_family=FONT_FAMILY,
            barmode="group",
            yaxis=dict(title="Revenue in $"),
            yaxis2=dict(
                title="Managed Margin %",
                overlaying="y",
                side="right",
                showgrid=False,
            ),
            margin=dict(
                l=10,
                r=10,
                t=10,
                b=10,
            ),
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                x=0,
            ),
        )

        st.plotly_chart(fig2, use_container_width=True)

# =============================================================================
# TAB 2 — THREE-LEVEL HIERARCHY DRILLDOWN
# =============================================================================
with tab_drill:
    section_title("Customer Group → Engagement → Program  |  Interactive Drilldown")
    

    view_mode = st.radio(
        "Drilldown view",
        ["Treemap (click a box to zoom in / breadcrumb to zoom out)", "Sunburst", "Guided cascade (pick each level)"],
        horizontal=True,
    )

    metric_choice = st.selectbox(
        "Size / value metric",
        ["Revenue Total", "Managed Margin", "Gross Margin", "Contribution Margin"],
        index=0,
    )

    hdf = df.groupby(
    ["Service Line Description"] + HIERARCHY,
    as_index=False
   )[["Revenue Total", "Managed Margin", "Gross Margin", "Contribution Margin"]].sum()
    hdf["Managed Margin %"] = (hdf["Managed Margin"] / hdf["Revenue Total"].replace(0, pd.NA) * 100).fillna(0)
    # Plotly treemap/sunburst need non-negative "values"; guard against negative metric sums
    hdf["_size"] = hdf[metric_choice].clip(lower=0.01)

    if view_mode.startswith("Treemap"):
        fig3 = px.treemap(
            hdf, path=[px.Constant("Europe SBU"), *HIERARCHY], values="_size",
            color="Managed Margin %", color_continuous_scale=["#E4572E", "#F2C14E", "#8CC63F", "#3F8F29"],
            hover_data={"Revenue Total": ":,.0f", "Managed Margin": ":,.0f", "Managed Margin %": ":.1f"},
        )
        fig3.update_layout(height=560, margin=dict(l=5, r=5, t=30, b=5), font_family=FONT_FAMILY)
        fig3.update_traces(
             texttemplate="%{label}<br>$%{value:.2s}",
             textinfo="text"
        )
        st.plotly_chart(fig3, use_container_width=True)
        st.caption("Click any box to zoom in one level; click the breadcrumb at the top to zoom back out.")

    elif view_mode.startswith("Sunburst"):
        fig3 = px.sunburst(
            hdf, path=HIERARCHY, values="_size",
            color="Managed Margin %", color_continuous_scale=["#E4572E", "#F2C14E", "#8CC63F", "#3F8F29"],
            hover_data={"Revenue Total": ":,.0f", "Managed Margin": ":,.0f", "Managed Margin %": ":.1f"},
        )
        fig3.update_layout(height=560, margin=dict(l=5, r=5, t=30, b=5), font_family=FONT_FAMILY)
        st.plotly_chart(fig3, use_container_width=True)
        st.caption("Click a ring segment to drill in; click the centre to step back out.")

    else:
        # Guided cascade -------------------------------------------------
        c0, c1, c2, c3 = st.columns(4)

        with c0:
            pick_sl = st.selectbox(
                "0️⃣ Service Line",
                ["(All)"] + sorted(hdf["Service Line Description"].unique())
            )

        lvl0 = hdf if pick_sl == "(All)" else hdf[hdf["Service Line Description"] == pick_sl]

        with c1:
            pick_cg = st.selectbox(
                "1️⃣ Customer Group",
                ["(All)"] + sorted(lvl0["Customer Group Description"].unique())
            )

        lvl1 = lvl0 if pick_cg == "(All)" else lvl0[lvl0["Customer Group Description"] == pick_cg]

        with c2:
            pick_eng = st.selectbox(
                "2️⃣ Engagement Name",
                ["(All)"] + sorted(lvl1["Engagement Name"].unique())
            )

        lvl2 = lvl1 if pick_eng == "(All)" else lvl1[lvl1["Engagement Name"] == pick_eng]

        with c3:
            pick_prog = st.selectbox(
                "3️⃣ Program Name",
                ["(All)"] + sorted(lvl2["Program Name"].unique())
            )

        lvl3 = lvl2 if pick_prog == "(All)" else lvl2[lvl2["Program Name"] == pick_prog]
        crumbs = " › ".join([x for x in [pick_cg, pick_eng, pick_prog] if x != "(All)"]) or "Europe SBU (all)"
        st.markdown(f'<div class="breadcrumb">📍 Viewing: <b>{crumbs}</b></div>', unsafe_allow_html=True)

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Revenue", money(lvl3["Revenue Total"].sum()))
        k2.metric("Gross Margin", money(lvl3["Gross Margin"].sum()))
        k3.metric("Managed Margin", money(lvl3["Managed Margin"].sum()))
        rev_sum = lvl3["Revenue Total"].sum()
        mm_pct = (lvl3["Managed Margin"].sum() / rev_sum * 100) if rev_sum else 0
        k4.metric("Managed Margin %", pct(mm_pct))

        # Determine the next level to break down by
        if pick_prog != "(All)":
            next_level, next_df = None, None
        elif pick_eng != "(All)":
            next_level, next_df = "Program Name", lvl3
        elif pick_cg != "(All)":
            next_level, next_df = "Engagement Name", lvl3
        else:
            next_level, next_df = "Customer Group Description", lvl3

        if next_level:
            bar_df = next_df.groupby(next_level, as_index=False)[
               ["Revenue Total", "Managed Margin"]
            ].sum()

            bar_df["Managed Margin %"] = (
                  bar_df["Managed Margin"]
                  / bar_df["Revenue Total"].replace(0, pd.NA)
                  * 100
            ).fillna(0)

            fig4 = go.Figure()

            fig4.add_bar(
    x=bar_df[next_level],
    y=bar_df["Revenue Total"],
    name="Revenue in $",
    marker_color=PRIMARY,
    text=[f"${v/1_000_000:.2f}M" for v in bar_df["Revenue Total"]],
    textposition="outside",
    textfont=dict(size=13, color="black"),
    cliponaxis=False
)

            fig4.add_trace(
    go.Scatter(
        x=bar_df[next_level],
        y=bar_df["Managed Margin %"],
        name="Managed Margin %",
        mode="lines+markers+text",
        yaxis="y2",
        line=dict(color=ACCENT_GREEN, width=3),
        marker=dict(size=8),
        text=[f"{v:.1f}%" for v in bar_df["Managed Margin %"]],
        textposition="top center",
        textfont=dict(size=13, color="black"),
    )
)

            fig4.update_layout(
                template=PLOTLY_TEMPLATE,
                barmode="group",
                height=450,
                yaxis=dict(title="Revenue in $"),
                yaxis2=dict(
                 title="Managed Margin %",
                 overlaying="y",
                 side="right",
                 showgrid=False,
                ),
                  title=f"Breakdown by {next_level}",
            )
            
            st.plotly_chart(fig4, use_container_width=True)
        else:
            st.info("You've drilled to a single Program — this is the lowest level of the hierarchy.")

        with st.expander("📄 Show underlying rows for this selection"):
            mask = pd.Series(True, index=df.index)
            if pick_cg != "(All)":
                mask &= df["Customer Group Description"] == pick_cg
            if pick_eng != "(All)":
                mask &= df["Engagement Name"] == pick_eng
            if pick_prog != "(All)":
                mask &= df["Program Name"] == pick_prog
            st.dataframe(
                df[mask],
                use_container_width=True, height=300,
            )
    # =============================================================================
    # Monthly Revenue & Managed Margin % Trend
    # =============================================================================
    st.markdown("####")
    section_title("Monthly Revenue & Managed Margin % Trend")

    g1, g2, g3, g4 = st.columns(4)

    trend_df = df.copy()

    # -------------------------------------------------------------
    # Service Line Filter
    # -------------------------------------------------------------
    with g1:
        trend_service = st.selectbox(
            "Service Line",
            ["Overall"] + sorted(df["Service Line Description"].dropna().unique()),
            key="trend_service"
        )

    if trend_service != "Overall":
        trend_df = trend_df[
            trend_df["Service Line Description"] == trend_service
        ]

    # -------------------------------------------------------------
    # Quarter Filter
    # -------------------------------------------------------------
    with g2:
        trend_qtr = st.selectbox(
            "Quarter",
            ["Overall"] + sorted(trend_df["Qtr"].dropna().unique()),
            key="trend_quarter"
        )

    if trend_qtr != "Overall":
        trend_df = trend_df[
            trend_df["Qtr"] == trend_qtr
        ]

    # -------------------------------------------------------------
    # Engagement Filter
    # -------------------------------------------------------------
    with g3:
        trend_eng = st.selectbox(
            "Engagement Name",
            ["Overall"] + sorted(trend_df["Engagement Name"].dropna().unique()),
            key="trend_engagement"
        )

    if trend_eng != "Overall":
        trend_df = trend_df[
            trend_df["Engagement Name"] == trend_eng
        ]

    # -------------------------------------------------------------
    # Program Filter
    # -------------------------------------------------------------
    with g4:
        trend_prog = st.selectbox(
            "Program Name",
            ["Overall"] + sorted(trend_df["Program Name"].dropna().unique()),
            key="trend_program"
        )

    if trend_prog != "Overall":
        trend_df = trend_df[
            trend_df["Program Name"] == trend_prog
        ]

    # -------------------------------------------------------------
    # Monthly Aggregation
    # -------------------------------------------------------------
    monthly = (
        trend_df.groupby(
            ["Period", "Period Label", "_period_sort"],
            as_index=False
        )[["Revenue Total", "Managed Margin"]]
        .sum()
        .sort_values("_period_sort")
    )

    monthly["Managed Margin %"] = (
        monthly["Managed Margin"]
        / monthly["Revenue Total"].replace(0, pd.NA)
        * 100
    ).fillna(0)

    fig_month = go.Figure()

    fig_month.add_bar(
        x=monthly["Period Label"],
        y=monthly["Revenue Total"],
        name="Revenue in $",
        marker_color=PRIMARY,
        text=[f"${v/1_000_000:.2f}M" for v in monthly["Revenue Total"]],
        textposition="outside",
        textfont=dict(size=13, color="black"),
        cliponaxis=False,
    )

    fig_month.add_trace(
        go.Scatter(
            x=monthly["Period Label"],
            y=monthly["Managed Margin %"],
            name="Managed Margin %",
            mode="lines+markers+text",
            yaxis="y2",
            line=dict(color=ACCENT_GREEN, width=3),
            marker=dict(size=8),
            text=[f"{v:.1f}%" for v in monthly["Managed Margin %"]],
            textposition="top center",
            textfont=dict(size=13, color="black"),
        )
    )

    fig_month.update_layout(
        template=PLOTLY_TEMPLATE,
        height=450,
        barmode="group",
        font_family=FONT_FAMILY,
        yaxis=dict(title="Revenue in $"),
        yaxis2=dict(
            title="Managed Margin %",
            overlaying="y",
            side="right",
            showgrid=False,
        ),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.02,
            x=0,
        ),
        margin=dict(l=10, r=10, t=40, b=10),
    )

    st.plotly_chart(fig_month, use_container_width=True)

    st.markdown("####")
    section_title("Hierarchy Summary Table")

    tbl = hdf.drop(columns="_size").sort_values("Revenue Total", ascending=False)

    def _rdylgn_heatmap(series, vmin=-20, vmax=40):
        span = (vmax - vmin) or 1
        styles = []
        for v in series:
            t = 0.0 if pd.isna(v) else max(0.0, min(1.0, (v - vmin) / span))
            if t < 0.5:
                u = t / 0.5
                r = 214 + (255 - 214) * u
                g = 47 + (255 - 47) * u
                b = 39 + (191 - 39) * u
            else:
                u = (t - 0.5) / 0.5
                r = 255 + (26 - 255) * u
                g = 255 + (152 - 255) * u
                b = 191 + (80 - 191) * u
            styles.append(f"background-color: rgb({r:.0f},{g:.0f},{b:.0f})")
        return styles

    st.dataframe(
        tbl.style.format({
            "Revenue Total": "{:,.0f}",
            "Managed Margin": "{:,.0f}",
            "Gross Margin": "{:,.0f}",
            "Contribution Margin": "{:,.0f}",
            "Managed Margin %": "{:.1f}%"
        }).apply(
            _rdylgn_heatmap,
            subset=["Managed Margin %"]
        ),
        use_container_width=True,
        height=380,
    )
# =============================================================================
# TAB 3 — EXPENSE STRUCTURE  (re-derived live from the Base Data sheet)
# =============================================================================
with tab_expense:
    section_title("Expense Structure")

    pnl_data, read_error = None, None
    try:
        pnl_data = build_pnl_summary_from_base(df)
    except Exception as e:
        read_error = str(e)

    if pnl_data is not None:
        st.caption(
            f"Every figure on this tab is computed live from the **Base Data** sheet of "
            f"**{uploaded.name}**, re-aggregated by month and respecting the filters "
            f"currently applied in the sidebar."
        )
    else:
        st.info(
            "There isn't enough Base Data to build the Expense Structure view yet."
            + (f"\n\n_Couldn't compute this tab: {read_error}_" if read_error else "")
        )

    if pnl_data is not None:
        PNL_SUMMARY_MONTHS = pnl_data.pop("_months_in_order")
        labels_order = [lbl for _, lbl, _ in PNL_SUMMARY_ROW_MAP if lbl in pnl_data]
        row_highlight = {lbl: hl for _, lbl, hl in PNL_SUMMARY_ROW_MAP}

        # ---- Cost-only line items for the bar chart (exclude revenue rows
        # and subtotal/margin rows so nothing is double-counted) -----------
        _exclude = {}
        cost_labels = [l for l in labels_order if l not in _exclude]
        exp_df = pd.DataFrame({
            "Expense Category": cost_labels,
            "Amount": [pnl_data[l]["Grand Total"] for l in cost_labels],
        })
        exp_df = exp_df[exp_df["Amount"] != 0].sort_values("Amount", ascending=True)

        col1, col2 = st.columns([1.4, 1])
        with col1:
            section_title("Structure of Expenses (from Base Data)")
            fig5 = px.bar(
                exp_df, x="Amount", y="Expense Category", orientation="h",
                color="Amount", color_continuous_scale=["#F7C59F", "#E4572E"],
                text=exp_df["Amount"].map(lambda v: money(v)),
            )
            fig5.update_layout(template=PLOTLY_TEMPLATE, height=560, font_family=FONT_FAMILY,
                                margin=dict(l=10, r=10, t=30, b=10), coloraxis_showscale=False)
            fig5.update_traces(textposition="outside")
            st.plotly_chart(fig5, use_container_width=True)

        with col2:
            section_title("P&L Bridge: Revenue → Managed Margin")
            waterfall = go.Figure(go.Waterfall(
                orientation="v",
                measure=["absolute", "relative", "total", "relative", "total"],
                x=["Revenue", "– Total Direct Cost", "Gross Margin", "– SG&A", "Managed Margin"],
                y=[
                    pnl_data.get("Revenue Total", {}).get("Grand Total", 0),
                    -pnl_data.get("Total Direct Cost", {}).get("Grand Total", 0),
                    0,
                    -pnl_data.get("SG&A", {}).get("Grand Total", 0),
                    0,
                ],
                connector={"line": {"color": NEUTRAL_GREY}},
                decreasing={"marker": {"color": ACCENT_RED}},
                increasing={"marker": {"color": ACCENT_GREEN_LIGHT}},
                totals={"marker": {"color": PRIMARY}},
            ))
            waterfall.update_layout(template=PLOTLY_TEMPLATE, height=430, font_family=FONT_FAMILY,
                                     margin=dict(l=10, r=10, t=10, b=10), showlegend=False)
            st.plotly_chart(waterfall, use_container_width=True)

# ---- Monthly trend charts for a handful of key highlighted rows --
    st.markdown("####")
    section_title("📈 Monthly Trends — Key Highlighted Rows")
    st.caption(
       "The core P&L bridge rows shown here, computed live from Base Data, "
       "sub-sheet — Revenue Total, Contribution Margin, Total Direct Cost, Gross Margin, "
       "SG&A and Managed Margin — plotted month by month straight from the sheet, in the "
       "same colour each row is highlighted with in the source."
    )

# -------------------------------------------------------
# Service Line Filter
# -------------------------------------------------------
    sel_sl_trend = st.selectbox(
       "Service Line",
       ["Overall"] + sorted(df["Service Line Description"].dropna().unique()),
       key="trend_service_line"
    )

    trend_df = df.copy()

    if sel_sl_trend != "Overall":
       trend_df = trend_df[
         trend_df["Service Line Description"] == sel_sl_trend
        ]

# Rebuild P&L summary for selected Service Line
    pnl_data = build_pnl_summary_from_base(trend_df)

    PNL_SUMMARY_MONTHS = pnl_data["_months_in_order"]

# -------------------------------------------------------
# Add Managed Margin % to pnl_data
# -------------------------------------------------------
    mm_pct = {}

    for month in PNL_SUMMARY_MONTHS:
        revenue = pnl_data["Revenue Total"][month]
        managed = pnl_data["Managed Margin"][month]

        mm_pct[month] = (managed / revenue * 100) if revenue else 0

    grand_rev = pnl_data["Revenue Total"]["Grand Total"]
    grand_mm = pnl_data["Managed Margin"]["Grand Total"]

    mm_pct["Grand Total"] = (grand_mm / grand_rev * 100) if grand_rev else 0

    pnl_data["Managed Margin %"] = mm_pct
    row_highlight["Managed Margin %"] = "blue"

    def _hex_to_rgba(hex_color: str, alpha: float) -> str:
        h = hex_color.lstrip("#")
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return f"rgba({r},{g},{b},{alpha})"

    KEY_TREND_LABELS = [
        "Revenue Total",
        "Contribution Margin",
        "Total Direct Cost",
        "Gross Margin",
        "SG&A",
        "Managed Margin",
        "Managed Margin %",
    ]

    key_trend_rows = [
        (l, row_highlight[l])
        for l in KEY_TREND_LABELS
        if l in pnl_data
    ]

    n_cols = 3

    for row_start in range(0, len(key_trend_rows), n_cols):

        chunk = key_trend_rows[row_start:row_start+n_cols]

        cols_ui = st.columns(len(chunk))

        for c, (label, hl) in zip(cols_ui, chunk):

            color = HIGHLIGHT_COLORS[hl]

            with c:

                trend_fig = go.Figure()

                if label == "Managed Margin %":
                    yvals = [pnl_data[label][m] for m in PNL_SUMMARY_MONTHS]
                    ytitle = "Percentage"
                    tickfmt = ".1f"
                else:
                    yvals = [
                        pnl_data[label][m] / 1_000_000
                        for m in PNL_SUMMARY_MONTHS
                    ]
                    ytitle = "Amount (Million $)"
                    tickfmt = ",.1f"

                trend_fig.add_trace(
                    go.Scatter(
                        x=PNL_SUMMARY_MONTHS,
                        y=yvals,
                        mode="lines+markers",
                        line=dict(color=color, width=3),
                        marker=dict(size=6, color=color),
                        fill="tozeroy",
                        fillcolor=_hex_to_rgba(color, 0.15),
                    )
                )

                trend_fig.update_layout(
                    title=dict(
                        text=label,
                        font=dict(size=13, color=PRIMARY_DARK),
                    ),
                    template=PLOTLY_TEMPLATE,
                    height=220,
                    font_family=FONT_FAMILY,
                    margin=dict(l=10, r=10, t=32, b=10),
                    showlegend=False,
                )

                trend_fig.update_yaxes(
                    title=ytitle,
                    tickformat=tickfmt,
                )

                st.plotly_chart(
                    trend_fig,
                    use_container_width=True,
                )

# ---- Full monthly detail table, straight from the sheet ----------
    st.markdown("####")
    section_title("Monthly P&L Detail (from Base Data)")
    st.caption(
        "Every P&L line item below, re-aggregated by month from Base Data, "
        "with the values as they appear in that sheet. Rows shaded to match the colour "
        "each row is highlighted with in the source."
    )

# -------------------------------------------------------
# Service Line Filter
# -------------------------------------------------------
    sel_sl_pnl = st.selectbox(
        "Service Line",
        ["Overall"] + sorted(df["Service Line Description"].dropna().unique()),
        key="expense_service_line"
    )

    expense_df = df.copy()

    if sel_sl_pnl != "Overall":
        expense_df = expense_df[
            expense_df["Service Line Description"] == sel_sl_pnl
    ]

# Build P&L summary using filtered data
    pnl_data = build_pnl_summary_from_base(expense_df)

    PNL_SUMMARY_MONTHS = pnl_data["_months_in_order"]
    labels_order = [lbl for _, lbl, _ in PNL_SUMMARY_ROW_MAP if lbl in pnl_data]

    detail_tbl = pd.DataFrame(
        {m: [pnl_data[l][m] for l in labels_order] for m in PNL_SUMMARY_MONTHS},
        index=labels_order,
    )

    detail_tbl["Grand Total"] = [
        pnl_data[l]["Grand Total"] for l in labels_order
    ]

# -------------------------------------------------------
# Add Managed Margin % row
# -------------------------------------------------------
    mm_pct = []

    for month in PNL_SUMMARY_MONTHS:
        revenue = detail_tbl.loc["Revenue Total", month]
        managed_margin = detail_tbl.loc["Managed Margin", month]

        if revenue == 0:
            mm_pct.append(0)
        else:
            mm_pct.append((managed_margin / revenue) * 100)

    grand_revenue = detail_tbl.loc["Revenue Total", "Grand Total"]
    grand_managed_margin = detail_tbl.loc["Managed Margin", "Grand Total"]

    if grand_revenue == 0:
        grand_mm_pct = 0
    else:
        grand_mm_pct = (grand_managed_margin / grand_revenue) * 100

    detail_tbl.loc["Managed Margin %"] = mm_pct + [grand_mm_pct]

# Highlight Managed Margin % same as Revenue/Managed Margin
    row_highlight["Managed Margin %"] = "blue"

    detail_tbl.index.name = "P&L Line Item (from Base Data)"

    def _highlight_pnl_rows(row):
        hl = row_highlight.get(row.name)
        if not hl:
            return ["" for _ in row]
        bg = HIGHLIGHT_COLORS[hl]
        return [
            f"font-weight:700; background-color:{bg}; color:white;"
            for _ in row
        ]

    styled_tbl = (
        detail_tbl.style
        .format("{:,.0f}")
        .format(
            "{:.1f}%",
            subset=pd.IndexSlice[["Managed Margin %"], :]
        )
        .apply(_highlight_pnl_rows, axis=1)
    )

    st.dataframe(
        styled_tbl,
        use_container_width=True,
        height=min(760, 38 * (len(detail_tbl.index) + 1)),
    )

    st.caption(
        "🟦 Blue = Revenue Total / Managed Margin / Managed Margin % · "
        "🟪 Purple = Salary / Sub-Con / Sales & Marketing / G&A / SG&A totals · "
        "🔵 Cyan = Contribution Margin / Gross Margin · "
        "🟩 Green = Total Direct Cost — colour-coded to match the source workbook's convention."
    )

    csv_detail = detail_tbl.reset_index().to_csv(index=False).encode("utf-8")

    st.download_button(
        "⬇️ Download Expense Structure detail as CSV",
        data=csv_detail,
        file_name="europe_sbu_pnl_summary_detail.csv",
        mime="text/csv",
    )
# =============================================================================
# TAB 4 — DATA EXPLORER (+ upload reminder)
# =============================================================================
with tab_data:
    section_title("Filtered Data Explorer")
    st.caption(
        "This table reflects every sidebar filter currently applied. "
        "Use the uploader in the sidebar at any time to swap in a new P&L workbook "
        "(.xlsb or .xlsx) — the whole dashboard recalculates automatically."
    )

    default_cols = HIERARCHY + [
        "Period Label", "IBU Name", "Service Line Description",
        "Revenue Total", "Total Direct Cost", "Gross Margin", "SG&A", "Managed Margin",
    ]
    default_cols = [c for c in default_cols if c in df.columns]
    show_cols = st.multiselect(
        "Columns to display",
        options=list(df.columns),
        default=default_cols,
    )
    display_df = df[show_cols] if show_cols else df
    st.dataframe(display_df, use_container_width=True, height=420)

    csv_bytes = df.to_csv(index=False).encode("utf-8")
    st.download_button(
        "⬇️ Download filtered data as CSV",
        data=csv_bytes,
        file_name="europe_sbu_pnl_filtered.csv",
        mime="text/csv",
    )

st.markdown("---")
st.caption("Europe SBU P&L Dashboard · Built entirely on the Base Data sheet of your uploaded workbook · Upload a new file anytime from the sidebar.")
