"""
Cloud Kitchen PNL Dashboard — Streamlit App
==========================================
Python   : 3.10+
Packages : streamlit==1.57, pandas==3.0, plotly==6.7, openpyxl==3.1
Run      : streamlit run app.py
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from pathlib import Path

# ─────────────────────────────────────────────────────────────────────────────
# Page config
# ─────────────────────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Cloud Kitchen PNL",
    page_icon="🍽️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ─────────────────────────────────────────────────────────────────────────────
# Custom CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    /* Page background */
    [data-testid="stAppViewContainer"] { background: #f0f2f6; }
    [data-testid="stHeader"] { background: transparent; }

    /* Section banners */
    .banner {
        background: #1a1a2e; color: #fff;
        padding: 10px 20px; border-radius: 6px;
        font-size: 16px; font-weight: 700; letter-spacing: 1px;
        margin-bottom: 12px;
    }
    .sub-banner {
        background: #16213e; color: #e2b04a;
        padding: 7px 16px; border-radius: 4px;
        font-size: 14px; font-weight: 600; margin-bottom: 8px;
    }

    /* Metric cards */
    div[data-testid="stMetric"] {
        background: white; border-radius: 10px;
        padding: 12px 8px; box-shadow: 0 2px 8px rgba(0,0,0,.08);
        text-align: center;
    }
    div[data-testid="stMetricValue"] { font-size: 20px !important; color: #1a1a2e; }
    div[data-testid="stMetricLabel"] { font-size: 12px !important; color: #666; }

    /* Tab styling */
    .stTabs [data-baseweb="tab"] {
        font-size: 15px; font-weight: 600; padding: 8px 20px;
    }
    .stTabs [aria-selected="true"] { border-bottom: 3px solid #e2b04a !important; }

    /* Dataframe */
    [data-testid="stDataFrame"] { border-radius: 8px; overflow: hidden; }

    /* Filter expander */
    details summary { font-weight: 600; font-size: 14px; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# Data Loading — cached for performance (TTL=5 min for near-real-time refresh)
# ─────────────────────────────────────────────────────────────────────────────
MONTH_ORDER = ["Oct-2023", "Nov-2023", "Dec-2023", "Jan-2024", "Feb-2024", "Mar-2024"]
REV_BUCKET_ORDER = [
    "Below INR 15 lacs",
    "INR 15 to 25 lacs",
    "INR 25 to 35 lacs",
    "INR 35 to 45 lacs",
    "Above INR 45 lacs",
]
VAR_CAT_ORDER = ["(a) Var < 2%", "(b) Var 2% to 3%", "(c) Var 3% to 5%", "(d) Var > 5%"]


@st.cache_data(ttl=300, show_spinner="Loading data…")
def load_data(path: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name="Sheet 1 - stores", header=0)
    cols = raw.iloc[0].tolist()          # real header sits in row-0
    df = raw.iloc[1:].copy()
    df.columns = cols
    df = df.reset_index(drop=True)

    num_cols = [
        "ORDER COUNT", "CART SALES", "DISCOUNT", "NET REVENUE",
        "IDEAL FOOD COST", "GROSS MARGIN", "KITCHEN EBITDA", "VARIANCE",
    ]
    for c in num_cols:
        df[c] = pd.to_numeric(df[c], errors="coerce")

    # ── Derived metrics ──────────────────────────────────────────────────
    df["GM%"]       = (df["GROSS MARGIN"]   / df["NET REVENUE"] * 100).round(2)
    df["EBITDA%"]   = (df["KITCHEN EBITDA"] / df["NET REVENUE"] * 100).round(2)
    # Variance % = Variance / Ideal Food Cost (food wastage as % of food cost)
    df["VAR%"]      = (df["VARIANCE"] / df["IDEAL FOOD COST"] * 100).round(2)

    # ── Month ordering ────────────────────────────────────────────────────
    df["MONTH"] = pd.Categorical(df["MONTH"], categories=MONTH_ORDER, ordered=True)

    # ── Revenue buckets (in rupees; 1 lac = 100,000) ─────────────────────
    bins   = [0, 1_500_000, 2_500_000, 3_500_000, 4_500_000, float("inf")]
    labels = REV_BUCKET_ORDER
    df["REV_BUCKET"] = pd.cut(df["NET REVENUE"], bins=bins, labels=labels, right=False)

    # ── Variance category buckets ─────────────────────────────────────────
    vbins   = [0, 2, 3, 5, float("inf")]
    vlabels = VAR_CAT_ORDER
    df["VAR_CAT"] = pd.cut(df["VAR%"], bins=vbins, labels=vlabels, right=False)

    return df


# ── Locate file (works from project root or uploads folder) ─────────────────
_POSSIBLE = [
    Path("Kittchen_PNL_Data.xlsx"),
    Path("/mnt/user-data/uploads/Kittchen_PNL_Data.xlsx"),
]
DATA_PATH = next((str(p) for p in _POSSIBLE if p.exists()), None)

if DATA_PATH is None:
    st.error("❌ Could not find 'Kittchen_PNL_Data.xlsx'. Place it next to app.py.")
    st.stop()

df = load_data(DATA_PATH)

# ─────────────────────────────────────────────────────────────────────────────
# Helper: reindex to existing values only
# ─────────────────────────────────────────────────────────────────────────────
def ordered_months(frame: pd.DataFrame) -> list[str]:
    present = set(frame["MONTH"].dropna().astype(str).unique())
    return [m for m in MONTH_ORDER if m in present]


# ─────────────────────────────────────────────────────────────────────────────
# MAIN TABS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown(
    "<h2 style='margin:0 0 4px;color:#1a1a2e;'>🍽️ Cloud Kitchen PNL Dashboard</h2>",
    unsafe_allow_html=True,
)

tab1, tab2 = st.tabs(["📊  Dashboard 1 — Kitchen Level PNL", "📉  Dashboard 2 — Variance Level PNL"])


# ═════════════════════════════════════════════════════════════════════════════
# DASHBOARD 1  –  Kitchen Level PNL
# ═════════════════════════════════════════════════════════════════════════════
with tab1:
    st.markdown('<div class="banner">KITCHEN SNAPSHOT</div>', unsafe_allow_html=True)

    # ── Filters ──────────────────────────────────────────────────────────────
    with st.expander("🔍  Filters", expanded=True):
        fc1, fc2, fc3, fc4 = st.columns(4)

        with fc1:
            sel_store  = st.multiselect("Store",  sorted(df["STORE"].unique()),             placeholder="All")
            sel_month  = st.multiselect("Month",  MONTH_ORDER,                              placeholder="All")

        with fc2:
            sel_zone   = st.multiselect("Zone",   sorted(df["ZONE MAPPING"].unique()),      placeholder="All")
            sel_rcoh   = st.multiselect("Revenue Cohort", sorted(df["REVENUE COHORT"].unique()), placeholder="All")

        with fc3:
            sel_cmcoh  = st.multiselect("CM Cohort",      sorted(df["CM COHORT"].unique()), placeholder="All")
            sel_ecat   = st.multiselect("EBITDA Category",sorted(df["EBITDA CATEGORY"].unique()), placeholder="All")

        with fc4:
            sel_ecoh   = st.multiselect("EBITDA Cohort",  sorted(df["EBITDA COHORT"].unique()), placeholder="All")

        # Range sliders
        rng1, rng2, rng3 = st.columns(3)
        with rng1:
            emin, emax = float(df["KITCHEN EBITDA"].min()), float(df["KITCHEN EBITDA"].max())
            ebitda_rng = st.slider("EBITDA Range (₹)", emin, emax, (emin, emax), format="%.0f",
                                   key="ebitda_slider")
        with rng2:
            rmin, rmax = float(df["NET REVENUE"].min()), float(df["NET REVENUE"].max())
            rev_rng    = st.slider("Net Revenue Range (₹)", rmin, rmax, (rmin, rmax), format="%.0f",
                                   key="rev_slider")
        with rng3:
            gmin, gmax = float(df["GM%"].min()), float(df["GM%"].max())
            gm_rng     = st.slider("GM % Range", gmin, gmax, (gmin, gmax), format="%.1f%%",
                                   key="gm_slider")

    # ── Apply filters ─────────────────────────────────────────────────────────
    fdf = df.copy()
    if sel_store: fdf = fdf[fdf["STORE"].isin(sel_store)]
    if sel_month: fdf = fdf[fdf["MONTH"].isin(sel_month)]
    if sel_zone:  fdf = fdf[fdf["ZONE MAPPING"].isin(sel_zone)]
    if sel_rcoh:  fdf = fdf[fdf["REVENUE COHORT"].isin(sel_rcoh)]
    if sel_cmcoh: fdf = fdf[fdf["CM COHORT"].isin(sel_cmcoh)]
    if sel_ecat:  fdf = fdf[fdf["EBITDA CATEGORY"].isin(sel_ecat)]
    if sel_ecoh:  fdf = fdf[fdf["EBITDA COHORT"].isin(sel_ecoh)]

    fdf = fdf[
        fdf["KITCHEN EBITDA"].between(*ebitda_rng) &
        fdf["NET REVENUE"].between(*rev_rng) &
        fdf["GM%"].between(*gm_rng)
    ]

    # ── KPI cards ─────────────────────────────────────────────────────────────
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Kitchens",        fdf["STORE"].nunique())
    k2.metric("Cities",          fdf["CITY"].nunique())
    k3.metric("Net Revenue",     f"₹{fdf['NET REVENUE'].sum()/1e7:.2f} Cr")
    k4.metric("EBITDA",          f"₹{fdf['KITCHEN EBITDA'].sum()/1e7:.2f} Cr")
    k5.metric("Avg GM%",         f"{fdf['GM%'].mean():.1f}%")
    k6.metric("Avg EBITDA%",     f"{fdf['EBITDA%'].mean():.1f}%")

    st.markdown("<br>", unsafe_allow_html=True)

    # ── Kitchen Snapshot pivot table ──────────────────────────────────────────
    st.markdown('<div class="sub-banner">📋 Kitchen Snapshot — Monthly PNL</div>',
                unsafe_allow_html=True)
    st.caption("Each kitchen's Net Revenue (₹L), GM%, EBITDA (₹L), and EBITDA% per month.")

    months_present = ordered_months(fdf)
    rows = []
    for store, grp in fdf.groupby("STORE", sort=True):
        row = {
            "Store": store,
            "City":  grp["CITY"].iloc[0],
            "Zone":  grp["ZONE MAPPING"].iloc[0],
            "Status": grp["STATUS"].iloc[0],
        }
        for m in months_present:
            mg = grp[grp["MONTH"] == m]
            if not mg.empty:
                row[f"{m} | Net Rev (₹L)"] = round(mg["NET REVENUE"].sum() / 1e5, 1)
                row[f"{m} | GM%"]           = round(mg["GM%"].mean(), 1)
                row[f"{m} | EBITDA (₹L)"]  = round(mg["KITCHEN EBITDA"].sum() / 1e5, 1)
                row[f"{m} | EBITDA%"]       = round(mg["EBITDA%"].mean(), 1)
            else:
                for suffix in (" | Net Rev (₹L)", " | GM%", " | EBITDA (₹L)", " | EBITDA%"):
                    row[f"{m}{suffix}"] = None
        rows.append(row)

    snap_df = pd.DataFrame(rows)

    # Color EBITDA% column: green if positive, red if negative
    def color_ebitda_pct(val):
        if pd.isna(val): return ""
        return "color: #27ae60; font-weight:600" if val >= 0 else "color: #e74c3c; font-weight:600"

    ebitda_pct_cols = [c for c in snap_df.columns if "EBITDA%" in c]
    styled = snap_df.style.map(color_ebitda_pct, subset=ebitda_pct_cols).format(
        na_rep="—",
        formatter={c: "{:.1f}" for c in snap_df.select_dtypes("number").columns}
    )
    st.dataframe(styled, use_container_width=True, height=450)

    # ── Charts row 1 ─────────────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown('<div class="sub-banner">📈 Visual Insights</div>', unsafe_allow_html=True)

    ch1, ch2 = st.columns(2)
    with ch1:
        mo = (
            fdf.groupby("MONTH", observed=True, sort=True)
            .agg(Net_Revenue=("NET REVENUE", "sum"), EBITDA=("KITCHEN EBITDA", "sum"))
            .reset_index()
        )
        mo["MONTH"] = mo["MONTH"].astype(str)
        fig = px.bar(
            mo, x="MONTH", y=["Net_Revenue", "EBITDA"], barmode="group",
            title="Monthly Net Revenue vs EBITDA",
            color_discrete_map={"Net_Revenue": "#2c7be5", "EBITDA": "#e2b04a"},
        )
        fig.update_layout(height=360, legend_title="")
        st.plotly_chart(fig, use_container_width=True)

    with ch2:
        cg = (
            fdf.groupby("CITY")
            .agg(Net_Revenue=("NET REVENUE", "sum"), EBITDA_PCT=("EBITDA%", "mean"))
            .reset_index()
            .sort_values("Net_Revenue", ascending=False)
        )
        fig2 = px.bar(
            cg, x="CITY", y="Net_Revenue", color="EBITDA_PCT",
            title="Total Revenue by City  (colour = avg EBITDA%)",
            color_continuous_scale="RdYlGn", range_color=[-20, 50],
        )
        fig2.update_layout(height=360)
        st.plotly_chart(fig2, use_container_width=True)

    ch3, ch4 = st.columns(2)
    with ch3:
        ecat_grp = fdf.groupby(["MONTH", "EBITDA CATEGORY"], observed=True).size().reset_index(name="Count")
        ecat_grp["MONTH"] = ecat_grp["MONTH"].astype(str)
        fig3 = px.bar(
            ecat_grp, x="MONTH", y="Count", color="EBITDA CATEGORY", barmode="stack",
            title="Monthly Kitchen Count by EBITDA Category",
            color_discrete_map={"EBITDA +ve": "#27ae60", "EBITDA -ve": "#e74c3c"},
        )
        fig3.update_layout(height=360)
        st.plotly_chart(fig3, use_container_width=True)

    with ch4:
        rev_coh = (
            fdf.groupby("REVENUE COHORT")
            .agg(Avg_EBITDA_PCT=("EBITDA%", "mean"), Store_Count=("STORE", "nunique"))
            .reset_index()
        )
        fig4 = px.bar(
            rev_coh, x="REVENUE COHORT", y="Avg_EBITDA_PCT", color="Avg_EBITDA_PCT",
            text=rev_coh["Store_Count"].apply(lambda x: f"{x} kitchens"),
            title="Avg EBITDA% by Revenue Cohort",
            color_continuous_scale="RdYlGn", range_color=[-10, 40],
        )
        fig4.update_layout(height=360, showlegend=False)
        st.plotly_chart(fig4, use_container_width=True)

    # ── GM% trend line ────────────────────────────────────────────────────────
    gm_trend = (
        fdf.groupby(["MONTH", "ZONE MAPPING"], observed=True)
        ["GM%"].mean().reset_index()
    )
    gm_trend["MONTH"] = gm_trend["MONTH"].astype(str)
    fig5 = px.line(
        gm_trend, x="MONTH", y="GM%", color="ZONE MAPPING", markers=True,
        title="Avg GM% Trend by Zone Over Months",
        color_discrete_sequence=px.colors.qualitative.Set1,
    )
    fig5.update_layout(height=380)
    st.plotly_chart(fig5, use_container_width=True)


# ═════════════════════════════════════════════════════════════════════════════
# DASHBOARD 2  –  Variance Level PNL
# ═════════════════════════════════════════════════════════════════════════════
with tab2:
    st.markdown('<div class="banner">VARIANCE BY REVENUE CATEGORY</div>', unsafe_allow_html=True)
    st.caption(
        "Variance % = (Food Wastage / Ideal Food Cost) × 100. "
        "Use the filter below to focus on specific variance buckets."
    )

    # ── Top variance filter ───────────────────────────────────────────────────
    sel_var = st.multiselect(
        "✅  Variance Category",
        VAR_CAT_ORDER,
        default=VAR_CAT_ORDER,
        help="Multi-select variance buckets; tables update instantly.",
    )

    vdf = df[df["VAR_CAT"].isin(sel_var)].copy() if sel_var else df.copy()

    # ── Variance distribution summary ─────────────────────────────────────────
    vsum = (
        df.groupby("VAR_CAT", observed=False)
        .agg(Store_Months=("STORE", "count"), Avg_Var=("VAR%", "mean"))
        .reset_index()
    )
    sm1, sm2, sm3, sm4 = st.columns(4)
    for col, (_, row_) in zip([sm1, sm2, sm3, sm4], vsum.iterrows()):
        col.metric(
            str(row_["VAR_CAT"]),
            f"{int(row_['Store_Months'])} obs",
            f"avg {row_['Avg_Var']:.2f}%",
        )

    st.divider()

    # ─────────────────────────────────────────────────────────────────────────
    # Sub-dashboard 1 — Avg Variance % by Revenue Category × Month
    # ─────────────────────────────────────────────────────────────────────────
    st.markdown(
        '<div class="sub-banner">Sub-Dashboard 1 — Average Variance % of Kitchens '
        'under each Revenue Category</div>',
        unsafe_allow_html=True,
    )
    st.caption(
        "The tables summarise the average variance % on cart of the kitchens under "
        "revenue categories across months."
    )

    all_months = [m for m in MONTH_ORDER if m in df["MONTH"].cat.categories]

    # Pivot: rows = REV_BUCKET, cols = months
    var_pivot = (
        vdf.groupby(["REV_BUCKET", "MONTH"], observed=False)["VAR%"]
        .mean()
        .reset_index()
    )
    var_pivot["MONTH"] = var_pivot["MONTH"].astype(str)
    var_wide = var_pivot.pivot(index="REV_BUCKET", columns="MONTH", values="VAR%")
    var_wide.index = var_wide.index.astype(str)
    var_wide = var_wide.reindex(
        [r for r in REV_BUCKET_ORDER if r in var_wide.index],
    )
    var_wide = var_wide[[m for m in all_months if m in var_wide.columns]]

    # Grand total row
    grand_var = vdf.groupby("MONTH", observed=True)["VAR%"].mean()
    grand_var.index = grand_var.index.astype(str)
    grand_var_row = pd.DataFrame(
        [{m: grand_var.get(m) for m in all_months}],
        index=["Grand Total"],
    )
    var_display = pd.concat([var_wide, grand_var_row])

    def color_var(val):
        if pd.isna(val): return ""
        if val < 1.5:   return "background-color: #c7f0c7; color: #1a1a2e"
        elif val < 2.5: return "background-color: #fff3cd; color: #1a1a2e"
        elif val < 3.5: return "background-color: #ffd6a5; color: #1a1a2e"
        else:           return "background-color: #ffb3b3; color: #1a1a2e"

    styled_var = (
        var_display.style
        .format(lambda v: f"{v:.1f}%" if pd.notna(v) else "—")
        .map(color_var, subset=pd.IndexSlice[list(var_wide.index), :])
        .set_properties(**{"text-align": "center"})
        .set_table_styles([
            {"selector": "th", "props": [("background-color", "#1a1a2e"), ("color", "#fff"),
                                          ("font-weight", "bold"), ("text-align", "center")]},
            {"selector": "tr:last-child td", "props": [("font-weight", "bold"),
                                                         ("background-color", "#fef9e7")]},
        ])
    )
    st.dataframe(styled_var, use_container_width=True)

    # Chart
    var_chart = var_pivot[var_pivot["REV_BUCKET"].notna()]
    fig_v1 = px.line(
        var_chart, x="MONTH", y="VAR%", color="REV_BUCKET", markers=True,
        title="Avg Variance % by Revenue Category — Monthly Trend",
        color_discrete_sequence=px.colors.qualitative.Set2,
    )
    fig_v1.update_layout(height=380, yaxis_title="Avg Variance %",
                         legend_title="Revenue Category")
    st.plotly_chart(fig_v1, use_container_width=True)

    st.divider()

    # ─────────────────────────────────────────────────────────────────────────
    # Sub-dashboard 2 — Kitchen Store Count by Revenue Category × Month
    # ─────────────────────────────────────────────────────────────────────────
    st.markdown(
        '<div class="sub-banner">Sub-Dashboard 2 — Kitchen Store Count '
        'by Revenue Category (filtered by Variance above)</div>',
        unsafe_allow_html=True,
    )
    st.caption(
        "Count of kitchen stores per revenue bracket per month, based on the "
        "variance filter at the top."
    )

    cnt_pivot = (
        vdf.groupby(["REV_BUCKET", "MONTH"], observed=False)["STORE"]
        .count()
        .reset_index()
    )
    cnt_pivot["MONTH"] = cnt_pivot["MONTH"].astype(str)
    cnt_wide = cnt_pivot.pivot(index="REV_BUCKET", columns="MONTH", values="STORE")
    cnt_wide.index = cnt_wide.index.astype(str)
    cnt_wide = cnt_wide.reindex([r for r in REV_BUCKET_ORDER if r in cnt_wide.index])
    cnt_wide = cnt_wide[[m for m in all_months if m in cnt_wide.columns]]
    cnt_wide = cnt_wide.fillna(0).astype(int)

    # Grand total row
    grand_cnt = vdf.groupby("MONTH", observed=True)["STORE"].count()
    grand_cnt.index = grand_cnt.index.astype(str)
    grand_cnt_row = pd.DataFrame(
        [{m: int(grand_cnt.get(m, 0)) for m in all_months}],
        index=["Grand Total"],
    )
    cnt_display = pd.concat([cnt_wide, grand_cnt_row])

    def color_cnt(val):
        if pd.isna(val) or val == 0: return ""
        if val < 50:    return "background-color: #dbeafe; color: #1a1a2e"
        elif val < 100: return "background-color: #93c5fd; color: #1a1a2e"
        elif val < 150: return "background-color: #3b82f6; color: #fff"
        else:           return "background-color: #1d4ed8; color: #fff"

    styled_cnt = (
        cnt_display.style
        .map(color_cnt, subset=pd.IndexSlice[list(cnt_wide.index), :])
        .set_properties(**{"text-align": "center"})
        .set_table_styles([
            {"selector": "th", "props": [("background-color", "#1a1a2e"), ("color", "#fff"),
                                          ("font-weight", "bold"), ("text-align", "center")]},
            {"selector": "tr:last-child td", "props": [("font-weight", "bold"),
                                                         ("background-color", "#eaf4fb")]},
        ])
    )
    st.dataframe(styled_cnt, use_container_width=True)

    # Stacked bar
    cnt_chart = cnt_pivot[cnt_pivot["REV_BUCKET"].notna() & (cnt_pivot["STORE"] > 0)]
    fig_v2 = px.bar(
        cnt_chart, x="MONTH", y="STORE", color="REV_BUCKET", barmode="stack",
        title="Kitchen Count by Revenue Category — Monthly Distribution",
        color_discrete_sequence=px.colors.qualitative.Pastel,
        labels={"STORE": "Store Count", "REV_BUCKET": "Revenue Category"},
    )
    fig_v2.update_layout(height=400, legend_title="Revenue Category")
    st.plotly_chart(fig_v2, use_container_width=True)

    st.divider()

    # ── Bonus — Variance% Heatmap (Store × Month) ─────────────────────────────
    st.markdown(
        '<div class="sub-banner">🔥 Bonus — Variance % Heatmap (All Stores × Month)</div>',
        unsafe_allow_html=True,
    )
    heat = df.pivot_table(
        index="STORE", columns="MONTH", values="VAR%", aggfunc="mean"
    )
    heat.columns = heat.columns.astype(str)

    fig_heat = go.Figure(
        go.Heatmap(
            z=np.round(heat.values, 2),
            x=list(heat.columns),
            y=list(heat.index),
            colorscale="RdYlGn_r",
            text=np.where(np.isnan(heat.values), "", np.round(heat.values, 1).astype(str)),
            texttemplate="%{text}%",
            textfont={"size": 7},
            colorbar=dict(title="Var %"),
        )
    )
    fig_heat.update_layout(
        title="Variance % per Store × Month",
        height=max(500, len(heat) * 20),
        xaxis_title="Month",
        yaxis_title="Store",
        yaxis=dict(tickfont=dict(size=8)),
        margin=dict(l=160),
    )
    st.plotly_chart(fig_heat, use_container_width=True)

    # ── Bonus — Variance trend by zone ────────────────────────────────────────
    var_zone = (
        df.groupby(["MONTH", "ZONE MAPPING"], observed=True)["VAR%"]
        .mean()
        .reset_index()
    )
    var_zone["MONTH"] = var_zone["MONTH"].astype(str)
    fig_vz = px.line(
        var_zone, x="MONTH", y="VAR%", color="ZONE MAPPING", markers=True,
        title="🗺️  Avg Variance % Trend by Zone",
        color_discrete_sequence=px.colors.qualitative.Bold,
    )
    fig_vz.add_hline(y=2, line_dash="dot", line_color="orange",
                      annotation_text="2% threshold")
    fig_vz.add_hline(y=3, line_dash="dot", line_color="red",
                      annotation_text="3% threshold")
    fig_vz.update_layout(height=380, yaxis_title="Avg Variance %")
    st.plotly_chart(fig_vz, use_container_width=True)


# ─────────────────────────────────────────────────────────────────────────────
# Footer
# ─────────────────────────────────────────────────────────────────────────────
st.markdown(
    "<hr style='margin-top:30px'><p style='text-align:center;color:#999;font-size:12px'>"
    "Cloud Kitchen PNL Dashboard · Python 3.10 · Streamlit 1.57 · Plotly 6.7 · Pandas 3.0"
    "</p>",
    unsafe_allow_html=True,
)
