# -*- coding: utf-8 -*-
"""
İSKİ DSS – Smart Water Management Dashboard
Enhanced version: 585 DMAs, 39 Districts, Stage 1 + Stage 2 + Summary
"""

import os
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

# ══════════════════════════════════════════════════════════════════════════════
#  PAGE SETTINGS
# ══════════════════════════════════════════════════════════════════════════════
st.set_page_config(
    page_title="İSKİ DSS – Smart Water Management",
    layout="wide",
    page_icon="💧",
    initial_sidebar_state="expanded",
)

# ── Color palette ─────────────────────────────────────────────────────────────
COLOR_LEAKAGE  = "#EF553B"
COLOR_DEMAND   = "#636EFA"
COLOR_TRANSFER = "#00CC96"
COLOR_PRIMARY  = "#0077B6"
COLOR_BG_CARD  = "#F0F4F8"

# ── Global CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    /* sidebar */
    [data-testid="stSidebar"] { background-color: #023E5C; }
    [data-testid="stSidebar"] * { color: #FFFFFF !important; }
    [data-testid="stSidebar"] .stRadio label { font-size: 15px; }

    /* metric cards */
    div[data-testid="metric-container"] {
        background-color: #F0F6FF;
        border: 1px solid #C8DCEF;
        border-radius: 10px;
        padding: 14px 18px;
    }
    div[data-testid="metric-container"] label { font-size: 13px; color: #555; }

    /* section header */
    .sec-header {
        font-size: 15px;
        font-weight: 700;
        color: #023E5C;
        border-left: 4px solid #0077B6;
        padding-left: 10px;
        margin: 18px 0 10px 0;
    }

    /* info badge */
    .badge {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 12px;
        font-size: 12px;
        font-weight: 600;
        margin: 2px;
    }
    .badge-leakage  { background:#FDECEC; color:#C0392B; }
    .badge-demand   { background:#EEF0FF; color:#3742FA; }
    .badge-transfer { background:#E8FBF4; color:#1A7A50; }

    /* table row colors */
    .dataframe tbody tr:nth-child(even) { background-color: #F5F9FF; }
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════════════
#  DATA LOADING
# ══════════════════════════════════════════════════════════════════════════════
@st.cache_data
def load_all_data():
    files = {
        "weighted":           "dma_stage1_weighted.xlsx",
        "indicator":          "dma_indicator_table.xlsx",
        "promethee":          "dma_stage1_promethee_results.xlsx",
        "stage2_results":     "stage2_promethee_results.xlsx",
        "best_interventions": "stage2_best_interventions.xlsx",
        "raw":                "synthetic_dma_raw_data_585.xlsx",
    }
    for name, path in files.items():
        if not os.path.exists(path):
            return None, None, None, None, None, f"Error: '{path}' not found."

    try:
        df_weighted  = pd.read_excel(files["weighted"])
        df_indicator = pd.read_excel(files["indicator"])
        df_promethee = pd.read_excel(files["promethee"])
        df_stage2    = pd.read_excel(files["stage2_results"])
        df_best      = pd.read_excel(files["best_interventions"])
        df_raw       = pd.read_excel(files["raw"])

        # Stage 1 main table
        ind_cols = [
            "dma_id", "district", "nrw_pct", "failure_rate_per_km", "avg_pipe_age_years",
            "avg_pressure_m", "population_served", "network_length_km",
            "annual_energy_consumption_kwh", "annual_leakage_volume_m3",
            "energy_intensity_kwh_m3", "daily_billed_water_m3",
            "daily_water_input_m3", "district_population_growth_rate",
        ]
        # dma_id may overlap across districts (abbreviation may be the same)
        # use [dma_id, district] as composite key for safe merging
        df_stage1 = (
            df_weighted
            .merge(df_indicator[ind_cols], on=["dma_id", "district"], how="left")
            .merge(df_promethee[["dma_id", "district", "phi_net", "promethee_rank"]],
                   on=["dma_id", "district"], how="left")
        )

        # Risk level label — created at load time, available across all pages
        def _risk(burden):
            if burden >= 0.65: return '🔴 Critical'
            if burden >= 0.45: return '🟠 High'
            if burden >= 0.25: return '🟡 Medium'
            return '🟢 Low'
        df_stage1['risk_label'] = df_stage1['weighted_burden'].apply(_risk)

        # District summary table
        df_district = df_stage1.groupby("district").agg(
            dma_count            = ("dma_id",                    "count"),
            avg_nrw              = ("nrw_pct",                   "mean"),
            avg_burden           = ("weighted_burden",           "mean"),
            max_burden           = ("weighted_burden",           "max"),
            total_pop            = ("population_served",         "sum"),
            total_leakage_m3     = ("annual_leakage_volume_m3",  "sum"),
            total_energy_kwh     = ("annual_energy_consumption_kwh", "sum"),
            avg_pipe_age         = ("avg_pipe_age_years",        "mean"),
            avg_pressure         = ("avg_pressure_m",            "mean"),
            avg_failure_rate     = ("failure_rate_per_km",       "mean"),
        ).reset_index()

        return df_stage1, df_district, df_stage2, df_best, df_raw, None

    except Exception as e:
        return None, None, None, None, None, f"Error reading data: {e}"


df_stage1, df_district, df_stage2, df_best, df_raw, error_msg = load_all_data()

if error_msg:
    st.error(error_msg)
    st.stop()


# ══════════════════════════════════════════════════════════════════════════════
#  HELPER FUNCTIONS
# ══════════════════════════════════════════════════════════════════════════════
def fmt_num(n, decimals=0):
    if decimals == 0:
        return f"{int(round(n)):,}".replace(",", ".")
    return f"{n:,.{decimals}f}".replace(",", "X").replace(".", ",").replace("X", ".")

def risk_label(burden):
    if burden >= 0.65:  return "🔴 Critical"
    if burden >= 0.45:  return "🟠 High"
    if burden >= 0.25:  return "🟡 Medium"
    return "🟢 Low"

def driver_badge(driver):
    mapping = {
        "leakage":  ('<span class="badge badge-leakage">Leakage</span>', COLOR_LEAKAGE),
        "demand":   ('<span class="badge badge-demand">Demand</span>',   COLOR_DEMAND),
        "transfer": ('<span class="badge badge-transfer">Transfer</span>', COLOR_TRANSFER),
    }
    return mapping.get(driver, ("", "#999"))


# ══════════════════════════════════════════════════════════════════════════════
#  SIDEBAR
# ══════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.image(
        "https://upload.wikimedia.org/wikipedia/tr/1/1d/%C4%B0SK%C4%B0_logo.png",
        width=130,
    )
    st.markdown("---")
    st.markdown("### 📋 DSS Menu")
    page = st.radio(
        "",
        [
            "🏠 Overview",
            "🌍 Strategic Analysis (Stage 1)",
            "🗺️ District Comparison",
            "🛠️ Intervention Engine (Stage 2)",
            "📊 Methodology & Weights",
        ],
        label_visibility="collapsed",
    )
    st.markdown("---")
    st.caption("🔬 AHP + PROMETHEE II based\nMulti-Criteria Decision Support System")
    st.caption(f"📦 {len(df_stage1)} DMAs | 39 Districts | 7 Alternatives")


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE 0 – OVERVIEW
# ══════════════════════════════════════════════════════════════════════════════
if page == "🏠 Overview":
    st.title("💧 İSKİ Smart Water Management – Decision Support System")
    st.markdown(
        "Operational burden analysis and intervention prioritization of **585 DMAs** "
        "across Istanbul using AHP and PROMETHEE II models."
    )

    # ── System-wide KPIs ──────────────────────────────────────────────────────
    st.markdown('<div class="sec-header">📊 System-Wide Summary</div>', unsafe_allow_html=True)
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Total DMAs",                fmt_num(len(df_stage1)))
    k2.metric("Districts Analyzed",        "39")
    k3.metric("Avg. NRW (%)",              f"{df_stage1['nrw_pct'].mean():.1f}%")
    k4.metric("Total Annual Loss (m³)",
              fmt_num(df_stage1["annual_leakage_volume_m3"].sum()))
    k5.metric("Priority DMA Count",        len(df_best))

    st.divider()

    # ── Risk distribution pie + Criterion averages ────────────────────────────
    col_a, col_b, col_c = st.columns([1, 1, 1])

    with col_a:
        st.markdown('<div class="sec-header">⚠️ Risk Level Distribution</div>', unsafe_allow_html=True)
        risk_counts = df_stage1["risk_label"].value_counts().reset_index()
        risk_counts.columns = ["Level", "DMA Count"]
        risk_order = ["🔴 Critical", "🟠 High", "🟡 Medium", "🟢 Low"]
        risk_counts["Level"] = pd.Categorical(risk_counts["Level"], categories=risk_order, ordered=True)
        risk_counts = risk_counts.sort_values("Level")
        fig_risk = px.pie(
            risk_counts, values="DMA Count", names="Level", hole=0.45,
            color="Level",
            color_discrete_map={
                "🔴 Critical": "#E74C3C", "🟠 High": "#E67E22",
                "🟡 Medium": "#F1C40F",  "🟢 Low": "#2ECC71"
            },
        )
        fig_risk.update_layout(margin=dict(t=10, b=10, l=10, r=10), height=280,
                               legend=dict(font=dict(size=11)))
        st.plotly_chart(fig_risk, use_container_width=True)

    with col_b:
        st.markdown('<div class="sec-header">🔢 Criterion Average Scores</div>', unsafe_allow_html=True)
        means = {
            "C_leakage (Leakage)":  df_stage1["C_leakage"].mean(),
            "C_demand (Demand)":    df_stage1["C_demand"].mean(),
            "C_transfer (Transfer)":df_stage1["C_transfer"].mean(),
        }
        fig_avg = go.Figure(go.Bar(
            x=list(means.values()),
            y=list(means.keys()),
            orientation="h",
            marker_color=[COLOR_LEAKAGE, COLOR_DEMAND, COLOR_TRANSFER],
            text=[f"{v:.3f}" for v in means.values()],
            textposition="outside",
        ))
        fig_avg.update_layout(
            margin=dict(t=10, b=10, l=10, r=60), height=280,
            xaxis=dict(title="Average Score", range=[0, 0.45]),
            yaxis=dict(tickfont=dict(size=12)),
            plot_bgcolor="white",
        )
        st.plotly_chart(fig_avg, use_container_width=True)

    with col_c:
        st.markdown('<div class="sec-header">🏆 Stage 2 Recommendation Distribution</div>', unsafe_allow_html=True)
        alt_counts = df_best["alternative"].value_counts().reset_index()
        alt_counts.columns = ["Intervention", "Count"]
        fig_alt = px.bar(
            alt_counts, x="Count", y="Intervention", orientation="h",
            color="Count", color_continuous_scale="Blues",
            text="Count",
        )
        fig_alt.update_layout(
            margin=dict(t=10, b=10, l=10, r=10), height=280,
            yaxis=dict(categoryorder="total ascending", tickfont=dict(size=11)),
            coloraxis_showscale=False, plot_bgcolor="white",
        )
        st.plotly_chart(fig_alt, use_container_width=True)

    st.divider()

    # ── Top 20 bar + NRW vs burden scatter ───────────────────────────────────
    col_d, col_e = st.columns([1.2, 1])

    with col_d:
        st.markdown('<div class="sec-header">🥇 Top 20 Critical DMAs (Weighted Burden Score)</div>', unsafe_allow_html=True)
        top20 = df_stage1.sort_values("weighted_burden", ascending=False).head(20)
        fig_top = px.bar(
            top20, x="dma_id",
            y=["C_leakage", "C_demand", "C_transfer"],
            labels={"value": "Score", "variable": "Criterion", "dma_id": "DMA"},
            color_discrete_map={
                "C_leakage": COLOR_LEAKAGE,
                "C_demand":  COLOR_DEMAND,
                "C_transfer": COLOR_TRANSFER,
            },
        )
        fig_top.update_layout(
            margin=dict(t=10, b=80, l=10, r=10), height=320,
            legend=dict(orientation="h", yanchor="bottom", y=1.02),
            xaxis=dict(tickangle=-45, tickfont=dict(size=10)),
            plot_bgcolor="white",
        )
        st.plotly_chart(fig_top, use_container_width=True)

    with col_e:
        st.markdown('<div class="sec-header">📉 NRW (%) vs. Weighted Burden Score</div>', unsafe_allow_html=True)
        fig_nrw = px.scatter(
            df_stage1.sample(min(200, len(df_stage1)), random_state=42),
            x="nrw_pct", y="weighted_burden",
            color="C_leakage", size="population_served",
            hover_name="dma_id",
            hover_data={"district": True, "nrw_pct": ":.1f", "weighted_burden": ":.3f"},
            color_continuous_scale="Reds",
            labels={
                "nrw_pct": "NRW (%)",
                "weighted_burden": "Weighted Burden Score",
                "C_leakage": "Leakage Criterion",
            },
            template="plotly_white",
        )
        fig_nrw.update_layout(margin=dict(t=10, b=10, l=10, r=10), height=320)
        st.plotly_chart(fig_nrw, use_container_width=True)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE 1 – STRATEGIC ANALYSIS (STAGE 1)
# ══════════════════════════════════════════════════════════════════════════════
elif page == "🌍 Strategic Analysis (Stage 1)":
    st.title("🌍 Regional Prioritization and Risk Analysis")
    st.markdown(
        "Operational and economic burden analysis of **585 DMAs** across Istanbul "
        "using PROMETHEE II and AHP models."
    )

    # ── Filters ───────────────────────────────────────────────────────────────
    cf1, cf2, cf3 = st.columns([1.5, 1.5, 1])
    with cf1:
        districts = ["All"] + sorted(df_stage1["district"].unique().tolist())
        sel_dist = st.selectbox("📍 District Filter", districts)
    with cf2:
        risk_filter = st.multiselect(
            "⚠️ Risk Level",
            ["🔴 Critical", "🟠 High", "🟡 Medium", "🟢 Low"],
            default=["🔴 Critical", "🟠 High", "🟡 Medium", "🟢 Low"],
        )
    with cf3:
        top_n = st.slider("Chart – Top N DMAs", 5, 50, 20)

    filtered = df_stage1.copy()
    if sel_dist != "All":
        filtered = filtered[filtered["district"] == sel_dist]
    if risk_filter:
        filtered = filtered[filtered["risk_label"].isin(risk_filter)]

    # ── KPIs ──────────────────────────────────────────────────────────────────
    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("DMA Count",              len(filtered))
    k2.metric("Avg. NRW (%)",           f"{filtered['nrw_pct'].mean():.1f}%")
    k3.metric("Max Burden Score",       f"{filtered['weighted_burden'].max():.3f}")
    k4.metric("Avg. Pipe Age (yrs)",    f"{filtered['avg_pipe_age_years'].mean():.1f}")
    k5.metric("Avg. Failure/km",        f"{filtered['failure_rate_per_km'].mean():.2f}")
    k6.metric("Avg. Pressure (m)",      f"{filtered['avg_pressure_m'].mean():.1f}")

    st.divider()

    # ── Criterion Distribution Chart + Scatter ────────────────────────────────
    col_l, col_r = st.columns([1.4, 1])

    with col_l:
        st.markdown(f'<div class="sec-header">📊 Top {top_n} DMAs – Criterion Component Analysis</div>',
                    unsafe_allow_html=True)
        top_df = filtered.sort_values("weighted_burden", ascending=False).head(top_n)
        fig_bar = px.bar(
            top_df, x="dma_id",
            y=["C_leakage", "C_demand", "C_transfer"],
            hover_data={"district": True},
            labels={"value": "Weighted Score", "variable": "Criterion", "dma_id": "DMA"},
            color_discrete_map={
                "C_leakage":  COLOR_LEAKAGE,
                "C_demand":   COLOR_DEMAND,
                "C_transfer": COLOR_TRANSFER,
            },
        )
        fig_bar.update_layout(
            xaxis=dict(tickangle=-45, tickfont=dict(size=10)),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, font=dict(size=11)),
            plot_bgcolor="white", margin=dict(t=10, b=80, l=10, r=10), height=360,
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    with col_r:
        st.markdown('<div class="sec-header">🔵 Leakage–Transfer Risk Matrix</div>',
                    unsafe_allow_html=True)
        fig_sc = px.scatter(
            filtered,
            x="C_leakage", y="C_transfer",
            size="weighted_burden", color="district",
            hover_name="dma_id",
            hover_data={
                "nrw_pct": ":.1f",
                "avg_pipe_age_years": ":.1f",
                "weighted_burden": ":.3f",
            },
            labels={
                "C_leakage": "Leakage Criterion (C_leakage)",
                "C_transfer": "Transfer/Energy (C_transfer)",
            },
            template="plotly_white",
        )
        fig_sc.update_layout(margin=dict(t=10, b=10, l=10, r=10), height=360,
                             legend=dict(font=dict(size=10)))
        st.plotly_chart(fig_sc, use_container_width=True)

    # ── PROMETHEE flow chart ───────────────────────────────────────────────────
    st.markdown('<div class="sec-header">📈 PROMETHEE II Net Flow Distribution (φ_net)</div>',
                unsafe_allow_html=True)
    col_ph1, col_ph2 = st.columns([2, 1])
    with col_ph1:
        top_ph = filtered.sort_values("phi_net", ascending=False).head(top_n)
        fig_phi = go.Figure()
        fig_phi.add_trace(go.Bar(
            x=top_ph["dma_id"], y=top_ph["phi_net"],
            marker_color=[
                COLOR_LEAKAGE if v > 0.5 else COLOR_DEMAND if v > 0.2 else COLOR_TRANSFER
                for v in top_ph["phi_net"]
            ],
            text=[f"{v:.3f}" for v in top_ph["phi_net"]],
            textposition="outside",
            hovertemplate="%{x}<br>φ_net: %{y:.4f}<extra></extra>",
        ))
        fig_phi.add_hline(y=0, line_dash="dash", line_color="gray", line_width=1)
        fig_phi.update_layout(
            xaxis=dict(tickangle=-45, tickfont=dict(size=10)),
            yaxis=dict(title="φ_net"),
            plot_bgcolor="white", margin=dict(t=10, b=80, l=10, r=10), height=300,
        )
        st.plotly_chart(fig_phi, use_container_width=True)
    with col_ph2:
        fig_hist = px.histogram(
            filtered, x="phi_net", nbins=40,
            labels={"phi_net": "φ_net", "count": "DMA Count"},
            color_discrete_sequence=[COLOR_PRIMARY],
            template="plotly_white",
        )
        fig_hist.update_layout(
            margin=dict(t=10, b=10, l=10, r=10), height=300,
            yaxis_title="Frequency",
        )
        st.plotly_chart(fig_hist, use_container_width=True)

    # ── Detail table ───────────────────────────────────────────────────────────
    st.markdown('<div class="sec-header">📋 Comprehensive DMA Ranking Table</div>',
                unsafe_allow_html=True)
    display_cols = [
        "promethee_rank", "dma_id", "district",
        "C_leakage", "C_demand", "C_transfer", "weighted_burden",
        "nrw_pct", "avg_pipe_age_years", "failure_rate_per_km",
        "avg_pressure_m", "population_served",
    ]
    rename_map = {
        "promethee_rank": "Rank", "dma_id": "DMA", "district": "District",
        "C_leakage": "Leakage", "C_demand": "Demand", "C_transfer": "Transfer",
        "weighted_burden": "Burden Score",
        "nrw_pct": "NRW (%)", "avg_pipe_age_years": "Pipe Age (yrs)",
        "failure_rate_per_km": "Failure/km", "avg_pressure_m": "Pressure (m)",
        "population_served": "Population",
    }
    show_df = (
        filtered[display_cols]
        .rename(columns=rename_map)
        .sort_values("Rank")
        .reset_index(drop=True)
    )
    # Round numeric columns
    for col in ["Leakage", "Demand", "Transfer", "Burden Score"]:
        show_df[col] = show_df[col].round(4)
    for col in ["NRW (%)", "Pipe Age (yrs)", "Failure/km", "Pressure (m)"]:
        show_df[col] = show_df[col].round(2)
    st.dataframe(
        show_df,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Burden Score": st.column_config.ProgressColumn(
                "Burden Score", min_value=0, max_value=1, format="%.3f"
            ),
            "NRW (%)": st.column_config.NumberColumn("NRW (%)", format="%.1f%%"),
        },
    )


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE 2 – DISTRICT COMPARISON
# ══════════════════════════════════════════════════════════════════════════════
elif page == "🗺️ District Comparison":
    st.title("🗺️ District-Based Comparison and Risk Profile")
    st.markdown(
        "Comparative analysis of DMA burden scores, infrastructure age, and "
        "leakage indicators for Istanbul's **39 districts**."
    )

    # ── District selection ────────────────────────────────────────────────────
    col_s1, col_s2 = st.columns([2, 1])
    with col_s1:
        sel_districts = st.multiselect(
            "Select Districts (empty = all)",
            sorted(df_district["district"].tolist()),
            default=[],
        )
    with col_s2:
        sort_by = st.selectbox(
            "Sort Criterion",
            ["avg_burden", "avg_nrw", "avg_pipe_age", "total_leakage_m3", "avg_failure_rate"],
            format_func=lambda x: {
                "avg_burden": "Average Burden Score",
                "avg_nrw": "Average NRW (%)",
                "avg_pipe_age": "Average Pipe Age",
                "total_leakage_m3": "Total Loss (m³)",
                "avg_failure_rate": "Average Failure/km",
            }[x],
        )

    dist_df = df_district.copy()
    if sel_districts:
        dist_df = dist_df[dist_df["district"].isin(sel_districts)]
    dist_df = dist_df.sort_values(sort_by, ascending=False)

    # ── KPI summary ───────────────────────────────────────────────────────────
    d1, d2, d3, d4 = st.columns(4)
    d1.metric("Districts Shown",          len(dist_df))
    d2.metric("Total DMAs",               fmt_num(dist_df["dma_count"].sum()))
    d3.metric("Total Population",         fmt_num(dist_df["total_pop"].sum()))
    d4.metric("Total Annual Loss (m³)",   fmt_num(dist_df["total_leakage_m3"].sum()))

    st.divider()

    # ── District average burden bar ───────────────────────────────────────────
    col_da, col_db = st.columns([1.5, 1])

    with col_da:
        st.markdown('<div class="sec-header">📊 District-Based Average Burden Score</div>',
                    unsafe_allow_html=True)
        fig_dist_bar = px.bar(
            dist_df, x="avg_burden", y="district", orientation="h",
            color="avg_burden", color_continuous_scale="RdYlGn_r",
            text=dist_df["avg_burden"].round(3),
            labels={"avg_burden": "Avg. Burden Score", "district": "District"},
            hover_data={"dma_count": True, "avg_nrw": ":.1f"},
        )
        fig_dist_bar.update_layout(
            yaxis=dict(categoryorder="total ascending", tickfont=dict(size=11)),
            coloraxis_showscale=False,
            plot_bgcolor="white",
            margin=dict(t=10, b=10, l=10, r=60),
            height=max(300, len(dist_df) * 20),
        )
        st.plotly_chart(fig_dist_bar, use_container_width=True)

    with col_db:
        st.markdown('<div class="sec-header">🔴 NRW (%) vs. Average Pipe Age</div>',
                    unsafe_allow_html=True)
        fig_dist_sc = px.scatter(
            dist_df,
            x="avg_pipe_age", y="avg_nrw",
            size="dma_count", color="avg_burden",
            hover_name="district",
            text="district",
            color_continuous_scale="Reds",
            labels={
                "avg_pipe_age": "Avg. Pipe Age (yrs)",
                "avg_nrw": "Avg. NRW (%)",
                "avg_burden": "Burden Score",
            },
            template="plotly_white",
        )
        fig_dist_sc.update_traces(textposition="top center", textfont_size=9)
        fig_dist_sc.update_layout(
            margin=dict(t=10, b=10, l=10, r=10),
            height=400,
            coloraxis_colorbar=dict(title="Burden", thickness=12),
        )
        st.plotly_chart(fig_dist_sc, use_container_width=True)

    # ── Heat map: district × criterion ───────────────────────────────────────
    st.markdown('<div class="sec-header">🌡️ District × Indicator Heat Map</div>',
                unsafe_allow_html=True)

    heat_cols = ["avg_burden", "avg_nrw", "avg_pipe_age", "avg_failure_rate",
                 "avg_pressure", "total_leakage_m3"]
    heat_labels = ["Burden Score", "NRW (%)", "Pipe Age", "Failure/km",
                   "Pressure (m)", "Loss Volume (m³)"]

    heat_data = dist_df[["district"] + heat_cols].set_index("district")
    heat_norm = (heat_data - heat_data.min()) / (heat_data.max() - heat_data.min())
    heat_norm.columns = heat_labels

    fig_heat = px.imshow(
        heat_norm.sort_values("Burden Score", ascending=False),
        color_continuous_scale="RdYlGn_r",
        aspect="auto",
        labels=dict(color="Normalized Score"),
        zmin=0, zmax=1,
    )
    fig_heat.update_layout(
        margin=dict(t=10, b=10, l=10, r=10),
        height=max(300, len(dist_df) * 18),
        xaxis=dict(tickfont=dict(size=12)),
        yaxis=dict(tickfont=dict(size=11)),
    )
    st.plotly_chart(fig_heat, use_container_width=True)

    # ── District detail table ─────────────────────────────────────────────────
    st.markdown('<div class="sec-header">📋 District Summary Table</div>', unsafe_allow_html=True)
    dist_display = dist_df.rename(columns={
        "district": "District", "dma_count": "DMAs", "avg_nrw": "Avg.NRW(%)",
        "avg_burden": "Avg.Burden", "max_burden": "Max.Burden",
        "total_pop": "Total Pop.", "total_leakage_m3": "Loss(m³)",
        "total_energy_kwh": "Energy(kWh)", "avg_pipe_age": "Avg.Pipe Age",
        "avg_failure_rate": "Avg.Failure/km",
    }).round({"Avg.NRW(%)": 1, "Avg.Burden": 3, "Max.Burden": 3, "Avg.Pipe Age": 1, "Avg.Failure/km": 2})
    st.dataframe(dist_display, use_container_width=True, hide_index=True)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE 3 – INTERVENTION ENGINE (STAGE 2)
# ══════════════════════════════════════════════════════════════════════════════
elif page == "🛠️ Intervention Engine (Stage 2)":
    st.title("🛠️ Intervention Selection and Alternative Analysis")
    st.markdown(
        "Determining the most suitable intervention alternative via PROMETHEE II "
        "for the **20 critical DMAs** identified in Stage 1."
    )

    priority_dmas = sorted(df_best["dma_id"].unique().tolist())

    # ── DMA selection ─────────────────────────────────────────────────────────
    col_sel, col_info = st.columns([1, 2])

    with col_sel:
        selected_dma = st.selectbox("🎯 Select DMA", priority_dmas)
        dma_row = df_stage1[df_stage1["dma_id"] == selected_dma]
        if dma_row.empty:
            st.warning("No Stage 1 data found for this DMA.")
            st.stop()
        dma_row = dma_row.iloc[0]
        best_row = df_best[df_best["dma_id"] == selected_dma].iloc[0]
        badge_html, _ = driver_badge(best_row["dominant_driver"])

        st.markdown("---")
        st.markdown("#### 📍 DMA Profile")
        st.markdown(f"**District:** {dma_row['district']}")
        st.markdown(f"**Overall Rank:** {int(dma_row['promethee_rank'])}. / 585")
        st.markdown(f"**φ_net (Stage 1):** `{dma_row['phi_net']:.4f}`")
        st.markdown(f"**Dominant Driver:** {badge_html}", unsafe_allow_html=True)
        st.markdown("---")

        # Mini radar – DMA profile
        categories = ["NRW (%)", "Pipe Age", "Failure/km", "Pressure", "Energy Int."]
        raw_vals   = [
            dma_row["nrw_pct"],
            dma_row["avg_pipe_age_years"],
            dma_row["failure_rate_per_km"],
            dma_row["avg_pressure_m"],
            dma_row["energy_intensity_kwh_m3"] * 100,  # scale for visibility
        ]
        # Normalize 0-1 across system
        norms = {
            "nrw_pct":               (df_stage1["nrw_pct"].min(),           df_stage1["nrw_pct"].max()),
            "avg_pipe_age_years":    (df_stage1["avg_pipe_age_years"].min(), df_stage1["avg_pipe_age_years"].max()),
            "failure_rate_per_km":   (df_stage1["failure_rate_per_km"].min(),df_stage1["failure_rate_per_km"].max()),
            "avg_pressure_m":        (df_stage1["avg_pressure_m"].min(),     df_stage1["avg_pressure_m"].max()),
            "energy_intensity_kwh_m3":(df_stage1["energy_intensity_kwh_m3"].min(), df_stage1["energy_intensity_kwh_m3"].max()),
        }
        norm_vals = []
        for col, (mn, mx) in norms.items():
            v = dma_row[col]
            norm_vals.append((v - mn) / (mx - mn) if mx > mn else 0)

        fig_radar = go.Figure(go.Scatterpolar(
            r=norm_vals + [norm_vals[0]],
            theta=categories + [categories[0]],
            fill="toself",
            fillcolor="rgba(0,119,182,0.15)",
            line=dict(color=COLOR_PRIMARY, width=2),
            name=selected_dma,
        ))
        fig_radar.update_layout(
            polar=dict(
                radialaxis=dict(visible=True, range=[0, 1], tickfont=dict(size=9)),
                angularaxis=dict(tickfont=dict(size=10)),
            ),
            showlegend=False,
            margin=dict(t=20, b=20, l=20, r=20),
            height=280,
            title=dict(text="Operational Profile", font=dict(size=12), x=0.5),
        )
        st.plotly_chart(fig_radar, use_container_width=True)

    with col_info:
        # ── Recommendation card ───────────────────────────────────────────────
        st.markdown(f"""
        <div style="background: linear-gradient(135deg, #023E5C 0%, #0077B6 100%);
                    border-radius: 12px; padding: 22px 24px; color: white; margin-bottom: 16px;">
            <div style="font-size:13px; opacity:0.8; margin-bottom:6px;">💡 SYSTEM RECOMMENDATION</div>
            <div style="font-size:26px; font-weight:700; margin-bottom:8px;">
                {best_row['alternative']}
            </div>
            <div style="font-size:14px; opacity:0.9; margin-bottom:4px;">
                📂 Category: <strong>{best_row['family']}</strong>
            </div>
            <div style="font-size:14px; opacity:0.9; margin-bottom:4px;">
                🎯 Dominant Driver: <strong>{best_row['dominant_driver'].upper()}</strong>
            </div>
            <div style="font-size:14px; opacity:0.9;">
                📊 PROMETHEE Net Flow (φ): <strong>{best_row['phi_net_stage2']:.4f}</strong>
            </div>
        </div>
        """, unsafe_allow_html=True)

        # ── K1-K5 score table ─────────────────────────────────────────────────
        st.markdown("##### 📐 Criterion Scores of Recommended Alternative")
        crit_cols = ["K1_cost", "K2_water_savings", "K3_feasibility",
                     "K4_time_to_impact", "K5_env_energy_benefit"]
        crit_labels = ["Cost (K1)", "Water Savings (K2)", "Feasibility (K3)",
                       "Time to Impact (K4)", "Environmental Benefit (K5)"]
        weights = [0.109, 0.368, 0.206, 0.109, 0.206]
        scores  = [best_row[c] for c in crit_cols]

        fig_crit = go.Figure()
        colors   = [COLOR_LEAKAGE, COLOR_PRIMARY, COLOR_TRANSFER, COLOR_DEMAND, "#9B59B6"]
        for i, (lbl, sc, w, clr) in enumerate(zip(crit_labels, scores, weights, colors)):
            fig_crit.add_trace(go.Bar(
                name=lbl, x=[sc], y=[lbl], orientation="h",
                marker_color=clr,
                text=f"{sc}/5  (w={w:.3f})",
                textposition="inside",
                hovertemplate=f"{lbl}<br>Score: {sc}/5<br>Weight: {w:.3f}<extra></extra>",
            ))
        fig_crit.add_vline(x=3, line_dash="dot", line_color="gray", line_width=1,
                           annotation_text="Medium", annotation_position="top")
        fig_crit.update_layout(
            showlegend=False, xaxis=dict(range=[0, 5.5], title="Score (1-5)"),
            plot_bgcolor="white",
            margin=dict(t=10, b=10, l=10, r=10), height=220,
        )
        st.plotly_chart(fig_crit, use_container_width=True)

    st.divider()

    # ── All alternatives PROMETHEE comparison ─────────────────────────────────
    st.markdown(f'<div class="sec-header">📊 {selected_dma} – All Alternatives PROMETHEE Ranking</div>',
                unsafe_allow_html=True)

    dma_s2 = df_stage2[df_stage2["dma_id"] == selected_dma].sort_values(
        "phi_net_stage2", ascending=False
    ).reset_index(drop=True)

    col_alt_bar, col_alt_table = st.columns([1.4, 1])

    with col_alt_bar:
        dma_s2_sorted = dma_s2.sort_values("phi_net_stage2", ascending=True)
        bar_colors = [
            "#FFD700" if row["alternative"] == best_row["alternative"] else
            ("#3498DB" if row["phi_net_stage2"] >= 0 else "#E74C3C")
            for _, row in dma_s2_sorted.iterrows()
        ]
        fig_alts = go.Figure(go.Bar(
            x=dma_s2_sorted["phi_net_stage2"],
            y=dma_s2_sorted["alternative"],
            orientation="h",
            marker_color=bar_colors,
            text=[f"{v:.4f}" for v in dma_s2_sorted["phi_net_stage2"]],
            textposition="outside",
            hovertemplate="%{y}<br>φ_net: %{x:.4f}<extra></extra>",
        ))
        fig_alts.add_vline(x=0, line_color="gray", line_width=1)
        fig_alts.update_layout(
            xaxis=dict(title="PROMETHEE Net Flow (φ_net)"),
            plot_bgcolor="white",
            margin=dict(t=10, b=10, l=10, r=80),
            height=320,
            annotations=[dict(
                text="⭐ Gold bar = System recommendation",
                xref="paper", yref="paper", x=1, y=1.05,
                showarrow=False, font=dict(size=11, color="gray"),
            )],
        )
        st.plotly_chart(fig_alts, use_container_width=True)

    with col_alt_table:
        alt_display = dma_s2[[
            "stage2_rank", "alternative", "family",
            "K1_cost", "K2_water_savings", "K3_feasibility",
            "K4_time_to_impact", "K5_env_energy_benefit", "phi_net_stage2"
        ]].rename(columns={
            "stage2_rank": "Rank", "alternative": "Alternative", "family": "Family",
            "K1_cost": "K1", "K2_water_savings": "K2", "K3_feasibility": "K3",
            "K4_time_to_impact": "K4", "K5_env_energy_benefit": "K5",
            "phi_net_stage2": "φ_net",
        })
        alt_display["φ_net"] = alt_display["φ_net"].round(4)
        st.dataframe(alt_display, use_container_width=True, hide_index=True,
                     column_config={
                         "φ_net": st.column_config.ProgressColumn(
                             "φ_net", min_value=-1, max_value=1, format="%.4f"
                         )
                     })

    # ── Summary table for all priority DMAs ──────────────────────────────────
    st.divider()
    st.markdown('<div class="sec-header">📋 Summary Recommendation for All Priority DMAs</div>',
                unsafe_allow_html=True)
    summary_df = df_best[[
        "stage1_rank", "dma_id", "district", "dominant_driver",
        "alternative", "family", "phi_net_stage2",
    ]].rename(columns={
        "stage1_rank": "Stage1 Rank", "dma_id": "DMA", "district": "District",
        "dominant_driver": "Dominant Driver", "alternative": "Recommended Intervention",
        "family": "Family", "phi_net_stage2": "φ_net",
    }).sort_values("Stage1 Rank")
    summary_df["φ_net"] = summary_df["φ_net"].round(4)
    st.dataframe(summary_df, use_container_width=True, hide_index=True)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE 4 – METHODOLOGY & WEIGHTS
# ══════════════════════════════════════════════════════════════════════════════
elif page == "📊 Methodology & Weights":
    st.title("📊 Model Methodology and AHP Weights")
    st.markdown(
        "This Decision Support System integrates **AHP (Analytic Hierarchy Process)** and "
        "**PROMETHEE II** multi-criteria decision-making techniques."
    )

    # ── AHP pie charts ────────────────────────────────────────────────────────
    st.markdown('<div class="sec-header">⚖️ AHP Criterion Weights</div>', unsafe_allow_html=True)
    col_w1, col_w2 = st.columns(2)

    with col_w1:
        st.markdown("##### Stage 1 – DMA Prioritization")
        fig_p1 = px.pie(
            values=[0.539, 0.164, 0.297],
            names=["Leakage (C_leakage)", "Demand (C_demand)", "Transfer (C_transfer)"],
            color_discrete_sequence=[COLOR_LEAKAGE, COLOR_DEMAND, COLOR_TRANSFER],
            hole=0.42,
        )
        fig_p1.update_traces(
            textinfo="label+percent",
            textfont_size=12,
            pull=[0.05, 0, 0],
        )
        fig_p1.update_layout(margin=dict(t=10, b=10), height=280,
                             legend=dict(font=dict(size=11)))
        st.plotly_chart(fig_p1, use_container_width=True)
        st.caption("CR = 0.0079 < 0.10  ✓  |  λ_max = 3.009  |  CI = 0.0046")

    with col_w2:
        st.markdown("##### Stage 2 – Intervention Evaluation")
        fig_p2 = px.pie(
            values=[0.109, 0.368, 0.206, 0.109, 0.206],
            names=["Cost (K1)", "Water Savings (K2)", "Feasibility (K3)",
                   "Time to Impact (K4)", "Environmental Benefit (K5)"],
            color_discrete_sequence=["#E74C3C", "#0077B6", "#27AE60", "#F39C12", "#8E44AD"],
            hole=0.42,
        )
        fig_p2.update_traces(textinfo="label+percent", textfont_size=12)
        fig_p2.update_layout(margin=dict(t=10, b=10), height=280,
                             legend=dict(font=dict(size=11)))
        st.plotly_chart(fig_p2, use_container_width=True)
        st.caption("CR = 0.0030 < 0.10  ✓  |  λ_max = 5.013  |  CI = 0.0033  |  RI = 1.12")

    st.divider()

    # ── Pairwise matrices ─────────────────────────────────────────────────────
    st.markdown('<div class="sec-header">📐 AHP Pairwise Comparison Matrices</div>',
                unsafe_allow_html=True)
    col_m1, col_m2 = st.columns(2)

    with col_m1:
        st.markdown("**Stage 1 – 3×3 Matrix**")
        s1_labels = ["C_leakage", "C_demand", "C_transfer"]
        s1_vals   = [[1.000, 3.000, 2.000],
                     [0.333, 1.000, 0.500],
                     [0.500, 2.000, 1.000]]
        s1_text   = [[f"{v:.3f}" for v in row] for row in s1_vals]
        fig_s1 = go.Figure(go.Heatmap(
            z=s1_vals, x=s1_labels, y=s1_labels,
            text=s1_text, texttemplate="%{text}",
            colorscale="Blues", showscale=False,
            textfont=dict(size=13, color="black"),
        ))
        fig_s1.update_layout(
            margin=dict(t=10, b=10, l=10, r=10), height=220,
            yaxis=dict(autorange="reversed"),
        )
        st.plotly_chart(fig_s1, use_container_width=True)
        st.markdown("**Derived Weights:** w_leakage = 0.539 | w_demand = 0.164 | w_transfer = 0.297")

    with col_m2:
        st.markdown("**Stage 2 – 5×5 Matrix**")
        s2_labels = ["K1 Cost", "K2 Water Savings", "K3 Feasibility",
                     "K4 Time to Impact", "K5 Environmental"]
        s2_vals   = [[1.000, 0.333, 0.500, 1.000, 0.500],
                     [3.000, 1.000, 2.000, 3.000, 2.000],
                     [2.000, 0.500, 1.000, 2.000, 1.000],
                     [1.000, 0.333, 0.500, 1.000, 0.500],
                     [2.000, 0.500, 1.000, 2.000, 1.000]]
        s2_text   = [[f"{v:.3f}" for v in row] for row in s2_vals]
        fig_s2 = go.Figure(go.Heatmap(
            z=s2_vals, x=s2_labels, y=s2_labels,
            text=s2_text, texttemplate="%{text}",
            colorscale="Greens", showscale=False,
            textfont=dict(size=12, color="black"),
        ))
        fig_s2.update_layout(
            margin=dict(t=10, b=10, l=10, r=10), height=300,
            yaxis=dict(autorange="reversed"),
            xaxis=dict(tickangle=-30, tickfont=dict(size=10)),
        )
        st.plotly_chart(fig_s2, use_container_width=True)
        st.markdown(
            "**Weights:** K1=0.109 | K2=0.368 | K3=0.206 | K4=0.109 | K5=0.206"
        )

    st.divider()

    # ── PROMETHEE parameters ──────────────────────────────────────────────────
    st.markdown('<div class="sec-header">📈 PROMETHEE II Parameters</div>', unsafe_allow_html=True)
    col_pp1, col_pp2 = st.columns(2)

    with col_pp1:
        st.info(
            "**Preference Function:** V-Shape (Type III)\n\n"
            "**Threshold Setting:** 20% of the empirical range of each criterion\n\n"
            "| Criterion | Range | Threshold (p) |\n"
            "|---|---|---|\n"
            "| C_leakage | [0.042, 0.766] | **0.145** |\n"
            "| C_demand | [0.017, 0.887] | **0.174** |\n"
            "| C_transfer | [0.046, 0.901] | **0.171** |"
        )

    with col_pp2:
        # V-shape visual
        import numpy as np
        d_vals = np.linspace(-0.3, 0.4, 200)
        p_val  = 0.15
        pref   = [0 if d <= 0 else (1 if d >= p_val else d / p_val) for d in d_vals]
        fig_vshape = go.Figure()
        fig_vshape.add_trace(go.Scatter(
            x=d_vals, y=pref,
            mode="lines", line=dict(color=COLOR_PRIMARY, width=3),
            name="V-Shape",
        ))
        fig_vshape.add_vline(x=0, line_dash="dash", line_color="gray", line_width=1)
        fig_vshape.add_vline(x=p_val, line_dash="dot", line_color=COLOR_LEAKAGE,
                             annotation_text=f"p={p_val}", annotation_position="top")
        fig_vshape.update_layout(
            xaxis_title="d = g(a) − g(b)", yaxis_title="P(a,b)",
            plot_bgcolor="white", height=250,
            margin=dict(t=20, b=20, l=20, r=20),
            title=dict(text="V-Shape Preference Function", font=dict(size=13), x=0.5),
        )
        st.plotly_chart(fig_vshape, use_container_width=True)

    # ── Pipeline flow diagram ─────────────────────────────────────────────────
    st.divider()
    st.markdown('<div class="sec-header">🔄 Pipeline Flow Diagram</div>', unsafe_allow_html=True)
    st.markdown("""
    ```
    istanbul_district_evaluation.xlsx
            │
            ▼
    [1] AHP Weight Calculation
        Stage 1: w = {leakage:0.539, demand:0.164, transfer:0.297}  CR=0.008
        Stage 2: w = {K1:0.109, K2:0.368, K3:0.206, K4:0.109, K5:0.206}  CR=0.003
            │
            ▼
    [2] Synthetic Raw DMA Data (585 DMAs × 24 variables)
        · DMA population shares via Dirichlet distribution
        · Latent indices: topo, density, asset_condition, pump_dependency
            │
            ▼
    [3] Criterion Construction
        · C_leakage  = f(nrw, leakage_vol, failure, pipe_age, old_share)
        · C_demand   = f(projected_demand, growth, billed, population)
        · C_transfer = f(energy_total, energy_intensity, pump_dep, topo)
            │
            ▼
    [4] Stage 1 PROMETHEE II  ──→  Full ranking of 585 DMAs (φ_net)
        V-Shape function | p = 20% of range per criterion
            │
            ▼
    [5] Stage 2 PROMETHEE II  ──→  Top-20 DMAs × 7 alternatives
        Usual preference | DMA-specific scoring | Alignment bonus
            │
            ▼
    [6] Excel Outputs (8 files) + Streamlit Dashboard
    ```
    """)

    st.success(
        "💡 **Jury Note:** All PROMETHEE calculations were performed using the V-Shape (Type III) "
        "preference function and a threshold p equal to 20% of the criterion range. "
        "High consistency was achieved in both AHP analyses with CR < 0.01."
    )
