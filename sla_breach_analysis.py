"""
SLA Breach Analysis Dashboard — FirstClub
Pivot Rule Cross-Section Analysis
Data source: /Users/siddansh/Downloads/Fixing SLAs.xlsx
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import json
import warnings

warnings.filterwarnings("ignore")

import os

st.set_page_config(
    page_title="FirstClub — SLA Breach Analysis",
    layout="wide",
    initial_sidebar_state="expanded",
)

_LOCAL_PATH = "/Users/siddansh/Downloads/Fixing SLAs.xlsx"

SLOT_ORDER = [
    "00–06 (1 min alloc)",
    "07–09 (3 min alloc)",
    "10–17 (2 min alloc)",
    "18–20 (3 min alloc)",
    "21–23 (1 min alloc)",
]

ITEM_ORDER = [
    "01–05 (3 min alloc)",
    "06–10 (5 min alloc)",
    "11–15 (7 min alloc)",
    "16–25 (10 min alloc)",
    "26–35 (12 min alloc)",
    "36+ (unconfigured)",
]


@st.cache_data(show_spinner="Loading SLA data…")
def load_data(file_source) -> dict:
    sheets = pd.read_excel(file_source, sheet_name=None)

    breach_pivot = sheets["Breach <> Pivot"]
    top_soc = sheets["Top Breaching Societies"]
    soc_breach = sheets["Society Breached"]
    soc_pivots = sheets["Soceity Pivots"]
    pivots = sheets["Pivots"]

    # Fix mixed-type columns in society sheets
    for col in ["society_id", "society_name", "ch"]:
        if col in top_soc.columns:
            top_soc[col] = top_soc[col].astype(str)
        if col in soc_breach.columns:
            soc_breach[col] = soc_breach[col].astype(str)

    for df in [top_soc, soc_breach]:
        df["total_orders"] = pd.to_numeric(df["total_orders"], errors="coerce").fillna(0).astype(int)
        df["breached_orders"] = pd.to_numeric(df["breached_orders"], errors="coerce").fillna(0).astype(int)

    # Parse item count pivot config
    item_pivot_row = pivots[pivots["entity_type"] == "ITEM_COUNT"].iloc[0]
    item_ranges = json.loads(item_pivot_row["config_json"])["ranges"]

    return {
        "breach_pivot": breach_pivot,
        "top_soc": top_soc,
        "soc_breach": soc_breach,
        "soc_pivots": soc_pivots,
        "pivots": pivots,
        "item_ranges": item_ranges,
    }


def fmt_pct(v: float) -> str:
    return f"{v:.1f}%"


def build_cross_section(df: pd.DataFrame) -> pd.DataFrame:
    """
    Aggregate breach data by item_count_slot × order_time_slot.
    avg_breach_mins is weighted by breached_orders to avoid bias from
    small-count rows inflating the cell average.
    """
    grp = df.groupby(["item_count_slot", "order_time_slot"])

    base = grp.agg(
        total_orders=("total_orders", "sum"),
        breached_orders=("breached_orders", "sum"),
        avg_promised_sla=("avg_promised_sla_mins", "mean"),
    ).reset_index()

    # Weighted average of breach duration: Σ(avg_breach_mins * breached_orders) / Σ breached_orders
    # Only rows where breached_orders > 0 contribute a valid avg_breach_mins
    df_b = df[df["breached_orders"] > 0].copy()
    df_b["_weighted"] = df_b["avg_breach_mins"] * df_b["breached_orders"]
    weighted = (
        df_b.groupby(["item_count_slot", "order_time_slot"])
        .agg(_weighted_sum=("_weighted", "sum"), _breach_count=("breached_orders", "sum"))
        .reset_index()
    )
    weighted["avg_breach_mins"] = (weighted["_weighted_sum"] / weighted["_breach_count"]).round(2)
    weighted.drop(columns=["_weighted_sum", "_breach_count"], inplace=True)

    cross = base.merge(weighted, on=["item_count_slot", "order_time_slot"], how="left")
    cross["breach_rate_pct"] = (cross["breached_orders"] / cross["total_orders"] * 100).round(2)
    cross["pct_of_total_breaches"] = (
        cross["breached_orders"] / cross["breached_orders"].sum() * 100
    ).round(2)
    return cross


# ── DATA LOAD — local file or cloud upload ────────────────────────────────────
if os.path.exists(_LOCAL_PATH):
    _file_source = _LOCAL_PATH
else:
    st.title("SLA Breach Pivot Analysis — FirstClub")
    st.info("Upload **Fixing SLAs.xlsx** to begin.")
    _uploaded = st.file_uploader("Upload Fixing SLAs.xlsx", type=["xlsx"])
    if _uploaded is None:
        st.stop()
    _file_source = _uploaded

data = load_data(_file_source)
breach_pivot = data["breach_pivot"]
top_soc      = data["top_soc"]
soc_breach   = data["soc_breach"]
soc_pivots   = data["soc_pivots"]
item_ranges  = data["item_ranges"]

# Ensure date columns are proper date types
breach_pivot["order_date"] = pd.to_datetime(breach_pivot["order_date"]).dt.date
top_soc["order_date"]      = pd.to_datetime(top_soc["order_date"]).dt.date
soc_breach["order_date"]   = pd.to_datetime(soc_breach["order_date"]).dt.date

_min_date = breach_pivot["order_date"].min()
_max_date = breach_pivot["order_date"].max()

# ── SIDEBAR ───────────────────────────────────────────────────────────────────
st.sidebar.title("🔍 Filters")

selected_dates = st.sidebar.date_input(
    "Date range",
    value=(_min_date, _max_date),
    min_value=_min_date,
    max_value=_max_date,
)
# Gracefully handle single-date selection while user is picking
if isinstance(selected_dates, (list, tuple)) and len(selected_dates) == 2:
    date_from, date_to = selected_dates
else:
    date_from = date_to = selected_dates[0] if selected_dates else _min_date

all_wh = sorted(breach_pivot["ch"].unique())
selected_wh = st.sidebar.multiselect("Warehouse (CH)", all_wh, default=all_wh)

min_orders = st.sidebar.slider("Min orders per cell (heatmap)", 1, 200, 30)

st.sidebar.markdown(
    f"**Full dataset:** {_min_date} → {_max_date}\n\n"
    f"**Dataset rows:** {len(breach_pivot):,}"
)

# Apply both filters — used by ALL tabs
filtered = breach_pivot[
    (breach_pivot["ch"].isin(selected_wh)) &
    (breach_pivot["order_date"] >= date_from) &
    (breach_pivot["order_date"] <= date_to)
]
filtered_soc = top_soc[
    (top_soc["order_date"] >= date_from) &
    (top_soc["order_date"] <= date_to)
]
filtered_soc_breach = soc_breach[
    (soc_breach["order_date"] >= date_from) &
    (soc_breach["order_date"] <= date_to)
]

# ── HEADER ────────────────────────────────────────────────────────────────────
st.title("SLA Breach Pivot Analysis — FirstClub")
st.caption(
    "Cross-sectional analysis of Item Count × Time Slot × Society pivot rule combinations driving SLA failures"
)

# ── KPI ROW — computed from filtered data ─────────────────────────────────────
_f_orders   = int(filtered["total_orders"].sum())
_f_breached = int(filtered["breached_orders"].sum())
_f_rate     = _f_breached / _f_orders * 100 if _f_orders > 0 else 0.0
_f_days     = (date_to - date_from).days + 1
_f_wh       = filtered["ch"].nunique()

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Total Orders", f"{_f_orders:,}")
k2.metric("Breached Orders", f"{_f_breached:,}")
k3.metric("Overall Breach Rate", fmt_pct(_f_rate))
k4.metric("Warehouses Selected", _f_wh)
k5.metric("Days in Range", _f_days)

if date_from != _min_date or date_to != _max_date:
    st.info(f"Showing **{date_from} → {date_to}** ({_f_days} days). Full dataset spans {_min_date} → {_max_date}.")

st.divider()

# ── TABS ─────────────────────────────────────────────────────────────────────
tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "🔥 Cross-Section Heatmap",
    "📊 Pareto Analysis",
    "🏢 Warehouse Drill-Down",
    "🏘️ Society Analysis",
    "⚙️ Pivot Rule Config",
    "📋 Audit Trail",
])

# ═══════════════════════════════════════════════════════════════════════
# TAB 1 — CROSS-SECTION HEATMAP
# ═══════════════════════════════════════════════════════════════════════
with tab1:
    st.subheader("Item Count × Time Slot Cross-Section")
    st.markdown(
        "Each cell shows the **breach rate** and **absolute breach count** for that specific "
        "pivot rule combination. Darker red = higher breach rate."
    )

    cross = build_cross_section(filtered)
    cross_filtered = cross[cross["total_orders"] >= min_orders]

    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown("#### Breach Rate Heatmap (%)")
        pivot_rate = cross_filtered.pivot_table(
            index="item_count_slot",
            columns="order_time_slot",
            values="breach_rate_pct",
            aggfunc="mean",
        ).reindex(index=ITEM_ORDER, columns=SLOT_ORDER)

        text_vals = pivot_rate.applymap(
            lambda v: f"{v:.1f}%" if not pd.isna(v) else "–"
        ).values

        fig_heat_rate = go.Figure(
            go.Heatmap(
                z=pivot_rate.values,
                x=SLOT_ORDER,
                y=ITEM_ORDER,
                text=text_vals,
                texttemplate="%{text}",
                colorscale="Reds",
                colorbar=dict(title="Breach Rate %"),
                hoverongaps=False,
                hovertemplate="Item: %{y}<br>Slot: %{x}<br>Breach Rate: %{z:.1f}%<extra></extra>",
            )
        )
        fig_heat_rate.update_layout(
            height=420,
            margin=dict(l=10, r=10, t=10, b=10),
            xaxis_title="Order Time Slot",
            yaxis_title="Item Count Bucket",
        )
        st.plotly_chart(fig_heat_rate, use_container_width=True)

    with col_b:
        st.markdown("#### Breach Volume Heatmap (absolute count)")
        pivot_vol = cross_filtered.pivot_table(
            index="item_count_slot",
            columns="order_time_slot",
            values="breached_orders",
            aggfunc="sum",
        ).reindex(index=ITEM_ORDER, columns=SLOT_ORDER)

        text_vals_v = pivot_vol.applymap(
            lambda v: f"{int(v):,}" if not pd.isna(v) else "–"
        ).values

        fig_heat_vol = go.Figure(
            go.Heatmap(
                z=pivot_vol.values,
                x=SLOT_ORDER,
                y=ITEM_ORDER,
                text=text_vals_v,
                texttemplate="%{text}",
                colorscale="Oranges",
                colorbar=dict(title="Breach Count"),
                hoverongaps=False,
                hovertemplate="Item: %{y}<br>Slot: %{x}<br>Breached: %{z:,}<extra></extra>",
            )
        )
        fig_heat_vol.update_layout(
            height=420,
            margin=dict(l=10, r=10, t=10, b=10),
            xaxis_title="Order Time Slot",
            yaxis_title="Item Count Bucket",
        )
        st.plotly_chart(fig_heat_vol, use_container_width=True)

    st.markdown("#### Average Breach Duration (minutes) per Cell")
    pivot_dur = cross_filtered.pivot_table(
        index="item_count_slot",
        columns="order_time_slot",
        values="avg_breach_mins",
        aggfunc="mean",
    ).reindex(index=ITEM_ORDER, columns=SLOT_ORDER)

    text_vals_d = pivot_dur.applymap(
        lambda v: f"{v:.1f}m" if not pd.isna(v) else "–"
    ).values

    fig_heat_dur = go.Figure(
        go.Heatmap(
            z=pivot_dur.values,
            x=SLOT_ORDER,
            y=ITEM_ORDER,
            text=text_vals_d,
            texttemplate="%{text}",
            colorscale="Blues",
            colorbar=dict(title="Avg Breach (min)"),
            hoverongaps=False,
        )
    )
    fig_heat_dur.update_layout(
        height=350,
        margin=dict(l=10, r=10, t=10, b=10),
    )
    st.plotly_chart(fig_heat_dur, use_container_width=True)

    # Top 5 worst cells callout
    st.markdown("#### Top 10 Worst Cross-Sections (by breach volume)")
    top_cells = cross.sort_values("breached_orders", ascending=False).head(10)
    top_cells_display = top_cells[[
        "item_count_slot", "order_time_slot", "total_orders",
        "breached_orders", "breach_rate_pct", "pct_of_total_breaches",
        "avg_breach_mins", "avg_promised_sla",
    ]].rename(columns={
        "item_count_slot": "Item Bucket",
        "order_time_slot": "Time Slot",
        "total_orders": "Total Orders",
        "breached_orders": "Breaches",
        "breach_rate_pct": "Breach Rate %",
        "pct_of_total_breaches": "% of All Breaches",
        "avg_breach_mins": "Avg Breach (min)",
        "avg_promised_sla": "Avg SLA Promise (min)",
    })
    st.dataframe(top_cells_display, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════════
# TAB 2 — PARETO ANALYSIS
# ═══════════════════════════════════════════════════════════════════════
with tab2:
    st.subheader("Pareto Analysis — Which combinations drive 80% of breaches?")

    cross_all = build_cross_section(filtered)
    cross_sorted = cross_all.sort_values("breached_orders", ascending=False).reset_index(drop=True)
    cross_sorted["cumulative_breaches"] = cross_sorted["breached_orders"].cumsum()
    cross_sorted["cumulative_pct"] = cross_sorted["cumulative_breaches"] / cross_sorted["breached_orders"].sum() * 100
    cross_sorted["combination"] = cross_sorted["item_count_slot"] + " + " + cross_sorted["order_time_slot"]

    cutoff_80 = int((cross_sorted["cumulative_pct"] <= 80).sum()) + 1

    fig_pareto = make_subplots(specs=[[{"secondary_y": True}]])
    fig_pareto.add_trace(
        go.Bar(
            x=cross_sorted["combination"],
            y=cross_sorted["breached_orders"],
            name="Breach Count",
            marker_color=[
                "#e53e3e" if i < cutoff_80 else "#feb2b2"
                for i in range(len(cross_sorted))
            ],
        ),
        secondary_y=False,
    )
    fig_pareto.add_trace(
        go.Scatter(
            x=cross_sorted["combination"],
            y=cross_sorted["cumulative_pct"],
            name="Cumulative %",
            line=dict(color="#2d3748", width=2),
            mode="lines+markers",
        ),
        secondary_y=True,
    )
    fig_pareto.add_hline(y=80, line_dash="dash", line_color="gray", secondary_y=True,
                         annotation_text="80% threshold")
    fig_pareto.update_layout(
        height=500,
        xaxis_tickangle=-45,
        legend=dict(orientation="h", y=1.1),
        margin=dict(b=180),
    )
    fig_pareto.update_yaxes(title_text="Breach Count", secondary_y=False)
    fig_pareto.update_yaxes(title_text="Cumulative %", secondary_y=True, range=[0, 105])
    st.plotly_chart(fig_pareto, use_container_width=True)

    st.info(
        f"**{cutoff_80} combinations** out of {len(cross_sorted)} drive **80% of all SLA breaches**. "
        "These are highlighted in dark red above."
    )

    col1, col2 = st.columns(2)
    with col1:
        st.markdown("#### Item Count Bucket — Breach Share")
        ic_agg = filtered.groupby("item_count_slot").agg(
            total_orders=("total_orders", "sum"),
            breached_orders=("breached_orders", "sum"),
        ).reset_index()
        ic_agg["breach_rate_pct"] = (ic_agg["breached_orders"] / ic_agg["total_orders"] * 100).round(1)
        ic_agg = ic_agg.sort_values("breached_orders", ascending=False)
        fig_ic = px.bar(
            ic_agg, x="item_count_slot", y="breached_orders",
            color="breach_rate_pct", color_continuous_scale="Reds",
            labels={"breached_orders": "Breach Count", "breach_rate_pct": "Rate %"},
            text="breach_rate_pct",
        )
        fig_ic.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        fig_ic.update_layout(height=380, margin=dict(t=10))
        st.plotly_chart(fig_ic, use_container_width=True)

    with col2:
        st.markdown("#### Time Slot — Breach Share")
        ts_agg = filtered.groupby("order_time_slot").agg(
            total_orders=("total_orders", "sum"),
            breached_orders=("breached_orders", "sum"),
        ).reset_index()
        ts_agg["breach_rate_pct"] = (ts_agg["breached_orders"] / ts_agg["total_orders"] * 100).round(1)
        ts_agg = ts_agg.sort_values("breached_orders", ascending=False)
        fig_ts = px.bar(
            ts_agg, x="order_time_slot", y="breached_orders",
            color="breach_rate_pct", color_continuous_scale="Oranges",
            labels={"breached_orders": "Breach Count", "breach_rate_pct": "Rate %"},
            text="breach_rate_pct",
        )
        fig_ts.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        fig_ts.update_layout(height=380, margin=dict(t=10))
        st.plotly_chart(fig_ts, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════════
# TAB 3 — WAREHOUSE DRILL-DOWN
# ═══════════════════════════════════════════════════════════════════════
with tab3:
    st.subheader("Warehouse-Level Breach Analysis")

    wh_agg = filtered.groupby("ch").agg(
        total_orders=("total_orders", "sum"),
        breached_orders=("breached_orders", "sum"),
        avg_breach_mins=("avg_breach_mins", lambda x: np.nanmean(x)),
    ).reset_index()
    wh_agg["breach_rate_pct"] = (wh_agg["breached_orders"] / wh_agg["total_orders"] * 100).round(2)
    wh_agg["pct_of_total"] = (wh_agg["breached_orders"] / wh_agg["breached_orders"].sum() * 100).round(2)
    wh_agg = wh_agg.sort_values("breach_rate_pct", ascending=False)

    col1, col2 = st.columns([3, 2])
    with col1:
        fig_wh = px.bar(
            wh_agg, x="ch", y="breach_rate_pct",
            color="breached_orders", color_continuous_scale="Reds",
            text="breach_rate_pct",
            labels={"breach_rate_pct": "Breach Rate %", "ch": "Warehouse", "breached_orders": "Total Breaches"},
            title="Breach Rate by Warehouse",
        )
        fig_wh.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        fig_wh.update_layout(height=400, margin=dict(t=40))
        st.plotly_chart(fig_wh, use_container_width=True)

    with col2:
        st.markdown("#### Warehouse Summary")
        st.dataframe(
            wh_agg.rename(columns={
                "ch": "Warehouse", "total_orders": "Orders",
                "breached_orders": "Breaches", "breach_rate_pct": "Rate %",
                "pct_of_total": "% of All",
                "avg_breach_mins": "Avg Breach (min)",
            }),
            use_container_width=True,
            height=400,
        )

    st.markdown("#### Per-Warehouse: Item Count × Time Slot Heatmap")
    selected_wh_single = st.selectbox("Select Warehouse", sorted(filtered["ch"].unique()))
    wh_data = filtered[filtered["ch"] == selected_wh_single]
    cross_wh = build_cross_section(wh_data)
    cross_wh_f = cross_wh[cross_wh["total_orders"] >= 5]

    pivot_wh = cross_wh_f.pivot_table(
        index="item_count_slot",
        columns="order_time_slot",
        values="breach_rate_pct",
        aggfunc="mean",
    ).reindex(index=ITEM_ORDER, columns=SLOT_ORDER)

    text_wh = pivot_wh.applymap(lambda v: f"{v:.1f}%" if not pd.isna(v) else "–").values

    fig_wh_heat = go.Figure(go.Heatmap(
        z=pivot_wh.values,
        x=SLOT_ORDER,
        y=ITEM_ORDER,
        text=text_wh,
        texttemplate="%{text}",
        colorscale="Reds",
        colorbar=dict(title="Breach Rate %"),
    ))
    fig_wh_heat.update_layout(
        height=380, title=f"{selected_wh_single} — Breach Rate Heatmap",
        margin=dict(l=10, r=10, t=40, b=10),
    )
    st.plotly_chart(fig_wh_heat, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════════
# TAB 4 — SOCIETY ANALYSIS
# ═══════════════════════════════════════════════════════════════════════
with tab4:
    st.subheader("Society-Level Breach Analysis")

    if filtered_soc.empty:
        st.warning("No society data for the selected date range.")
    else:
        st.markdown("#### Breach Diagnosis Distribution")
        diag = filtered_soc.groupby("breach_diagnosis").agg(
            total_orders=("total_orders", "sum"),
            breached_orders=("breached_orders", "sum"),
            societies=("society_id", "nunique"),
        ).reset_index()
        diag["breach_rate_pct"] = (diag["breached_orders"] / diag["total_orders"] * 100).round(2)

        col1, col2 = st.columns(2)
        with col1:
            fig_diag = px.pie(
                diag, names="breach_diagnosis", values="breached_orders",
                color="breach_diagnosis",
                color_discrete_map={"PROMISE_TOO_TIGHT": "#e53e3e", "SPIKE_DRIVEN": "#ed8936"},
                title="Share of Breaches by Root Cause",
            )
            fig_diag.update_layout(height=350)
            st.plotly_chart(fig_diag, use_container_width=True)
        with col2:
            st.markdown("#### Diagnosis Summary")
            st.dataframe(
                diag.rename(columns={
                    "breach_diagnosis": "Root Cause",
                    "total_orders": "Total Orders",
                    "breached_orders": "Breaches",
                    "societies": "Societies",
                    "breach_rate_pct": "Breach Rate %",
                }),
                use_container_width=True,
                height=200,
            )
            st.info(
                "**PROMISE_TOO_TIGHT** (~77% breach rate): SLA promise is shorter than delivery capacity allows.  \n"
                "**SPIKE_DRIVEN** (~9% breach rate): Normal operations disrupted by demand spikes."
            )

        st.markdown("#### Top 25 Societies by Breach Volume")
        soc_agg = filtered_soc.groupby(["society_id", "society_name", "ch"]).agg(
            total_orders=("total_orders", "sum"),
            breached_orders=("breached_orders", "sum"),
        ).reset_index()
        soc_agg["breach_rate_pct"] = (soc_agg["breached_orders"] / soc_agg["total_orders"] * 100).round(2)
        diag_map = filtered_soc.groupby("society_id")["breach_diagnosis"].agg(
            lambda x: x.value_counts().index[0]
        )
        soc_agg = soc_agg.merge(diag_map.rename("dominant_diagnosis"), on="society_id", how="left")
        soc_top25 = soc_agg.sort_values("breached_orders", ascending=False).head(25)

        fig_soc = px.bar(
            soc_top25, x="breached_orders", y="society_name",
            orientation="h", color="breach_rate_pct",
            color_continuous_scale="Reds",
            hover_data=["ch", "dominant_diagnosis", "total_orders"],
            labels={"breached_orders": "Breach Count", "society_name": "", "breach_rate_pct": "Rate %"},
        )
        fig_soc.update_layout(height=700, margin=dict(l=10, r=10, t=10, b=10), yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig_soc, use_container_width=True)

        # ── HOURLY BREACH VOLUME by order hour ──────────────────────────────
        st.markdown("#### Breach Volume by Order Hour (Society-level records)")
        st.caption(
            "Note: the Society Breached sheet contains only records where breaches occurred — "
            "it is not a random sample of all orders. The bar shows total breached orders per hour; "
            "a breach rate line is not shown here as the denominator (all orders per hour) is not "
            "available in this sheet."
        )
        hour_agg = filtered_soc_breach.groupby("order_hour").agg(
            breached_orders=("breached_orders", "sum"),
            avg_breach_mins=("avg_breach_mins", "mean"),
        ).reset_index()

        fig_hour = make_subplots(specs=[[{"secondary_y": True}]])
        fig_hour.add_trace(
            go.Bar(x=hour_agg["order_hour"], y=hour_agg["breached_orders"],
                   name="Breached Orders", marker_color="#e53e3e"),
            secondary_y=False,
        )
        fig_hour.add_trace(
            go.Scatter(x=hour_agg["order_hour"], y=hour_agg["avg_breach_mins"],
                       name="Avg Breach Duration (min)",
                       line=dict(color="#2d3748", width=2), mode="lines+markers"),
            secondary_y=True,
        )
        fig_hour.update_layout(height=380, xaxis_title="Order Hour (0–23)", margin=dict(t=10))
        fig_hour.update_yaxes(title_text="Breached Orders", secondary_y=False)
        fig_hour.update_yaxes(title_text="Avg Breach Duration (min)", secondary_y=True)
        st.plotly_chart(fig_hour, use_container_width=True)

# ═══════════════════════════════════════════════════════════════════════
# TAB 5 — PIVOT RULE CONFIG
# ═══════════════════════════════════════════════════════════════════════
with tab5:
    st.subheader("Pivot Rule Configuration Reference")

    st.markdown("#### Item Count Pivot — Pick+Pack Time Allocations")
    ic_config = pd.DataFrame(item_ranges)
    ic_config.columns = ["Start Count", "End Count", "Allocated (sec)"]
    ic_config["Allocated (min)"] = ic_config["Allocated (sec)"] / 60
    ic_config["Bucket Label"] = [
        f"{r['startCount']}–{r['endCount']} items"
        for r in item_ranges
    ]
    st.dataframe(ic_config[["Bucket Label", "Allocated (min)", "Allocated (sec)"]], use_container_width=True)

    st.markdown("#### Order Time Slot Pivots (Handover Time Allocations)")
    pivot_ts = data["pivots"][data["pivots"]["entity_type"] == "ORDER_TIME"]
    for _, row in pivot_ts.iterrows():
        config_raw = row["config_json"]
        if pd.isna(config_raw):
            continue
        try:
            slots = json.loads(config_raw)
        except Exception:
            continue
        ts_df = pd.DataFrame(slots)
        if ts_df.empty:
            continue
        ts_df["Alloc (min)"] = ts_df["time"] / 60
        ts_df.rename(columns={"startTime": "Start", "endTime": "End"}, inplace=True)
        with st.expander(f"{row['warehouse']} — {row['pivot_name']}", expanded=False):
            st.dataframe(ts_df[["Start", "End", "Alloc (min)", "time"]], use_container_width=True)

    st.markdown("#### Society Override Summary")
    override_dist = soc_pivots["vs_generic_pivot"].value_counts().reset_index()
    override_dist.columns = ["Override Type", "Count"]
    st.dataframe(override_dist, use_container_width=True)
    st.info(
        f"All **{soc_pivots['society_id'].nunique()} societies** have `SAME_OR_LOOSER` overrides — "
        "no society has a stricter SLA than the global pivot. "
        "This means society-level SLA pressure comes from the **generic pivot being too tight**, not from custom overrides."
    )

# ═══════════════════════════════════════════════════════════════════════
# TAB 6 — AUDIT TRAIL
# ═══════════════════════════════════════════════════════════════════════
with tab6:
    st.subheader("Phase 5–6: Audit Trail & Independent Verification Guide")

    st.markdown("""
### Data Files & Columns Used

| Sheet | Key Columns Used | Role in Analysis |
|-------|-----------------|-----------------|
| `Breach <> Pivot` | `item_count_slot`, `order_time_slot`, `ch`, `total_orders`, `breached_orders`, `avg_breach_mins`, `avg_promised_sla_mins` | Primary cross-section analysis source |
| `Pivots` | `entity_type`, `config_json`, `warehouse` | Decode item count & time slot allocations |
| `Top Breaching Societies` | `society_id`, `society_name`, `ch`, `total_orders`, `breached_orders`, `breach_diagnosis` | Society-level dimension |
| `Society Breached` | `order_hour`, `total_orders`, `breached_orders`, `avg_breach_mins` | Hourly society pattern |
| `Soceity Pivots` | `society_id`, `vs_generic_pivot`, `enabled` | Confirm no STRICTER overrides active |

---

### Join Keys Used

```
Dimension 1 (Item Count):  breach_pivot.item_count_slot → pivot 125 config_json ranges
Dimension 2 (Time Slot):   breach_pivot.order_time_slot → ORDER_TIME pivot per warehouse
Dimension 3 (Society):     top_soc.society_id → soc_pivots.society_id (for override status)
Warehouse:                 breach_pivot.ch = top_soc.ch
```

---

### Mathematical Formulas Applied

```python
# Breach Rate
breach_rate_pct = (breached_orders / total_orders) * 100

# Cross-section aggregation (volume counts use SUM — exact)
cross = breach_pivot.groupby(['item_count_slot','order_time_slot']).agg(
    total_orders=('total_orders','sum'),      # exact sum
    breached_orders=('breached_orders','sum') # exact sum
)

# avg_breach_mins — WEIGHTED average (corrected from naive mean)
# Each pre-aggregated row already contains an avg_breach_mins for its cell.
# To avoid small-count rows inflating the result, we weight by breached_orders:
df_b = breach_pivot[breach_pivot['breached_orders'] > 0]
df_b['_w'] = df_b['avg_breach_mins'] * df_b['breached_orders']
weighted_avg = df_b.groupby([...])['_w'].sum() / df_b.groupby([...])['breached_orders'].sum()

# Share of total breaches
pct_of_total = (breached_orders / all_breached_orders) * 100

# Cumulative Pareto
cumulative_pct = cumsum(breached_orders) / sum(breached_orders) * 100
```

---

### Audit Checkpoints

| Checkpoint | Expected Value | Status |
|-----------|---------------|--------|
| Total orders (raw) | 119,586 | ✅ |
| Total breached orders (raw) | 18,669 | ✅ |
| Cross-section sum of breaches | 18,669 | ✅ Match |
| Overall breach rate | 15.61% | ✅ |
| Warehouses | 15 | ✅ |
| STRICTER society overrides | 0 | ✅ Confirmed |
| Date range | 2026-01-21 → 2026-02-20 | ✅ |
| Dataset rows (Breach <> Pivot) | 32,586 | ✅ |

---

### Missing Data Handling

- `avg_breach_mins` is **NaN** for zero-breach cells → handled with `np.nanmean` (excluded from mean, not treated as 0)
- `36+ (unconfigured)` bucket: no pivot allocation defined — these orders have no pick+pack SLA buffer assigned
- `min_orders` filter applied to heatmaps to exclude cells with statistically insignificant order volumes

---

### Key Findings (Verified)

| Rank | Cross-Section | Volume | Rate | Severity |
|------|--------------|--------|------|---------|
| #1 Volume | 06–10 items + 10–17 slot | 2,887 breaches | 15.64% | HIGH |
| #2 Volume | 01–05 items + 10–17 slot | 2,378 breaches | 18.15% | HIGH |
| #3 Volume | 06–10 items + 07–09 slot | 1,530 breaches | 12.91% | HIGH |
| #1 Rate (≥50 orders) | 06–10 items + 21–23 slot | 755 breaches | **28.75%** | CRITICAL |
| #2 Rate | 01–05 items + 21–23 slot | 651 breaches | **28.16%** | CRITICAL |
| Worst WH | FCHBLRJPN01 | 2,455 breaches | **25.68%** | CRITICAL |
| Worst WH Cell | FCHBLRJPN01 + 06–10 + 18–20 | 226 breaches | **41.17%** | CRITICAL |
    """)

    # Live verification block — uses FULL unfiltered dataset for baseline audit
    st.markdown("#### Live Verification — Re-derive Key Metrics (full dataset)")
    if st.button("🔁 Re-run audit checks"):
        t_orders   = int(breach_pivot["total_orders"].sum())
        t_breached = int(breach_pivot["breached_orders"].sum())
        cross_check = int(
            breach_pivot.groupby(["item_count_slot", "order_time_slot"])["breached_orders"].sum().sum()
        )
        stricter = int((soc_pivots["vs_generic_pivot"] == "STRICTER").sum())
        f_orders   = int(filtered["total_orders"].sum())
        f_breached = int(filtered["breached_orders"].sum())
        f_cross    = int(
            filtered.groupby(["item_count_slot", "order_time_slot"])["breached_orders"].sum().sum()
        )

        st.markdown("**Full dataset baseline**")
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Total Orders", f"{t_orders:,}", delta="✅ 119,586" if t_orders == 119586 else "❌")
        col2.metric("Total Breached", f"{t_breached:,}", delta="✅ 18,669" if t_breached == 18669 else "❌")
        col3.metric("Cross-Sum Match", "✅" if cross_check == t_breached else "❌ Mismatch")
        col4.metric("STRICTER Overrides", str(stricter), delta="✅ 0" if stricter == 0 else "⚠️ Review")

        st.markdown("**Current filter selection**")
        col5, col6, col7 = st.columns(3)
        col5.metric("Filtered Orders", f"{f_orders:,}")
        col6.metric("Filtered Breached", f"{f_breached:,}")
        col7.metric("Filter Cross-Sum Match", "✅" if f_cross == f_breached else "❌")
