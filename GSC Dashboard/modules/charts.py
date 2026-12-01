"""
Plotly Chart Generators for Google Search Console (GSC) Analytics Dashboard
Features:
- Dedicated Channel color schemes:
    * Google Search: #1A73E8 (Classic Google Blue)
    * Google Discover: #FF7043 / #F2994A (Vibrant Warm Tangerine)
    * Google News: #0F9D58 (Emerald Green)
- Dual-axis time series (Clicks/Impressions vs CTR/Avg Position with inverted rank axis)
- Section comparison bar charts and multi-line time series
- Bubble charts: CTR vs Average Position sized by Clicks
- Section growth/decline divergence charts
- Channel share donut charts
- 100% pure line charts for all performance time series!
"""

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from typing import List, Optional

# Color Design System
COLOR_SEARCH = "#1A73E8"
COLOR_SEARCH_LIGHT = "#8AB4F8"
COLOR_DISCOVER = "#FF7043"
COLOR_DISCOVER_LIGHT = "#FFAB91"
COLOR_NEWS = "#0F9D58"
COLOR_NEWS_LIGHT = "#81C995"

CHANNEL_COLORS = {
    "Google Search": COLOR_SEARCH,
    "Google Discover": COLOR_DISCOVER,
    "Google News": COLOR_NEWS
}

SECTION_PALETTE = [
    "#1A73E8", "#FF7043", "#0F9D58", "#9C27B0", "#E91E63", 
    "#00BCD4", "#FF9800", "#3F51B5", "#4CAF50", "#795548", 
    "#607D8B", "#673AB7", "#009688", "#E65100"
]

FONT_FAMILY = "Inter, -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif"


def get_base_layout(title: str = "", height: int = 400) -> dict:
    """Returns a clean, modern base layout for Plotly figures."""
    layout = dict(
        font=dict(family=FONT_FAMILY, color="#4B5563"),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        xaxis=dict(showgrid=False, zeroline=False),
        yaxis=dict(showgrid=False, zeroline=False),
        height=height,
        margin=dict(l=40, r=40, t=65, b=40),
        hovermode="x unified",
        hoverlabel=dict(
            bgcolor="#1F2937",
            font_size=12,
            font_family=FONT_FAMILY,
            font_color="#FFFFFF"
        ),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.03,
            xanchor="right",
            x=1,
            font=dict(size=12)
        )
    )
    if title:
        layout["title"] = dict(
            text=f"<b>{title}</b>",
            font=dict(family=FONT_FAMILY, size=15, color="#1F2937"),
            x=0.01,
            y=0.98,
            xanchor="left"
        )
    return layout


def _millions_axis_kwargs(y_series_list: list) -> dict:
    """Returns tickvals/ticktext formatted in Millions (M) for large volume axes while keeping raw data intact for full-number hover."""
    import math
    vals = []
    for seq in y_series_list:
        if seq is not None:
            for v in seq:
                if pd.notna(v):
                    vals.append(float(v))
    max_v = max(vals) if vals else 0.0
    if max_v < 10_000:
        return dict(tickformat=",d")

    step_raw = max_v / 5.0
    exp = 10 ** math.floor(math.log10(step_raw)) if step_raw > 0 else 1
    ratio = step_raw / exp
    nice = 10
    for cand in [1, 2, 2.5, 5, 10]:
        if ratio <= cand:
            nice = cand
            break
    step = nice * exp
    ticks = [i * step for i in range(7) if i * step <= max_v * 1.15]
    if len(ticks) < 2:
        ticks = [0.0, max_v]

    tick_text = []
    for t in ticks:
        if t == 0:
            tick_text.append("0")
        else:
            m_val = t / 1_000_000.0
            if m_val >= 10:
                s = f"{m_val:,.1f}".rstrip("0").rstrip(".")
            else:
                s = f"{m_val:,.2f}".rstrip("0").rstrip(".")
            tick_text.append(f"{s}M")
    return dict(tickmode="array", tickvals=ticks, ticktext=tick_text)


def create_channels_trend_chart(
    df: pd.DataFrame,
    granularity: str = "Daily",
    metric: str = "Clicks",
    chart_type: str = "Line"
) -> go.Figure:
    """
    Chart comparing Clicks, Impressions, or Both (Dual Axis) over time across Search, Discover, and News.
    Supports both Line (default) and grouped Bar charts!
    """
    channels = ["Google Search", "Google Discover", "Google News"]
    is_compare = "Compare" in metric or "Both" in metric
    use_bar = "Bar" in chart_type

    if is_compare:
        fig = make_subplots(specs=[[{"secondary_y": True}]])
    else:
        fig = go.Figure()

    for ch in channels:
        ch_df = df[df["Channel"] == ch]
        if ch_df.empty:
            continue

        if granularity == "Weekly":
            grouped = ch_df.groupby(pd.Grouper(key="Date", freq="W-SUN")).agg(
                Clicks=("Clicks", "sum"),
                Impressions=("Impressions", "sum")
            ).reset_index()
            x_vals = grouped["Date"].dt.strftime("%Y-%m-%d")
        elif granularity == "Monthly":
            grouped = ch_df.groupby(pd.Grouper(key="Date", freq="MS")).agg(
                Clicks=("Clicks", "sum"),
                Impressions=("Impressions", "sum")
            ).reset_index()
            x_vals = grouped["Date"].dt.strftime("%b %Y")
        else:
            grouped = ch_df.groupby("Date").agg(
                Clicks=("Clicks", "sum"),
                Impressions=("Impressions", "sum")
            ).reset_index()
            x_vals = grouped["Date"].dt.strftime("%Y-%m-%d")

        color = CHANNEL_COLORS.get(ch, "#6B7280")

        if is_compare:
            if use_bar:
                fig.add_trace(
                    go.Bar(
                        x=x_vals,
                        y=grouped["Clicks"],
                        name=f"{ch} (Clicks)",
                        marker_color=color,
                        offsetgroup=f"{ch}_c",
                        opacity=0.9,
                        hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} clicks<extra></extra>"
                    ),
                    secondary_y=False
                )
                fig.add_trace(
                    go.Bar(
                        x=x_vals,
                        y=grouped["Impressions"],
                        name=f"{ch} (Impr)",
                        marker_color=color,
                        offsetgroup=f"{ch}_i",
                        opacity=0.45,
                        hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} impr<extra></extra>"
                    ),
                    secondary_y=True
                )
            else:
                # Primary axis: Clicks (Solid lines)
                fig.add_trace(
                    go.Scatter(
                        x=x_vals,
                        y=grouped["Clicks"],
                        mode="lines+markers",
                        name=f"{ch} (Clicks)",
                        line=dict(color=color, width=2.8),
                        marker=dict(size=4),
                        hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} clicks<extra></extra>"
                    ),
                    secondary_y=False
                )
                # Secondary axis: Impressions (Dashed lines)
                fig.add_trace(
                    go.Scatter(
                        x=x_vals,
                        y=grouped["Impressions"],
                        mode="lines",
                        name=f"{ch} (Impr)",
                        line=dict(color=color, width=2.0, dash="dash"),
                        hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} impr<extra></extra>"
                    ),
                    secondary_y=True
                )
        else:
            y_col = "Impressions" if "Impression" in metric else "Clicks"
            unit_label = "impressions" if y_col == "Impressions" else "clicks"
            if use_bar:
                fig.add_trace(go.Bar(
                    x=x_vals,
                    y=grouped[y_col],
                    name=ch,
                    marker_color=color,
                    opacity=0.88,
                    hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:,.0f}} {unit_label}<extra></extra>"
                ))
            else:
                fig.add_trace(go.Scatter(
                    x=x_vals,
                    y=grouped[y_col],
                    mode="lines+markers",
                    name=ch,
                    line=dict(color=color, width=2.8),
                    marker=dict(size=4),
                    hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:,.0f}} {unit_label}<extra></extra>"
                ))

    if is_compare:
        layout = get_base_layout(f"Channels Comparison: Clicks vs Impressions ({granularity})", height=440)
        if use_bar:
            layout["barmode"] = "group"
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>Clicks</b>", showgrid=False, zeroline=False, **_millions_axis_kwargs([df["Clicks"]]), secondary_y=False)
        fig.update_yaxes(title_text="<b>Impressions</b>", showgrid=False, zeroline=False, **_millions_axis_kwargs([df["Impressions"]]), secondary_y=True)
    else:
        metric_title = "Impressions" if "Impression" in metric else "Clicks"
        y_col = "Impressions" if "Impression" in metric else "Clicks"
        layout = get_base_layout(f"Channels Performance Trend ({granularity} {metric_title})", height=420)
        if use_bar:
            layout["barmode"] = "group"
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text=f"<b>{metric_title}</b>", showgrid=False, zeroline=False, **_millions_axis_kwargs([df[y_col]]))

    return fig


def create_channel_share_donut(df: pd.DataFrame, metric: str = "Clicks") -> go.Figure:
    """
    Donut chart showing proportion of traffic contributed by Search, Discover, and Google News.
    """
    agg = df.groupby("Channel")[metric].sum().reset_index()
    colors = [CHANNEL_COLORS.get(ch, "#6B7280") for ch in agg["Channel"]]

    fig = go.Figure(data=[go.Pie(
        labels=agg["Channel"],
        values=agg[metric],
        hole=0.62,
        marker=dict(colors=colors, line=dict(color="#FFFFFF", width=2)),
        textinfo="percent+label",
        hovertemplate="<b>%{label}</b><br>%{value:,.0f} " + metric + " (%{percent})<extra></extra>"
    )])

    layout = get_base_layout(f"{metric} Share by Channel", height=320)
    layout["showlegend"] = False
    layout["margin"] = dict(l=20, r=20, t=40, b=20)
    fig.update_layout(layout)
    return fig


def create_dual_axis_performance_chart(
    agg_df: pd.DataFrame,
    title: str = "Performance Overview",
    channel: str = "Google Search",
    height: int = 440,
    chart_view: str = "Clicks & Impressions (Dual Line)"
) -> go.Figure:
    """
    Clean, Google Search Console-styled multi-line chart for Clicks, Impressions, CTR, and Position.
    Zero bar charts - 100% pure lines with markers!
    """
    primary_color = CHANNEL_COLORS.get(channel, COLOR_SEARCH)

    # 1. Option: All 4 Metrics (GSC Full Quad-Line View)
    if "All 4" in chart_view or "Quad" in chart_view:
        has_pos = "Average Position" in agg_df.columns and agg_df["Average Position"].notna().any()
        specs = [[{"secondary_y": True}], [{"secondary_y": True} if has_pos else {}]]
        subplot_titles = [
            "<b>Volume Trends: Clicks (Solid) vs Impressions (Dashed)</b>",
            "<b>Search Efficiency: CTR (%) vs Average Position (Inverted)</b>" if has_pos else "<b>Click-Through Rate (CTR %)</b>"
        ]
        fig_quad = make_subplots(
            rows=2, cols=1,
            shared_xaxes=True,
            vertical_spacing=0.15,
            subplot_titles=subplot_titles,
            specs=specs
        )

        # Row 1: Clicks (Solid Blue Line)
        fig_quad.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["Clicks"],
                name="Clicks",
                mode="lines+markers",
                line=dict(color=primary_color, width=3.0),
                marker=dict(size=4),
                hovertemplate="<b>Clicks</b>: %{y:,.0f}<extra></extra>"
            ),
            row=1, col=1, secondary_y=False
        )

        # Row 1: Impressions (Solid Purple Line)
        fig_quad.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["Impressions"],
                name="Impressions",
                mode="lines+markers",
                line=dict(color="#8E24AA", width=2.6),
                marker=dict(size=4),
                hovertemplate="<b>Impressions</b>: %{y:,.0f}<extra></extra>"
            ),
            row=1, col=1, secondary_y=True
        )

        # Row 2: CTR (%) (Solid Green Line)
        fig_quad.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["CTR"],
                name="CTR (%)",
                mode="lines+markers",
                line=dict(color="#10B981", width=2.6),
                marker=dict(size=4),
                hovertemplate="<b>CTR</b>: %{y:.2f}%<extra></extra>"
            ),
            row=2, col=1, secondary_y=False if has_pos else None
        )

        # Row 2: Average Position (Dashed Orange Line, Inverted)
        if has_pos:
            fig_quad.add_trace(
                go.Scatter(
                    x=agg_df["Period"],
                    y=agg_df["Average Position"],
                    name="Avg Position",
                    mode="lines+markers",
                    line=dict(color="#F59E0B", width=2.4, dash="dash"),
                    marker=dict(size=4),
                    hovertemplate="<b>Avg Position</b>: %{y:.1f}<extra></extra>"
                ),
                row=2, col=1, secondary_y=True
            )

        layout = get_base_layout(f"{title} (All 4 GSC Line Metrics)", height=560)
        fig_quad.update_layout(layout)
        fig_quad.update_xaxes(showgrid=False, zeroline=False)
        fig_quad.update_yaxes(title_text="<b>Clicks</b>", showgrid=False, zeroline=False, tickformat=",d", row=1, col=1, secondary_y=False)
        fig_quad.update_yaxes(title_text="<b>Impressions</b>", showgrid=False, zeroline=False, tickformat=",d", row=1, col=1, secondary_y=True)
        fig_quad.update_yaxes(title_text="<b>CTR (%)</b>", showgrid=False, zeroline=False, ticksuffix="%", row=2, col=1, secondary_y=False if has_pos else None)
        if has_pos:
            fig_quad.update_yaxes(title_text="<b>Avg Position (Inverted)</b>", autorange="reversed", showgrid=False, zeroline=False, row=2, col=1, secondary_y=True)
        return fig_quad

    # 2. Option: Impressions Only (Line)
    elif "Impressions Only" in chart_view:
        fig = go.Figure()
        fig.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["Impressions"],
                name="Impressions",
                mode="lines+markers",
                line=dict(color="#8E24AA", width=3.0),
                marker=dict(size=4),
                hovertemplate="<b>Impressions</b>: %{y:,.0f}<extra></extra>"
            )
        )
        layout = get_base_layout(f"{title} - Impressions Trend (Line)", height=height)
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>Impressions</b>", showgrid=False, zeroline=False, tickformat=",d")
        return fig

    # 3. Option: Clicks Only (Line)
    elif "Clicks Only" in chart_view:
        fig = go.Figure()
        fig.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["Clicks"],
                name="Clicks",
                mode="lines+markers",
                line=dict(color=primary_color, width=3.2),
                marker=dict(size=5),
                hovertemplate="<b>Clicks</b>: %{y:,.0f}<extra></extra>"
            )
        )
        layout = get_base_layout(f"{title} - Clicks Trend (Line)", height=height)
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>Clicks</b>", showgrid=False, zeroline=False, tickformat=",d")
        return fig

    # 4. Option: CTR Trend Only (Line)
    elif "CTR (%) Trend" in chart_view or "CTR Trend" in chart_view:
        fig = go.Figure()
        fig.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["CTR"],
                name="CTR (%)",
                mode="lines+markers",
                line=dict(color="#10B981", width=3.0),
                marker=dict(size=5),
                hovertemplate="<b>CTR</b>: %{y:.2f}%<extra></extra>"
            )
        )
        layout = get_base_layout(f"{title} - CTR (%) Trend (Line)", height=height)
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>CTR (%)</b>", showgrid=False, zeroline=False, ticksuffix="%")
        return fig

    # 5. Option: CTR & Average Position (Dual Line)
    elif "CTR & Position" in chart_view or "CTR & Avg Position" in chart_view:
        has_pos = "Average Position" in agg_df.columns and agg_df["Average Position"].notna().any()
        fig_ctr = make_subplots(specs=[[{"secondary_y": True}]]) if has_pos else go.Figure()

        fig_ctr.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["CTR"],
                name="CTR (%)",
                mode="lines+markers",
                line=dict(color="#10B981", width=2.8),
                marker=dict(size=4),
                hovertemplate="<b>CTR</b>: %{y:.2f}%<extra></extra>"
            ),
            secondary_y=False if has_pos else None
        )

        if has_pos:
            fig_ctr.add_trace(
                go.Scatter(
                    x=agg_df["Period"],
                    y=agg_df["Average Position"],
                    name="Avg Position",
                    mode="lines+markers",
                    line=dict(color="#F59E0B", width=2.6, dash="dash"),
                    marker=dict(size=5),
                    hovertemplate="<b>Avg Position</b>: %{y:.1f}<extra></extra>"
                ),
                secondary_y=True
            )

        layout = get_base_layout(f"{title} - CTR & Position (Line)", height=height)
        fig_ctr.update_layout(layout)
        fig_ctr.update_xaxes(showgrid=False, zeroline=False)
        fig_ctr.update_yaxes(title_text="<b>CTR (%)</b>", showgrid=False, zeroline=False, ticksuffix="%", secondary_y=False if has_pos else None)
        if has_pos:
            fig_ctr.update_yaxes(title_text="<b>Avg Position (Inverted)</b>", autorange="reversed", showgrid=False, zeroline=False, secondary_y=True)
        return fig_ctr

    # 6. Default: Clicks & Impressions (Dual Line) - GSC Core View
    else:
        fig = make_subplots(specs=[[{"secondary_y": True}]])

        # Primary Axis: Clicks (Solid Primary Color Line)
        fig.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["Clicks"],
                name="Clicks",
                mode="lines+markers",
                line=dict(color=primary_color, width=3.2),
                marker=dict(size=5),
                hovertemplate="<b>Clicks</b>: %{y:,.0f}<extra></extra>"
            ),
            secondary_y=False
        )

        # Secondary Axis: Impressions (Solid Purple Line)
        fig.add_trace(
            go.Scatter(
                x=agg_df["Period"],
                y=agg_df["Impressions"],
                name="Impressions",
                mode="lines+markers",
                line=dict(color="#8E24AA", width=2.8),
                marker=dict(size=4),
                hovertemplate="<b>Impressions</b>: %{y:,.0f}<extra></extra>"
            ),
            secondary_y=True
        )

        base = get_base_layout(f"{title} (Line Trend)", height=height)
        fig.update_layout(base)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(
            title_text=f"<b>Clicks (Left Line)</b>",
            showgrid=False,
            zeroline=False,
            secondary_y=False,
            tickformat=",d"
        )
        fig.update_yaxes(
            title_text="<b>Impressions (Right Line)</b>",
            showgrid=False,
            zeroline=False,
            secondary_y=True,
            tickformat=",d"
        )
        return fig


def create_section_comparison_bar(sec_df: pd.DataFrame, metric: str = "Total Clicks") -> go.Figure:
    """
    Horizontal bar chart ranking all 14 sections by Total Clicks or Total Impressions.
    """
    sorted_df = sec_df.sort_values(by=metric, ascending=True)

    fig = go.Figure(go.Bar(
        x=sorted_df[metric],
        y=sorted_df["Section"],
        orientation="h",
        marker=dict(
            color=sorted_df[metric],
            colorscale="Blues",
            line=dict(color="#1D4ED8", width=1)
        ),
        text=sorted_df[metric].apply(lambda x: f"{x:,.0f}"),
        textposition="outside",
        hovertemplate="<b>%{y}</b><br>" + metric + ": %{x:,.0f}<extra></extra>"
    ))

    layout = get_base_layout(f"Section Rankings by {metric}", height=500)
    layout["margin"] = dict(l=120, r=60, t=50, b=40)
    fig.update_layout(layout)
    fig.update_xaxes(showgrid=False, zeroline=False, tickformat=",d")
    fig.update_yaxes(autorange="reversed" if False else True, showgrid=False, zeroline=False)
    return fig


def create_section_growth_divergence_chart(sec_df: pd.DataFrame) -> go.Figure:
    """
    Diverging bar chart showing percentage growth or decline across sections.
    """
    sorted_df = sec_df.sort_values(by="Growth vs Prev (%)", ascending=True)
    colors = ["#10B981" if val >= 0 else "#EF4444" for val in sorted_df["Growth vs Prev (%)"]]

    fig = go.Figure(go.Bar(
        x=sorted_df["Growth vs Prev (%)"],
        y=sorted_df["Section"],
        orientation="h",
        marker=dict(color=colors, line=dict(color="#374151", width=0.5)),
        text=sorted_df["Growth vs Prev (%)"].apply(lambda x: f"{x:+.1f}%"),
        textposition="outside",
        hovertemplate="<b>%{y}</b>: %{x:+.2f}% vs prior period<extra></extra>"
    ))

    layout = get_base_layout("Section Growth vs Decline (14-Day Velocity)", height=480)
    layout["margin"] = dict(l=120, r=60, t=50, b=40)
    fig.update_layout(layout)
    fig.update_xaxes(showgrid=False, zeroline=True, zerolinecolor="#D1D5DB", ticksuffix="%")
    fig.update_yaxes(showgrid=False, zeroline=False)
    return fig


def create_section_ctr_vs_position_scatter(sec_df: pd.DataFrame) -> go.Figure:
    """
    Scatter plot: X-axis = Average Position (inverted), Y-axis = CTR (%), Bubble Size = Total Clicks.
    """
    valid_df = sec_df[sec_df["Average Position"].notna() & (sec_df["Average Position"] > 0)].copy()
    if valid_df.empty:
        return go.Figure()

    fig = px.scatter(
        valid_df,
        x="Average Position",
        y="CTR (%)",
        size="Total Clicks",
        color="Section",
        text="Section",
        color_discrete_sequence=SECTION_PALETTE,
        hover_data={"Total Clicks": ":,", "Total Impressions": ":,", "Average Position": ":.1f", "CTR (%)": ":.2f%"}
    )

    layout = get_base_layout("Search Efficiency: CTR vs Average Position (Size = Clicks)", height=450)
    fig.update_layout(layout)
    # Invert X axis because rank 1 is best
    fig.update_xaxes(autorange="reversed", title_text="Average Position (Lower is Better rank 1 → 10)", showgrid=False, zeroline=False)
    fig.update_yaxes(title_text="Click-Through Rate (%)", showgrid=False, zeroline=False, ticksuffix="%")
    fig.update_traces(textposition="top center", marker=dict(opacity=0.85, line=dict(width=1, color="#1F2937")))
    return fig


def create_multi_section_trend_chart(
    df: pd.DataFrame,
    selected_sections: List[str],
    granularity: str = "Daily",
    metric: str = "Clicks",
    chart_type: str = "Line"
) -> go.Figure:
    """
    Time series chart comparing selected sections over time for Clicks or Impressions.
    Supports Line (default) and grouped Bar charts.
    """
    filtered = df[df["Section"].isin(selected_sections)]
    if filtered.empty:
        return go.Figure()

    fig = go.Figure()
    use_bar = "Bar" in chart_type
    y_col = "Impressions" if "Impression" in metric else "Clicks"
    unit_label = "impressions" if y_col == "Impressions" else "clicks"

    for idx, sec in enumerate(selected_sections):
        sec_slice = filtered[filtered["Section"] == sec]
        if sec_slice.empty:
            continue

        if granularity == "Weekly":
            grouped = sec_slice.groupby(pd.Grouper(key="Date", freq="W-SUN"))[y_col].sum().reset_index()
            x_vals = grouped["Date"].dt.strftime("%Y-%m-%d")
        elif granularity == "Monthly":
            grouped = sec_slice.groupby(pd.Grouper(key="Date", freq="MS"))[y_col].sum().reset_index()
            x_vals = grouped["Date"].dt.strftime("%b %Y")
        else:
            grouped = sec_slice.groupby("Date")[y_col].sum().reset_index()
            x_vals = grouped["Date"].dt.strftime("%Y-%m-%d")

        color = SECTION_PALETTE[idx % len(SECTION_PALETTE)]
        if use_bar:
            fig.add_trace(go.Bar(
                x=x_vals,
                y=grouped[y_col],
                name=sec,
                marker_color=color,
                opacity=0.88,
                hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:,.0f}} {unit_label}<extra></extra>"
            ))
        else:
            fig.add_trace(go.Scatter(
                x=x_vals,
                y=grouped[y_col],
                mode="lines+markers",
                name=sec,
                line=dict(color=color, width=2.5),
                marker=dict(size=4),
                hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:,.0f}} {unit_label}<extra></extra>"
            ))

    chart_kind_lbl = "Bar Comparison" if use_bar else "Multi-Line Trend"
    layout = get_base_layout(f"Section Performance {chart_kind_lbl} ({granularity} {metric})", height=520)
    if use_bar:
        layout["barmode"] = "group"
    # Generous bottom margin and bottom-centered legend completely eliminates collision with title
    layout["margin"] = dict(l=40, r=40, t=55, b=95)
    layout["legend"] = dict(
        orientation="h",
        yanchor="top",
        y=-0.22,
        xanchor="center",
        x=0.5,
        font=dict(size=11)
    )
    fig.update_layout(layout)
    fig.update_xaxes(showgrid=False, zeroline=False)
    fig.update_yaxes(title_text=f"<b>{metric}</b>", showgrid=False, zeroline=False, tickformat=",d")
    return fig


def create_section_channel_breakdown_bar(df: pd.DataFrame) -> go.Figure:
    """
    Stacked bar chart showing Search vs Discover vs News clicks contribution for each section.
    """
    pivot = df.pivot_table(index="Section", columns="Channel", values="Clicks", aggfunc="sum", fill_value=0)
    pivot["Total"] = pivot.sum(axis=1)
    pivot = pivot.sort_values(by="Total", ascending=True)
    pivot = pivot.drop(columns=["Total"])

    fig = go.Figure()
    for ch in ["Google Search", "Google Discover", "Google News"]:
        if ch in pivot.columns:
            fig.add_bar(
                y=pivot.index,
                x=pivot[ch],
                name=ch,
                orientation="h",
                marker=dict(color=CHANNEL_COLORS.get(ch, "#6B7280")),
                hovertemplate="<b>%{y}</b><br>" + ch + ": %{x:,.0f} clicks<extra></extra>"
            )

    layout = get_base_layout("Channel Composition Across All Sections (Clicks)", height=520)
    layout["barmode"] = "stack"
    layout["margin"] = dict(l=120, r=40, t=50, b=40)
    fig.update_layout(layout)
    fig.update_xaxes(showgrid=False, zeroline=False, tickformat=",d")
    fig.update_yaxes(showgrid=False, zeroline=False)
    return fig


def create_comparison_line_chart(
    aligned_df: pd.DataFrame,
    metric: str = "Clicks",
    title: str = "Performance Comparison",
    primary_label: str = "Current Period",
    comp_label: str = "Previous Period",
    height: int = 440
) -> go.Figure:
    """
    Side-by-side period comparison line chart matching Google Search Console compare mode.
    Plots Current Period (Solid line) vs Previous Period (Dashed line).
    100% pure lines with markers!
    """
    if aligned_df.empty:
        return go.Figure()

    is_dual = "Both" in metric or "Compare" in metric or "Dual" in metric

    if is_dual:
        fig = make_subplots(specs=[[{"secondary_y": True}]])
    else:
        fig = go.Figure()

    x_labels = aligned_df.apply(
        lambda r: f"{r['Label']}<br><span style='font-size:10px;color:#9CA3AF;'>{r['Current_Period']} vs {r['Previous_Period']}</span>",
        axis=1
    )

    if metric == "Impressions":
        # 1. Impressions Comparison
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Impressions_Current"],
                name=f"{primary_label} (Impr)",
                mode="lines+markers",
                line=dict(color="#8E24AA", width=3.2),
                marker=dict(size=5),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} impr<extra></extra>"
            )
        )
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Impressions_Previous"],
                name=f"{comp_label} (Impr)",
                mode="lines+markers",
                line=dict(color="#BA68C8", width=2.4, dash="dash"),
                marker=dict(size=4),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} impr<extra></extra>"
            )
        )
        layout = get_base_layout(f"{title} - Impressions Comparison (Line)", height=height)
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>Impressions</b>", showgrid=False, zeroline=False, tickformat=",d")
        return fig

    elif is_dual:
        # 2. Both Clicks & Impressions Comparison
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Clicks_Current"],
                name=f"{primary_label} (Clicks)",
                mode="lines+markers",
                line=dict(color="#1A73E8", width=3.0),
                marker=dict(size=5),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} clicks<extra></extra>"
            ),
            secondary_y=False
        )
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Clicks_Previous"],
                name=f"{comp_label} (Clicks)",
                mode="lines+markers",
                line=dict(color="#64B5F6", width=2.2, dash="dash"),
                marker=dict(size=4),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} clicks<extra></extra>"
            ),
            secondary_y=False
        )
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Impressions_Current"],
                name=f"{primary_label} (Impr)",
                mode="lines+markers",
                line=dict(color="#8E24AA", width=2.6),
                marker=dict(size=4),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} impr<extra></extra>"
            ),
            secondary_y=True
        )
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Impressions_Previous"],
                name=f"{comp_label} (Impr)",
                mode="lines+markers",
                line=dict(color="#BA68C8", width=2.0, dash="dash"),
                marker=dict(size=3),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} impr<extra></extra>"
            ),
            secondary_y=True
        )
        layout = get_base_layout(f"{title} - Dual Comparison (Clicks & Impressions)", height=height)
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>Clicks (Left)</b>", showgrid=False, zeroline=False, tickformat=",d", secondary_y=False)
        fig.update_yaxes(title_text="<b>Impressions (Right)</b>", showgrid=False, zeroline=False, tickformat=",d", secondary_y=True)
        return fig

    elif "CTR" in metric:
        # 3. CTR Comparison
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["CTR_Current"],
                name=f"{primary_label} (CTR %)",
                mode="lines+markers",
                line=dict(color="#10B981", width=3.0),
                marker=dict(size=5),
                hovertemplate="<b>%{fullData.name}</b>: %{y:.2f}%<extra></extra>"
            )
        )
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["CTR_Previous"],
                name=f"{comp_label} (CTR %)",
                mode="lines+markers",
                line=dict(color="#81C784", width=2.4, dash="dash"),
                marker=dict(size=4),
                hovertemplate="<b>%{fullData.name}</b>: %{y:.2f}%<extra></extra>"
            )
        )
        layout = get_base_layout(f"{title} - CTR Comparison (Line)", height=height)
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>CTR (%)</b>", showgrid=False, zeroline=False, ticksuffix="%")
        return fig

    else:
        # Default: Clicks Comparison
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Clicks_Current"],
                name=f"{primary_label} (Clicks)",
                mode="lines+markers",
                line=dict(color="#1A73E8", width=3.2),
                marker=dict(size=5),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} clicks<extra></extra>"
            )
        )
        fig.add_trace(
            go.Scatter(
                x=x_labels,
                y=aligned_df["Clicks_Previous"],
                name=f"{comp_label} (Clicks)",
                mode="lines+markers",
                line=dict(color="#64B5F6", width=2.4, dash="dash"),
                marker=dict(size=4),
                hovertemplate="<b>%{fullData.name}</b>: %{y:,.0f} clicks<extra></extra>"
            )
        )
        layout = get_base_layout(f"{title} - Clicks Comparison (Line)", height=height)
        fig.update_layout(layout)
        fig.update_xaxes(showgrid=False, zeroline=False)
        fig.update_yaxes(title_text="<b>Clicks</b>", showgrid=False, zeroline=False, tickformat=",d")
        return fig


def create_advanced_gsc_visualizer_chart(
    agg_df: pd.DataFrame,
    selected_metrics: List[str],
    aligned_df: Optional[pd.DataFrame] = None,
    channel: str = "Google Search",
    title: str = "Performance Trend",
    chart_type: str = "Line",
    show_moving_avg: bool = False,
    show_peaks_drops: bool = False,
    show_range_slider: bool = False,
    primary_label: str = "Current",
    comp_label: str = "Compare",
    height: int = 440
) -> go.Figure:
    """
    Advanced GSC Visualizer Style Chart Engine:
    - Supports both Line (default) and Bar chart modes cleanly
    - Toggles any combination of Clicks, Impressions, CTR, and Avg Position cleanly
    - Automatic stacked dual-subplot layout when combining Volume + Rate metrics
    - Seamless Compare Mode (Current vs Compare)
    - 7-Period Moving Average trendline overlay
    - Peak & Drop anomaly markers on primary metric
    - Optional interactive X-axis Range Slider for quick date zooming
    """
    use_bar = "Bar" in chart_type
    clean_metrics: List[str] = []
    for m in (selected_metrics or ["Clicks"]):
        if "Impression" in m and "Impressions" not in clean_metrics:
            clean_metrics.append("Impressions")
        elif "CTR" in m and "CTR" not in clean_metrics:
            clean_metrics.append("CTR")
        elif "Position" in m and "Position" not in clean_metrics:
            clean_metrics.append("Position")
        elif "Click" in m and "Clicks" not in clean_metrics:
            clean_metrics.append("Clicks")

    if not clean_metrics:
        clean_metrics = ["Clicks"]

    is_compare = aligned_df is not None and not aligned_df.empty
    src_df = aligned_df if is_compare else agg_df

    if src_df.empty:
        fig = go.Figure()
        fig.update_layout(get_base_layout(title, height=height))
        return fig

    # Check if Average Position actually exists
    if is_compare:
        has_valid_pos = "Position_Current" in src_df.columns and src_df["Position_Current"].notna().any()
    else:
        has_valid_pos = "Average Position" in src_df.columns and src_df["Average Position"].notna().any()

    if not has_valid_pos and "Position" in clean_metrics:
        clean_metrics = [m for m in clean_metrics if m != "Position"]
        if not clean_metrics:
            clean_metrics = ["Clicks"]

    has_clicks = "Clicks" in clean_metrics
    has_impr = "Impressions" in clean_metrics
    has_ctr = "CTR" in clean_metrics
    has_pos = "Position" in clean_metrics

    has_volume = has_clicks or has_impr
    has_rate = has_ctr or has_pos
    is_stacked = has_volume and has_rate

    if is_stacked:
        fig = make_subplots(
            rows=2, cols=1,
            shared_xaxes=True,
            vertical_spacing=0.12,
            row_heights=[0.58, 0.42],
            specs=[
                [{"secondary_y": (has_clicks and has_impr)}],
                [{"secondary_y": (has_ctr and has_pos)}]
            ],
            subplot_titles=[
                "<b>Volume Metrics</b>",
                "<b>Rate & Ranking Metrics</b>"
            ]
        )
        chart_height = max(height, 560)
    else:
        sec_needed = (has_clicks and has_impr) if has_volume else (has_ctr and has_pos)
        fig = make_subplots(specs=[[{"secondary_y": sec_needed}]])
        chart_height = height

    # X values & readable compare axis labels
    if is_compare:
        x_vals = [f"{r['Label']} ({r['Current_Period']} vs {r['Previous_Period']})" for _, r in src_df.iterrows()]
        tick_vals = x_vals
        tick_texts = [str(r["Current_Period"]) for _, r in src_df.iterrows()]
    else:
        x_vals = src_df["Period"].tolist()
        tick_vals = None
        tick_texts = None

    clicks_color = CHANNEL_COLORS.get(channel, COLOR_SEARCH)
    clicks_light = "#93C5FD" if clicks_color == COLOR_SEARCH else ("#FFAB91" if clicks_color == COLOR_DISCOVER else "#86EFAC")
    impr_color = "#8E24AA"
    impr_light = "#CE93D8"
    ctr_color = "#10B981"
    ctr_light = "#6EE7B7"
    pos_color = "#F59E0B"
    pos_light = "#FCD34D"

    def _add_metric_series(
        metric_name: str,
        y_curr,
        y_prev,
        row_idx: int,
        sec_y: bool,
        color: str,
        light_color: str,
        hover_fmt: str,
        unit: str
    ):
        trace_kw = dict(row=row_idx, col=1) if is_stacked else {}
        marker_sz = 5 if len(x_vals) <= 45 else 3
        # Render bars for Volume metrics (and standalone CTR) when Bar mode is selected; Position always renders as line for clarity
        render_this_as_bar = use_bar and (
            metric_name in ("Clicks", "Impressions")
            or (metric_name == "CTR" and not is_stacked and not has_volume)
        )

        # Primary trace
        lbl = f"{primary_label} ({metric_name})" if is_compare else metric_name
        if render_this_as_bar:
            fig.add_trace(
                go.Bar(
                    x=x_vals,
                    y=y_curr,
                    name=lbl,
                    marker_color=color,
                    offsetgroup=f"cur_{metric_name}",
                    opacity=0.88,
                    hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:{hover_fmt}}}{unit}<extra></extra>"
                ),
                secondary_y=sec_y,
                **trace_kw
            )
        else:
            fig.add_trace(
                go.Scatter(
                    x=x_vals,
                    y=y_curr,
                    name=lbl,
                    mode="lines+markers",
                    line=dict(color=color, width=3.0),
                    marker=dict(size=marker_sz),
                    hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:{hover_fmt}}}{unit}<extra></extra>"
                ),
                secondary_y=sec_y,
                **trace_kw
            )

        # Compare trace
        if is_compare and y_prev is not None:
            if render_this_as_bar:
                fig.add_trace(
                    go.Bar(
                        x=x_vals,
                        y=y_prev,
                        name=f"{comp_label} ({metric_name})",
                        marker_color=light_color,
                        offsetgroup=f"cmp_{metric_name}",
                        opacity=0.82,
                        hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:{hover_fmt}}}{unit}<extra></extra>"
                    ),
                    secondary_y=sec_y,
                    **trace_kw
                )
            else:
                fig.add_trace(
                    go.Scatter(
                        x=x_vals,
                        y=y_prev,
                        name=f"{comp_label} ({metric_name})",
                        mode="lines+markers",
                        line=dict(color=light_color, width=2.2, dash="dash"),
                        marker=dict(size=max(2, marker_sz - 1)),
                        hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:{hover_fmt}}}{unit}<extra></extra>"
                    ),
                    secondary_y=sec_y,
                    **trace_kw
                )

        # 7-Period Moving Average Trendline (Visualizer Signature)
        if show_moving_avg and len(y_curr) >= 3:
            s = pd.Series(list(y_curr), dtype="float64")
            ma_win = min(7, max(2, len(s)))
            ma_vals = s.rolling(window=ma_win, min_periods=1).mean()
            fig.add_trace(
                go.Scatter(
                    x=x_vals,
                    y=ma_vals,
                    name=f"{metric_name} ({ma_win}P Avg)",
                    mode="lines",
                    line=dict(color=color, width=2.0, dash="dot"),
                    opacity=0.85,
                    hovertemplate=f"<b>%{{fullData.name}}</b>: %{{y:{hover_fmt}}}{unit}<extra></extra>"
                ),
                secondary_y=sec_y,
                **trace_kw
            )

        # Peak & Drop Markers on Primary Metric
        if show_peaks_drops and len(y_curr) >= 2 and metric_name == clean_metrics[0]:
            s_valid = pd.Series(list(y_curr), dtype="float64").dropna()
            if not s_valid.empty:
                pk_idx = int(s_valid.idxmax())
                dp_idx = int(s_valid.idxmin())
                is_pos_rank = metric_name == "Position"
                pk_label = "Lowest" if is_pos_rank else "Peak"
                dp_label = "Best Rank" if is_pos_rank else "Low"

                pk_val = float(s_valid.loc[pk_idx])
                dp_val = float(s_valid.loc[dp_idx])
                fmt_m = (lambda v: f"{v/1_000_000:,.2f}M" if abs(v) >= 10_000 and metric_name in ("Clicks", "Impressions") else f"{v:{hover_fmt}}{unit}")

                fig.add_trace(
                    go.Scatter(
                        x=[x_vals[pk_idx]],
                        y=[pk_val],
                        name=f"{pk_label} ({metric_name})",
                        mode="markers+text",
                        text=[f"▲ {fmt_m(pk_val)}"],
                        textposition="top center",
                        textfont=dict(size=11, color="#059669" if not is_pos_rank else "#DC2626"),
                        marker=dict(size=11, symbol="star", color="#10B981" if not is_pos_rank else "#EF4444", line=dict(width=1.5, color="#FFFFFF")),
                        hovertemplate=f"<b>{pk_label}</b>: %{{y:{hover_fmt}}}{unit}<extra></extra>"
                    ),
                    secondary_y=sec_y,
                    **trace_kw
                )
                if dp_idx != pk_idx:
                    fig.add_trace(
                        go.Scatter(
                            x=[x_vals[dp_idx]],
                            y=[dp_val],
                            name=f"{dp_label} ({metric_name})",
                            mode="markers+text",
                            text=[f"▼ {fmt_m(dp_val)}"],
                            textposition="bottom center",
                            textfont=dict(size=11, color="#DC2626" if not is_pos_rank else "#059669"),
                            marker=dict(size=10, symbol="triangle-down" if not is_pos_rank else "star", color="#EF4444" if not is_pos_rank else "#10B981", line=dict(width=1.5, color="#FFFFFF")),
                            hovertemplate=f"<b>{dp_label}</b>: %{{y:{hover_fmt}}}{unit}<extra></extra>"
                        ),
                        secondary_y=sec_y,
                        **trace_kw
                    )

    # Add Volume metrics (Row 1)
    if has_clicks:
        _add_metric_series(
            "Clicks",
            src_df["Clicks_Current"] if is_compare else src_df["Clicks"],
            src_df["Clicks_Previous"] if is_compare else None,
            row_idx=1,
            sec_y=False,
            color=clicks_color,
            light_color=clicks_light,
            hover_fmt=",.0f",
            unit=" clicks"
        )
    if has_impr:
        _add_metric_series(
            "Impressions",
            src_df["Impressions_Current"] if is_compare else src_df["Impressions"],
            src_df["Impressions_Previous"] if is_compare else None,
            row_idx=1,
            sec_y=True if has_clicks else False,
            color=impr_color,
            light_color=impr_light,
            hover_fmt=",.0f",
            unit=" impr"
        )

    # Add Rate metrics (Row 2 if stacked else Row 1)
    rate_row = 2 if is_stacked else 1
    if has_ctr:
        _add_metric_series(
            "CTR",
            src_df["CTR_Current"] if is_compare else src_df["CTR"],
            src_df["CTR_Previous"] if is_compare else None,
            row_idx=rate_row,
            sec_y=False,
            color=ctr_color,
            light_color=ctr_light,
            hover_fmt=".2f",
            unit="%"
        )
    if has_pos:
        _add_metric_series(
            "Position",
            src_df["Position_Current"] if is_compare else src_df["Average Position"],
            src_df["Position_Previous"] if is_compare else None,
            row_idx=rate_row,
            sec_y=True if has_ctr else False,
            color=pos_color,
            light_color=pos_light,
            hover_fmt=".1f",
            unit=""
        )

    layout = get_base_layout(title, height=chart_height)
    if use_bar:
        layout["barmode"] = "group"
    layout["margin"] = dict(l=50, r=50, t=60, b=85 if show_range_slider else 75)
    layout["legend"] = dict(
        orientation="h",
        yanchor="top",
        y=-0.22 if show_range_slider else -0.15,
        xanchor="center",
        x=0.5,
        font=dict(size=11)
    )
    fig.update_layout(layout)

    # Format X-axis cleanly (no background grid columns)
    x_kw = dict(showgrid=False, zeroline=False)
    if is_compare and tick_vals:
        step = max(1, len(tick_vals) // 10)
        x_kw["tickmode"] = "array"
        x_kw["tickvals"] = tick_vals[::step]
        x_kw["ticktext"] = tick_texts[::step]

    if is_stacked:
        fig.update_xaxes(**x_kw, row=1, col=1)
        fig.update_xaxes(**x_kw, rangeslider=dict(visible=show_range_slider, thickness=0.05), row=2, col=1)
    else:
        fig.update_xaxes(**x_kw, rangeslider=dict(visible=show_range_slider, thickness=0.06))

    # Format Y-axes cleanly (display M ticks, keep exact full numbers in hover, no background grid rows)
    if has_volume:
        r_kw = dict(row=1, col=1) if is_stacked else {}
        if has_clicks:
            c_vals = [src_df["Clicks_Current"], src_df["Clicks_Previous"]] if is_compare else [src_df["Clicks"]]
            fig.update_yaxes(title_text="<b>Clicks</b>", showgrid=False, zeroline=False, **_millions_axis_kwargs(c_vals), secondary_y=False, **r_kw)
        if has_impr:
            i_vals = [src_df["Impressions_Current"], src_df["Impressions_Previous"]] if is_compare else [src_df["Impressions"]]
            fig.update_yaxes(title_text="<b>Impressions</b>", showgrid=False, zeroline=False, **_millions_axis_kwargs(i_vals), secondary_y=has_clicks, **r_kw)

    if has_rate:
        r_kw = dict(row=rate_row, col=1) if is_stacked else {}
        if has_ctr:
            fig.update_yaxes(title_text="<b>CTR (%)</b>", showgrid=False, zeroline=False, ticksuffix="%", secondary_y=False, **r_kw)
        if has_pos:
            fig.update_yaxes(title_text="<b>Avg Position (Rank)</b>", autorange="reversed", showgrid=False, zeroline=False, secondary_y=has_ctr, **r_kw)

    return fig
