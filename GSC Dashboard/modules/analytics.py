"""
Analytics & Aggregation Engine for Google Search Console (GSC)
Provides mathematically accurate metrics:
- Overall CTR = sum(Clicks) / sum(Impressions) * 100
- Weighted Average Position = sum(Position * Impressions) / sum(Impressions)
- Period-over-Period comparisons (Week vs Prev Week, Month vs Prev Month)
- Daily, Weekly, Monthly aggregations
- Section-wise rankings, growth/decline analysis
- Traffic drop and viral spike anomaly detection
- Automated Executive Management Summary generator
"""

import numpy as np
import pandas as pd
from datetime import datetime, timedelta
from typing import Dict, Any, List, Optional, Tuple


def calculate_overall_metrics(df: pd.DataFrame) -> Dict[str, Any]:
    """
    Compute mathematically sound high-level metrics for any slice of GSC data.
    """
    if df.empty:
        return {
            "clicks": 0,
            "impressions": 0,
            "ctr": 0.0,
            "avg_position": None
        }

    total_clicks = int(df["Clicks"].sum())
    total_impressions = int(df["Impressions"].sum())
    ctr = round((total_clicks / total_impressions * 100), 2) if total_impressions > 0 else 0.0

    # Weighted Average Position (only for rows where Position and Impressions > 0)
    pos_mask = df["Average Position"].notna() & (df["Average Position"] > 0) & (df["Impressions"] > 0)
    if pos_mask.any():
        weighted_sum = (df.loc[pos_mask, "Average Position"] * df.loc[pos_mask, "Impressions"]).sum()
        total_impr_for_pos = df.loc[pos_mask, "Impressions"].sum()
        avg_pos = round(float(weighted_sum / total_impr_for_pos), 1) if total_impr_for_pos > 0 else None
    else:
        avg_pos = None

    return {
        "clicks": total_clicks,
        "impressions": total_impressions,
        "ctr": ctr,
        "avg_position": avg_pos
    }


def aggregate_by_period(df: pd.DataFrame, granularity: str = "Daily") -> pd.DataFrame:
    """
    Aggregate data by Daily, Weekly, or Monthly periods.
    Computes accurate sum(Clicks), sum(Impressions), weighted CTR, and weighted Avg Position.
    """
    if df.empty:
        return pd.DataFrame(columns=["Period", "Date", "Clicks", "Impressions", "CTR", "Average Position"])

    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"])

    if granularity == "Weekly":
        # Group by week starting Monday
        df["Period"] = df["Date"].dt.to_period("W-SUN").apply(lambda r: r.start_time.strftime("%Y-%m-%d"))
    elif granularity == "Monthly":
        # Group by month
        df["Period"] = df["Date"].dt.strftime("%Y-%m")
    else:  # Daily
        df["Period"] = df["Date"].dt.strftime("%Y-%m-%d")

    def agg_group(g):
        clicks = int(g["Clicks"].sum())
        impressions = int(g["Impressions"].sum())
        ctr = round((clicks / impressions * 100), 2) if impressions > 0 else 0.0

        pos_mask = g["Average Position"].notna() & (g["Average Position"] > 0) & (g["Impressions"] > 0)
        if pos_mask.any():
            w_pos = (g.loc[pos_mask, "Average Position"] * g.loc[pos_mask, "Impressions"]).sum()
            impr_p = g.loc[pos_mask, "Impressions"].sum()
            avg_pos = round(float(w_pos / impr_p), 1) if impr_p > 0 else np.nan
        else:
            avg_pos = np.nan

        return pd.Series({
            "Clicks": clicks,
            "Impressions": impressions,
            "CTR": ctr,
            "Average Position": avg_pos,
            "Date": g["Date"].min()
        })

    agg_df = df.groupby("Period").apply(agg_group, include_groups=False).reset_index()
    agg_df = agg_df.sort_values(by="Date").reset_index(drop=True)
    return agg_df


def compute_period_comparisons(df: pd.DataFrame) -> Dict[str, Any]:
    """
    Calculates period-over-period performance:
    - Current 7 Days vs Previous 7 Days (WoW)
    - Current 30 Days vs Previous 30 Days (MoM)
    Returns current values, previous values, absolute delta, and percentage change.
    """
    if df.empty:
        return {}

    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"])
    max_date = df["Date"].max()
    
    # 7-Day comparison (WoW)
    cur_week_start = max_date - timedelta(days=6)
    prev_week_start = max_date - timedelta(days=13)
    prev_week_end = max_date - timedelta(days=7)

    cur_week_df = df[(df["Date"] >= cur_week_start) & (df["Date"] <= max_date)]
    prev_week_df = df[(df["Date"] >= prev_week_start) & (df["Date"] <= prev_week_end)]

    cur_w_metrics = calculate_overall_metrics(cur_week_df)
    prev_w_metrics = calculate_overall_metrics(prev_week_df)

    def calc_delta(cur, prev):
        if prev is None or cur is None or prev == 0:
            return 0.0, 0.0
        pct = round(((cur - prev) / prev) * 100, 2)
        diff = round(cur - prev, 2)
        return diff, pct

    w_clicks_diff, w_clicks_pct = calc_delta(cur_w_metrics["clicks"], prev_w_metrics["clicks"])
    w_impr_diff, w_impr_pct = calc_delta(cur_w_metrics["impressions"], prev_w_metrics["impressions"])
    w_ctr_diff = round(cur_w_metrics["ctr"] - prev_w_metrics["ctr"], 2)
    
    w_pos_diff = None
    if cur_w_metrics["avg_position"] and prev_w_metrics["avg_position"]:
        w_pos_diff = round(cur_w_metrics["avg_position"] - prev_w_metrics["avg_position"], 2)

    # 30-Day comparison (MoM)
    cur_month_start = max_date - timedelta(days=29)
    prev_month_start = max_date - timedelta(days=59)
    prev_month_end = max_date - timedelta(days=30)

    cur_month_df = df[(df["Date"] >= cur_month_start) & (df["Date"] <= max_date)]
    prev_month_df = df[(df["Date"] >= prev_month_start) & (df["Date"] <= prev_month_end)]

    cur_m_metrics = calculate_overall_metrics(cur_month_df)
    prev_m_metrics = calculate_overall_metrics(prev_month_df)

    m_clicks_diff, m_clicks_pct = calc_delta(cur_m_metrics["clicks"], prev_m_metrics["clicks"])
    m_impr_diff, m_impr_pct = calc_delta(cur_m_metrics["impressions"], prev_m_metrics["impressions"])
    m_ctr_diff = round(cur_m_metrics["ctr"] - prev_m_metrics["ctr"], 2)

    m_pos_diff = None
    if cur_m_metrics["avg_position"] and prev_m_metrics["avg_position"]:
        m_pos_diff = round(cur_m_metrics["avg_position"] - prev_m_metrics["avg_position"], 2)

    return {
        "wow": {
            "current": cur_w_metrics,
            "previous": prev_w_metrics,
            "clicks_delta": w_clicks_diff,
            "clicks_pct": w_clicks_pct,
            "impr_delta": w_impr_diff,
            "impr_pct": w_impr_pct,
            "ctr_delta": w_ctr_diff,
            "pos_delta": w_pos_diff,
            "range_curr": f"{cur_week_start.strftime('%b %d')} - {max_date.strftime('%b %d')}",
            "range_prev": f"{prev_week_start.strftime('%b %d')} - {prev_week_end.strftime('%b %d')}"
        },
        "mom": {
            "current": cur_m_metrics,
            "previous": prev_m_metrics,
            "clicks_delta": m_clicks_diff,
            "clicks_pct": m_clicks_pct,
            "impr_delta": m_impr_diff,
            "impr_pct": m_impr_pct,
            "ctr_delta": m_ctr_diff,
            "pos_delta": m_pos_diff,
            "range_curr": f"{cur_month_start.strftime('%b %d')} - {max_date.strftime('%b %d')}",
            "range_prev": f"{prev_month_start.strftime('%b %d')} - {prev_month_end.strftime('%b %d')}"
        }
    }


def calculate_custom_comparison_metrics(primary_m: Dict[str, Any], comp_m: Dict[str, Any]) -> Dict[str, Any]:
    """
    Computes exact comparative deltas between two user-defined date ranges:
    Absolute difference and percentage change for Clicks, Impressions, CTR, and Average Position.
    """
    def calc_delta(cur, prev):
        if prev is None or cur is None or prev == 0:
            return 0, 0.0
        pct = round(((cur - prev) / prev) * 100, 2)
        diff = cur - prev
        return diff, pct

    clicks_diff, clicks_pct = calc_delta(primary_m.get("clicks", 0), comp_m.get("clicks", 0))
    impr_diff, impr_pct = calc_delta(primary_m.get("impressions", 0), comp_m.get("impressions", 0))
    ctr_diff = round(primary_m.get("ctr", 0.0) - comp_m.get("ctr", 0.0), 2)

    p_pos = primary_m.get("avg_position")
    c_pos = comp_m.get("avg_position")
    pos_diff = round(p_pos - c_pos, 2) if (p_pos is not None and c_pos is not None) else None

    return {
        "current": primary_m,
        "previous": comp_m,
        "clicks_delta": clicks_diff,
        "clicks_pct": clicks_pct,
        "impr_delta": impr_diff,
        "impr_pct": impr_pct,
        "ctr_delta": ctr_diff,
        "pos_delta": pos_diff
    }


def align_periods_for_comparison(
    primary_df: pd.DataFrame,
    comp_df: pd.DataFrame,
    granularity: str = "Daily"
) -> pd.DataFrame:
    """
    Aligns primary and comparison periods side-by-side by timeline index (Day 1 vs Day 1, etc.)
    Produces aligned columns for dual-line comparison charts and tables.
    """
    agg_p = aggregate_by_period(primary_df, granularity=granularity)
    agg_c = aggregate_by_period(comp_df, granularity=granularity)

    if agg_p.empty and agg_c.empty:
        return pd.DataFrame()

    agg_p = agg_p.reset_index(drop=True)
    agg_c = agg_c.reset_index(drop=True)

    max_len = max(len(agg_p), len(agg_c))
    aligned_rows = []

    for i in range(max_len):
        row_p = agg_p.iloc[i] if i < len(agg_p) else None
        row_c = agg_c.iloc[i] if i < len(agg_c) else None

        period_p = str(row_p["Period"]) if row_p is not None else f"Day {i+1}"
        period_c = str(row_c["Period"]) if row_c is not None else "-"

        c_p = int(row_p["Clicks"]) if row_p is not None else 0
        c_c = int(row_c["Clicks"]) if row_c is not None else 0
        c_pct = round(((c_p - c_c) / c_c * 100), 1) if c_c > 0 else 0.0

        impr_p = int(row_p["Impressions"]) if row_p is not None else 0
        impr_c = int(row_c["Impressions"]) if row_c is not None else 0
        impr_pct = round(((impr_p - impr_c) / impr_c * 100), 1) if impr_c > 0 else 0.0

        ctr_p = float(row_p["CTR"]) if row_p is not None else 0.0
        ctr_c = float(row_c["CTR"]) if row_c is not None else 0.0

        pos_p = float(row_p["Average Position"]) if (row_p is not None and "Average Position" in row_p and pd.notna(row_p["Average Position"])) else np.nan
        pos_c = float(row_c["Average Position"]) if (row_c is not None and "Average Position" in row_c and pd.notna(row_c["Average Position"])) else np.nan

        aligned_rows.append({
            "Index": i + 1,
            "Label": f"Day {i+1}" if granularity == "Daily" else f"Period {i+1}",
            "Current_Period": period_p,
            "Previous_Period": period_c,
            "Clicks_Current": c_p,
            "Clicks_Previous": c_c,
            "Clicks_Diff_Pct": c_pct,
            "Impressions_Current": impr_p,
            "Impressions_Previous": impr_c,
            "Impressions_Diff_Pct": impr_pct,
            "CTR_Current": ctr_p,
            "CTR_Previous": ctr_c,
            "Position_Current": pos_p,
            "Position_Previous": pos_c
        })

    return pd.DataFrame(aligned_rows)


def analyze_sections_performance(df: pd.DataFrame) -> pd.DataFrame:
    """
    Performs comprehensive section-wise analysis for all sections in the dataset:
    - Total Clicks & Impressions
    - Share of Total Clicks & Impressions (%)
    - Weighted CTR (%)
    - Search Weighted Avg Position
    - Growth / Decline (% change in recent 14 days vs prior 14 days)
    - Section Performance Ranking
    """
    if df.empty:
        return pd.DataFrame()

    df = df.copy()
    df["Date"] = pd.to_datetime(df["Date"])
    total_site_clicks = df["Clicks"].sum()
    total_site_impr = df["Impressions"].sum()

    max_date = df["Date"].max()
    period_curr_start = max_date - timedelta(days=13)
    period_prev_start = max_date - timedelta(days=27)
    period_prev_end = max_date - timedelta(days=14)

    curr_slice = df[(df["Date"] >= period_curr_start) & (df["Date"] <= max_date)]
    prev_slice = df[(df["Date"] >= period_prev_start) & (df["Date"] <= period_prev_end)]

    records = []
    sections = sorted(df["Section"].unique())

    for section in sections:
        sec_df = df[df["Section"] == section]
        clicks = int(sec_df["Clicks"].sum())
        impressions = int(sec_df["Impressions"].sum())
        ctr = round((clicks / impressions * 100), 2) if impressions > 0 else 0.0

        # Weighted search position
        search_sec = sec_df[sec_df["Channel"] == "Google Search"]
        pos_mask = search_sec["Average Position"].notna() & (search_sec["Average Position"] > 0) & (search_sec["Impressions"] > 0)
        if pos_mask.any():
            w_pos = (search_sec.loc[pos_mask, "Average Position"] * search_sec.loc[pos_mask, "Impressions"]).sum()
            impr_p = search_sec.loc[pos_mask, "Impressions"].sum()
            avg_pos = round(float(w_pos / impr_p), 1) if impr_p > 0 else np.nan
        else:
            avg_pos = np.nan

        # Share
        clicks_share = round((clicks / total_site_clicks * 100), 2) if total_site_clicks > 0 else 0.0
        impr_share = round((impressions / total_site_impr * 100), 2) if total_site_impr > 0 else 0.0

        # Growth / Decline (% change current 14d vs prev 14d)
        curr_c = curr_slice[curr_slice["Section"] == section]["Clicks"].sum()
        prev_c = prev_slice[prev_slice["Section"] == section]["Clicks"].sum()
        if prev_c > 0:
            growth_pct = round(((curr_c - prev_c) / prev_c) * 100, 2)
        else:
            growth_pct = 0.0

        records.append({
            "Section": section,
            "Total Clicks": clicks,
            "Total Impressions": impressions,
            "CTR (%)": ctr,
            "Average Position": avg_pos,
            "Clicks Share (%)": clicks_share,
            "Impressions Share (%)": impr_share,
            "Growth vs Prev (%)": growth_pct,
            "Recent 14D Clicks": int(curr_c),
            "Prior 14D Clicks": int(prev_c)
        })

    sec_summary = pd.DataFrame(records)
    sec_summary = sec_summary.sort_values(by="Total Clicks", ascending=False).reset_index(drop=True)
    sec_summary["Rank"] = sec_summary.index + 1

    return sec_summary


def detect_traffic_anomalies(df: pd.DataFrame, drop_threshold_pct: float = 18.0, spike_threshold_pct: float = 22.0) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Detects days with unusual drops or viral spikes in organic traffic compared to 7-day rolling average.
    Returns (drops_df, spikes_df).
    """
    if df.empty:
        return pd.DataFrame(), pd.DataFrame()

    daily = df.groupby("Date")["Clicks"].sum().reset_index().sort_values(by="Date")
    if len(daily) < 8:
        return pd.DataFrame(), pd.DataFrame()

    daily["Rolling_Avg"] = daily["Clicks"].rolling(window=7, min_periods=3).mean()
    daily["Pct_Diff"] = round(((daily["Clicks"] - daily["Rolling_Avg"]) / daily["Rolling_Avg"]) * 100, 2)

    drops = daily[daily["Pct_Diff"] <= -drop_threshold_pct].copy()
    spikes = daily[daily["Pct_Diff"] >= spike_threshold_pct].copy()

    drops = drops.sort_values(by="Pct_Diff", ascending=True)
    spikes = spikes.sort_values(by="Pct_Diff", ascending=False)

    return drops, spikes


def get_top_performing_dates(df: pd.DataFrame, top_n: int = 5) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Identify top N dates by Clicks and top N dates by Impressions.
    """
    if df.empty:
        return pd.DataFrame(), pd.DataFrame()

    daily = df.groupby("Date").agg(
        Clicks=("Clicks", "sum"),
        Impressions=("Impressions", "sum")
    ).reset_index()
    daily["CTR (%)"] = np.round((daily["Clicks"] / daily["Impressions"]) * 100, 2)

    top_clicks = daily.sort_values(by="Clicks", ascending=False).head(top_n).reset_index(drop=True)
    top_impressions = daily.sort_values(by="Impressions", ascending=False).head(top_n).reset_index(drop=True)

    return top_clicks, top_impressions


def generate_executive_summary(df: pd.DataFrame, period_comp: Dict[str, Any], sec_summary: pd.DataFrame) -> Dict[str, Any]:
    """
    Generates an automated executive management summary with key performance insights,
    top gainers, decliners, channel breakdown, and strategic recommendations.
    """
    if df.empty:
        return {"headline": "No Data Available", "bullets": [], "recommendations": []}

    total_metrics = calculate_overall_metrics(df)
    wow = period_comp.get("wow", {})
    mom = period_comp.get("mom", {})

    # Channel shares
    channel_stats = df.groupby("Channel")["Clicks"].sum().to_dict()
    total_clicks = total_metrics["clicks"]
    search_clicks = channel_stats.get("Google Search", 0)
    discover_clicks = channel_stats.get("Google Discover", 0)
    news_clicks = channel_stats.get("Google News", 0)

    search_share = round(search_clicks / total_clicks * 100, 1) if total_clicks > 0 else 0
    discover_share = round(discover_clicks / total_clicks * 100, 1) if total_clicks > 0 else 0
    news_share = round(news_clicks / total_clicks * 100, 1) if total_clicks > 0 else 0

    # Top & lowest sections
    if not sec_summary.empty:
        top_sec = sec_summary.iloc[0]["Section"]
        top_sec_clicks = sec_summary.iloc[0]["Total Clicks"]
        
        # Gainers & Decliners
        gainers = sec_summary.sort_values(by="Growth vs Prev (%)", ascending=False)
        fastest_grower = gainers.iloc[0]["Section"]
        fastest_growth_pct = gainers.iloc[0]["Growth vs Prev (%)"]

        decliners = sec_summary.sort_values(by="Growth vs Prev (%)", ascending=True)
        biggest_decliner = decliners.iloc[0]["Section"]
        biggest_decline_pct = decliners.iloc[0]["Growth vs Prev (%)"]
    else:
        top_sec = "N/A"
        top_sec_clicks = 0
        fastest_grower = "N/A"
        fastest_growth_pct = 0.0
        biggest_decliner = "N/A"
        biggest_decline_pct = 0.0

    # WoW clicks delta direction
    wow_pct = wow.get("clicks_pct", 0.0)
    wow_dir = "grew by" if wow_pct >= 0 else "declined by"

    bullets = [
        f"**Aggregate Volume:** {total_metrics['clicks']:,} Total Organic Clicks generated across {total_metrics['impressions']:,} Impressions with an average CTR of {total_metrics['ctr']}%.",
        f"**Recent Momentum (WoW):** Overall traffic {wow_dir} **{abs(wow_pct)}%** week-over-week ({wow.get('range_curr', 'current')} vs {wow.get('range_prev', 'previous')}).",
        f"**Channel Composition:** Google Discover drove **{discover_share}%** of traffic ({discover_clicks:,} clicks), Google Search accounted for **{search_share}%** ({search_clicks:,} clicks), and Google News contributed **{news_share}%** ({news_clicks:,} clicks).",
        f"**Editorial Leaderboard:** **{top_sec}** is the #1 traffic engine with {top_sec_clicks:,} clicks.",
        f"**Growth Velocity:** **{fastest_grower}** registered the highest 14-day momentum with **+{fastest_growth_pct}%** growth, whereas **{biggest_decliner}** lagged with **{biggest_decline_pct}%**.",
    ]

    recommendations = [
        f"**Scale Discover Optimization on High-Potential Topics:** Capitalize on {top_sec} and {fastest_grower} by publishing high-res visual assets and mobile-optimized teasers to maximize Google Discover CTR.",
        "**Improve Low-CTR Search Pages:** Identify high-impression queries currently ranking in positions 4-8 and test refreshed, high-intent title tags and structured meta descriptions to lift click-through rates.",
        f"**Revitalize Lagging Verticals:** Audit technical indexing, fresh content cadence, and internal linking for **{biggest_decliner}** to reverse the negative period-over-period trend."
    ]

    return {
        "headline": f"Enterprise SEO Performance Brief ({datetime.now().strftime('%B %Y')})",
        "bullets": bullets,
        "recommendations": recommendations,
        "shares": {"Search": search_share, "Discover": discover_share, "News": news_share}
    }
