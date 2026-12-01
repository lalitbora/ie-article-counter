"""
GSC AI Agent & Chatbot Engine
Provides:
1. Grounded Natural-Language Data Q&A (Hindi, Hinglish, and English) over live/uploaded GSC data.
2. Agentic Task Execution (apply/remove Date Ranges, Compare mode, Channel, Sections, Granularity,
   Bar/Line charts, Navigation tabs, and Instant Excel/CSV Report Generation).
3. Inline DataFrames, Plotly Trend Charts, and Optional Google Gemini AI Synthesis (BYOK / Secrets).
"""

import calendar
import json
import re
from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import requests

from modules.analytics import (
    aggregate_by_period,
    analyze_sections_performance,
    calculate_custom_comparison_metrics,
    calculate_overall_metrics,
    compute_period_comparisons,
    detect_traffic_anomalies,
)
from modules.charts import (
    create_advanced_gsc_visualizer_chart,
    create_channels_trend_chart,
    create_section_comparison_bar,
)
from modules.exporter import export_dataframe_to_csv, generate_single_report_excel


MONTH_MAP = {
    "january": 1, "jan": 1,
    "february": 2, "feb": 2,
    "march": 3, "mar": 3,
    "april": 4, "apr": 4,
    "may": 5,
    "june": 6, "jun": 6,
    "july": 7, "jul": 7,
    "august": 8, "aug": 8,
    "september": 9, "sep": 9, "sept": 9,
    "october": 10, "oct": 10,
    "november": 11, "nov": 11,
    "december": 12, "dec": 12,
}


def _fmt_m(val: float) -> str:
    """Formats large volumes in Millions (M) alongside exact tooltips."""
    if val is None or pd.isna(val):
        return "0"
    v = float(val)
    if abs(v) >= 10_000:
        return f"{v / 1_000_000:,.2f}M ({int(round(v)):,})"
    return f"{int(round(v)):,}"


def _fmt_m_short(val: float) -> str:
    if val is None or pd.isna(val):
        return "0"
    v = float(val)
    if abs(v) >= 10_000:
        return f"{v / 1_000_000:,.2f}M"
    return f"{int(round(v)):,}"


def _resolve_month_span(
    month_num: int,
    year_num: Optional[int],
    min_date: date,
    max_date: date,
) -> Tuple[date, date, str]:
    """Resolves a month (and optional year) to bounded start/end dates inside raw_df."""
    if year_num is None:
        # Pick latest occurrence of this month within [min_date, max_date]
        candidate_year = max_date.year
        if date(candidate_year, month_num, 1) > max_date and candidate_year - 1 >= min_date.year:
            candidate_year -= 1
        year_num = candidate_year

    last_day = calendar.monthrange(year_num, month_num)[1]
    s_dt = max(min_date, date(year_num, month_num, 1))
    e_dt = min(max_date, date(year_num, month_num, last_day))
    if s_dt > e_dt:
        s_dt = date(year_num, month_num, 1)
        e_dt = date(year_num, month_num, last_day)
    label = date(year_num, month_num, 1).strftime("%B %Y")
    return s_dt, e_dt, label


def _parse_dates_from_text(
    q_lower: str,
    min_date: date,
    max_date: date,
) -> Dict[str, Any]:
    """Extracts explicit date range, month preset, or relative day preset from natural text."""
    # 1. Explicit ISO range: YYYY-MM-DD to YYYY-MM-DD
    iso_matches = re.findall(r"\b(20\d{2}-\d{1,2}-\d{1,2})\b", q_lower)
    if len(iso_matches) >= 2:
        try:
            d1 = datetime.strptime(iso_matches[0], "%Y-%m-%d").date()
            d2 = datetime.strptime(iso_matches[1], "%Y-%m-%d").date()
            s_dt, e_dt = min(d1, d2), max(d1, d2)
            return {
                "kind": "custom",
                "start": s_dt,
                "end": e_dt,
                "label": f"{s_dt.strftime('%d %b %Y')} – {e_dt.strftime('%d %b %Y')}",
            }
        except ValueError:
            pass

    # 2. Natural DMY range: e.g. "1 april to 30 april 2026" or "15 nov se 25 nov"
    month_pat = "|".join(sorted(MONTH_MAP.keys(), key=len, reverse=True))
    dmy_matches = re.findall(
        rf"\b(\d{{1,2}})\s+({month_pat})(?:\s+(20\d{{2}}))?\b",
        q_lower,
    )
    if len(dmy_matches) >= 2:
        default_yr = None
        for _, _, yr_s in dmy_matches:
            if yr_s:
                default_yr = int(yr_s)
                break
        parsed_pts: List[date] = []
        for day_s, mon_s, yr_s in dmy_matches[:2]:
            m_num = MONTH_MAP[mon_s]
            if yr_s:
                yr_num = int(yr_s)
            elif default_yr:
                yr_num = default_yr
            else:
                yr_num = max_date.year if date(max_date.year, m_num, 1) <= max_date else max_date.year - 1
            last_day = calendar.monthrange(yr_num, m_num)[1]
            parsed_pts.append(date(yr_num, m_num, min(int(day_s), last_day)))
        s_dt, e_dt = min(parsed_pts[0], parsed_pts[1]), max(parsed_pts[0], parsed_pts[1])
        return {
            "kind": "custom",
            "start": s_dt,
            "end": e_dt,
            "label": f"{s_dt.strftime('%d %b %Y')} – {e_dt.strftime('%d %b %Y')}",
        }

    # 3. Single or multiple full months mentioned (e.g. "april 2026", "march vs april")
    mon_matches = re.findall(rf"\b({month_pat})(?:\s+(20\d{{2}}))?\b", q_lower)
    if mon_matches:
        spans = []
        for mon_s, yr_s in mon_matches:
            m_num = MONTH_MAP[mon_s]
            yr_num = int(yr_s) if yr_s else None
            spans.append(_resolve_month_span(m_num, yr_num, min_date, max_date))
        return {
            "kind": "month" if len(spans) == 1 else "multi_month",
            "start": spans[0][0],
            "end": spans[0][1],
            "month_label": spans[0][2],
            "label": spans[0][2],
            "multi_spans": spans,
        }

    # 4. Relative durations
    if any(k in q_lower for k in ["full history", "16 month", "pura data", "poora data", "all time", "all data"]):
        return {
            "kind": "preset",
            "preset": "Full History (16 Months)",
            "start": min_date,
            "end": max_date,
            "label": "Full History (16 Months)",
        }
    if any(k in q_lower for k in ["12 month", "1 year", "one year", "ek saal", "1 saal", "365 day"]):
        return {
            "kind": "preset",
            "preset": "Last 12 Months (1 Year)",
            "start": max(min_date, max_date - timedelta(days=365)),
            "end": max_date,
            "label": "Last 12 Months (1 Year)",
        }
    if any(k in q_lower for k in ["6 month", "six month", "180 day", "chhe mahine"]):
        return {
            "kind": "preset",
            "preset": "Last 6 Months (180 Days)",
            "start": max(min_date, max_date - timedelta(days=180)),
            "end": max_date,
            "label": "Last 6 Months (180 Days)",
        }
    if any(k in q_lower for k in ["90 day", "3 month", "three month", "teen mahine"]):
        return {
            "kind": "preset",
            "preset": "Last 90 Days (3 Months)",
            "start": max(min_date, max_date - timedelta(days=89)),
            "end": max_date,
            "label": "Last 90 Days (3 Months)",
        }
    if any(k in q_lower for k in ["28 day", "28 din", "last month", "pichle 28"]):
        return {
            "kind": "preset",
            "preset": "Last 28 Days",
            "start": max(min_date, max_date - timedelta(days=27)),
            "end": max_date,
            "label": "Last 28 Days",
        }
    if any(k in q_lower for k in ["7 day", "7 din", "last week", "pichle 7", "is hafte", "this week"]):
        return {
            "kind": "preset",
            "preset": "Last 7 Days",
            "start": max(min_date, max_date - timedelta(days=6)),
            "end": max_date,
            "label": "Last 7 Days",
        }
    if any(k in q_lower for k in ["latest date", "latest day", "last day", "yesterday", "aakhiri din"]):
        return {
            "kind": "latest_day",
            "start": max_date,
            "end": max_date,
            "label": max_date.strftime("%d %b %Y"),
        }

    # Generic "last N days" / "pichle N din"
    n_days_m = re.search(r"\b(?:last|pichle|pichhle|past)\s+(\d{1,3})\s+(?:days?|din)\b", q_lower)
    if n_days_m:
        n_d = max(1, min(500, int(n_days_m.group(1))))
        s_dt = max(min_date, max_date - timedelta(days=n_d - 1))
        return {
            "kind": "custom",
            "start": s_dt,
            "end": max_date,
            "label": f"Last {n_d} Days ({s_dt.strftime('%d %b')} – {max_date.strftime('%d %b %Y')})",
        }

    return {}


def _extract_channels_from_text(q_lower: str) -> List[str]:
    channels: List[str] = []
    if "discover" in q_lower or "google discover" in q_lower:
        channels.append("Google Discover")
    if "google news" in q_lower or re.search(r"\bnews\b", q_lower) and "legal news" not in q_lower:
        channels.append("Google News")
    if "google search" in q_lower or re.search(r"\b(?:organic\s+)?search\b(?!\s+console)", q_lower):
        channels.append("Google Search")
    return channels


def _extract_sections_from_text(q_lower: str, all_sections: List[str]) -> List[str]:
    matched: List[str] = []
    for sec in sorted(all_sections, key=len, reverse=True):
        if re.search(rf"\b{re.escape(sec.lower())}\b", q_lower):
            matched.append(sec)
    # Helpful colloquial SEO aliases
    alias_map = {
        "bollywood": "Entertainment",
        "movies": "Entertainment",
        "cricket": "Sports",
        "ipl": "Sports",
        "tech": "Technology",
        "politics": "Political Pulse",
        "legal": "Legal News",
        "finance": "Business",
        "jobs": "Education",
    }
    for alias, target in alias_map.items():
        if re.search(rf"\b{alias}\b", q_lower) and target in all_sections and target not in matched:
            matched.append(target)
    return matched


def _detect_task_actions(
    q_lower: str,
    date_info: Dict[str, Any],
    channels: List[str],
    sections: List[str],
    all_sections: List[str],
) -> Tuple[List[Dict[str, Any]], List[str]]:
    """
    Detects explicit dashboard task/command requests (navigate, set/remove filters,
    toggle compare mode, switch chart type, change granularity).
    Pure analytical questions without imperative/action cues do not mutate global filters.
    """
    actions: List[Dict[str, Any]] = []
    notes: List[str] = []

    imperative_cues = [
        "lagao", "laga do", "laga de", "set ", "apply", "switch", "change", "open",
        "kholo", "khol do", "jao", "le jao", "karo", "kar do", "krdo", "kr do",
        "enable", "disable", "turn on", "turn off", "on kro", "on karo", "off kro",
        "off karo", "band", "hatao", "hata do", "remove", "reset", "clear", "filter",
        "chahiye", "dikhao page", "bana do", "select ", "sirf ", "only ",
    ]
    is_command = any(cue in q_lower for cue in imperative_cues)

    remove_cues = ["hata", "remove", "band", "off", "disable", "reset", "clear"]
    has_remove_cue = any(rc in q_lower for rc in remove_cues)

    # 1. Reset / Clear All Filters
    did_reset_all = bool(
        re.search(
            r"\b(?:reset|clear)\s+(?:all\s+)?filters?\b|\bfilters?\s+(?:reset|clear)\b|"
            r"\b(?:sab|saare|all)\s+filters?\b.*\b(?:hata|reset|clear)\b|\bsab\s+hata\b",
            q_lower,
        )
        or any(p in q_lower for p in ["clear all", "reset all", "sab filter hata", "saare filter hata"])
    )
    if did_reset_all:
        actions.append({"type": "reset_all"})
        notes.append("Cleared all active filters back to defaults (Last 28 Days, All Channels, Daily)")
    else:
        # 2. Remove specific filters
        if has_remove_cue and "compare" in q_lower:
            actions.append({"type": "remove_compare"})
            notes.append("Turned OFF Compare mode")
        if has_remove_cue and any(w in q_lower for w in ["date", "tarikh", "range", "month"]):
            actions.append({"type": "remove_date"})
            notes.append("Reset Date Range back to default Last 28 Days")
        if has_remove_cue and "channel" in q_lower:
            actions.append({"type": "remove_channel"})
            notes.append("Reset Channel filter to All Channels")
        if has_remove_cue and "section" in q_lower:
            actions.append({"type": "remove_sections"})
            notes.append("Reset Website Sections back to All Selected")

    # 3. Navigation Page Switching
    nav_triggers = ["open", "kholo", "khol", "jao", "le jao", "go to", "switch to", "tab", "page", "view"]
    if any(nt in q_lower for nt in nav_triggers):
        if "export" in q_lower or "download center" in q_lower:
            actions.append({"type": "navigate", "value": "Export & Download Center"})
            notes.append("Switched page to **Export & Download Center**")
        elif "upload" in q_lower or "integration" in q_lower or "sync page" in q_lower:
            actions.append({"type": "navigate", "value": "Data Upload & Integration"})
            notes.append("Switched page to **Data Upload & Integration**")
        elif "section" in q_lower and ("wise" in q_lower or "page" in q_lower or "tab" in q_lower or "performance" in q_lower):
            actions.append({"type": "navigate", "value": "Section-Wise Performance"})
            notes.append("Switched page to **Section-Wise Performance**")
        elif "overall" in q_lower or "home" in q_lower or "main dashboard" in q_lower:
            actions.append({"type": "navigate", "value": "Overall Performance"})
            notes.append("Switched page to **Overall Performance**")
        elif "Google Discover" in channels and len(channels) == 1:
            actions.append({"type": "navigate", "value": "Google Discover"})
            notes.append("Switched page to **Google Discover**")
        elif "Google News" in channels and len(channels) == 1:
            actions.append({"type": "navigate", "value": "Google News"})
            notes.append("Switched page to **Google News**")
        elif "Google Search" in channels and len(channels) == 1:
            actions.append({"type": "navigate", "value": "Google Search"})
            notes.append("Switched page to **Google Search**")

    if not is_command or did_reset_all:
        return actions, notes

    # 4. Enable Compare Mode Task
    if "compare" in q_lower and not has_remove_cue and date_info.get("kind") != "multi_month":
        comp_preset = "Compare last 28 days to previous period"
        if "yoy" in q_lower or "year over year" in q_lower or "pichle saal" in q_lower:
            if "3 month" in q_lower or "90" in q_lower:
                comp_preset = "Compare last 3 months year over year"
            elif "7" in q_lower:
                comp_preset = "Compare last 7 days year over year"
            else:
                comp_preset = "Compare last 28 days year over year"
        elif "6 month" in q_lower:
            comp_preset = "Compare last 6 months to previous period"
        elif "3 month" in q_lower or "90" in q_lower:
            comp_preset = "Compare last 3 months to previous period"
        elif "7" in q_lower:
            comp_preset = "Compare last 7 days to previous period"
        actions.append({"type": "enable_compare", "preset": comp_preset})
        notes.append(f"Enabled Compare mode (**{comp_preset}**)")

    # 5. Apply Date Range Filter
    if date_info and not has_remove_cue and not any(a["type"] == "enable_compare" for a in actions):
        kind = date_info.get("kind")
        if kind == "preset":
            actions.append({"type": "set_date_preset", "value": date_info["preset"]})
            notes.append(f"Set Date Range to **{date_info['preset']}**")
        elif kind == "month":
            actions.append({
                "type": "set_month",
                "month_label": date_info["month_label"],
                "start": date_info["start"],
                "end": date_info["end"],
            })
            notes.append(f"Filtered Date Range to **{date_info['month_label']}**")
        elif kind in ("custom", "latest_day"):
            actions.append({
                "type": "set_custom_date",
                "start": date_info["start"],
                "end": date_info["end"],
            })
            notes.append(f"Applied Custom Date Range (**{date_info['label']}**)")

    # 6. Apply Channel Filter (only when filtering/setting channel, not simply opening a channel tab)
    nav_only = any(a["type"] == "navigate" for a in actions) and "filter" not in q_lower and "sirf" not in q_lower and "only" not in q_lower
    if "all channel" in q_lower or "sabhi channel" in q_lower:
        actions.append({"type": "set_channel", "value": "All Channels"})
        notes.append("Set Channel filter to **All Channels**")
    elif len(channels) == 1 and not nav_only and ("filter" in q_lower or "sirf" in q_lower or "only" in q_lower or "channel" in q_lower):
        actions.append({"type": "set_channel", "value": channels[0]})
        notes.append(f"Filtered Channel to **{channels[0]}**")

    # 7. Apply Granularity
    if any(w in q_lower for w in ["weekly", "week wise", "hafte"]):
        actions.append({"type": "set_granularity", "value": "Weekly"})
        notes.append("Switched Aggregation to **Weekly**")
    elif any(w in q_lower for w in ["monthly", "month wise", "mahine"]):
        actions.append({"type": "set_granularity", "value": "Monthly"})
        notes.append("Switched Aggregation to **Monthly**")
    elif "daily" in q_lower or "day wise" in q_lower:
        actions.append({"type": "set_granularity", "value": "Daily"})
        notes.append("Switched Aggregation to **Daily**")

    # 8. Apply Chart Type (Bar vs Line)
    if "bar graph" in q_lower or "bar chart" in q_lower or re.search(r"\bbar\b", q_lower):
        actions.append({"type": "set_chart_type", "value": "📊 Bar"})
        notes.append("Switched charts to **📊 Bar Graph**")
    elif "line graph" in q_lower or "line chart" in q_lower:
        actions.append({"type": "set_chart_type", "value": "📈 Line"})
        notes.append("Switched charts to **📈 Line Graph**")

    # 9. Apply Section Filter
    if ("all section" in q_lower or "sabhi section" in q_lower) and not has_remove_cue:
        actions.append({"type": "remove_sections"})
        notes.append("Selected **All Website Sections**")
    elif sections and ("filter" in q_lower or "sirf" in q_lower or "only" in q_lower or "select" in q_lower):
        valid_secs = [s for s in sections if s in all_sections]
        if valid_secs:
            actions.append({"type": "set_sections", "value": valid_secs})
            notes.append(f"Filtered Website Sections to: **{', '.join(valid_secs)}**")

    return actions, notes


def _synthesize_with_gemini(
    api_key: str,
    user_query: str,
    grounded_facts: Dict[str, Any],
    base_answer: str,
) -> Optional[str]:
    """
    Optional LLM enhancement via Google Gemini API.
    Feeds ONLY exact Python-computed metrics so zero numbers can be hallucinated.
    """
    if not api_key:
        return None
    prompt = (
        "You are an expert Google Search Console (GSC) AI Agent for The Indian Express.\n"
        "Answer the user clearly and concisely in clean, professional English.\n"
        "Use ONLY the exact verified metrics from JSON below. Never invent numbers.\n\n"
        f"User Query: {user_query}\n\n"
        f"Verified Data JSON:\n{json.dumps(grounded_facts, default=str, indent=2)}\n\n"
        f"Base Agent Analysis:\n{base_answer}"
    )
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={api_key}"
    try:
        resp = requests.post(
            url,
            json={
                "contents": [{"parts": [{"text": prompt}]}],
                "generationConfig": {"temperature": 0.25, "maxOutputTokens": 650},
            },
            timeout=12,
        )
        if resp.status_code == 200:
            data = resp.json()
            text = (
                data.get("candidates", [{}])[0]
                .get("content", {})
                .get("parts", [{}])[0]
                .get("text", "")
                .strip()
            )
            return text or None
    except Exception:
        return None
    return None


def run_agent_query(
    query: str,
    raw_df: pd.DataFrame,
    filtered_df: pd.DataFrame,
    compare_df: pd.DataFrame,
    context: Dict[str, Any],
    gemini_api_key: str = "",
) -> Dict[str, Any]:
    """
    Main AI Agent entry point:
    1. Understands intent, scope (date/channel/sections), and task commands.
    2. Computes exact verified answers, tables, charts, or export reports.
    3. Returns dashboard mutation actions + rich visual response payload.
    """
    q = (query or "").strip()
    if not q:
        return {
            "answer_md": "Please enter a question or command (e.g., *'Show top 5 sections'* or *'Filter April 2026'*).",
            "actions": [],
            "actions_taken": [],
            "engine": "GSC Smart Agent",
        }

    q_lower = q.lower()
    raw_dates = pd.to_datetime(raw_df["Date"])
    min_date = raw_dates.min().date()
    max_date = raw_dates.max().date()
    all_sections = context.get("all_sections", [])

    date_info = _parse_dates_from_text(q_lower, min_date, max_date)
    channels = _extract_channels_from_text(q_lower)
    sections = _extract_sections_from_text(q_lower, all_sections)

    actions, action_notes = _detect_task_actions(
        q_lower=q_lower,
        date_info=date_info,
        channels=channels,
        sections=sections,
        all_sections=all_sections,
    )

    # Determine analytical slice: use explicit query scope if mentioned, otherwise active filtered_df
    used_custom_scope = bool(date_info or channels or sections)
    if used_custom_scope:
        work_df = raw_df.copy()
        work_df["_dt"] = pd.to_datetime(work_df["Date"]).dt.date
        if date_info and date_info.get("start") and date_info.get("end"):
            work_df = work_df[(work_df["_dt"] >= date_info["start"]) & (work_df["_dt"] <= date_info["end"])]
            scope_date_lbl = date_info["label"]
        else:
            s_cur = context.get("start_filter", min_date)
            e_cur = context.get("end_filter", max_date)
            work_df = work_df[(work_df["_dt"] >= s_cur) & (work_df["_dt"] <= e_cur)]
            scope_date_lbl = f"{s_cur.strftime('%d %b %Y')} – {e_cur.strftime('%d %b %Y')}"

        if channels:
            work_df = work_df[work_df["Channel"].isin(channels)]
        elif context.get("channel_filter", "All Channels") != "All Channels" and not date_info:
            work_df = work_df[work_df["Channel"] == context["channel_filter"]]

        if sections:
            work_df = work_df[work_df["Section"].isin(sections)]
        elif not date_info and context.get("selected_sections"):
            work_df = work_df[work_df["Section"].isin(context["selected_sections"])]

        if "_dt" in work_df.columns:
            work_df = work_df.drop(columns=["_dt"])
    else:
        work_df = filtered_df.copy()
        s_cur = context.get("start_filter", min_date)
        e_cur = context.get("end_filter", max_date)
        scope_date_lbl = f"{s_cur.strftime('%d %b %Y')} – {e_cur.strftime('%d %b %Y')}"

    scope_ch_lbl = ", ".join(channels) if channels else context.get("channel_filter", "All Channels")
    scope_sec_lbl = ", ".join(sections) if sections else "Selected Sections"
    gran = context.get("granularity", "Daily")
    if "weekly" in q_lower:
        gran = "Weekly"
    elif "monthly" in q_lower:
        gran = "Monthly"

    table_df: Optional[pd.DataFrame] = None
    chart_fig = None
    download_bytes: Optional[bytes] = None
    download_name: Optional[str] = None
    download_mime: Optional[str] = None
    answer_lines: List[str] = []

    # Action confirmation banner when user requested dashboard changes
    pure_command_words = {
        "lagao", "laga", "set", "apply", "switch", "open", "kholo", "khol", "jao",
        "karo", "krdo", "enable", "disable", "remove", "hatao", "reset", "clear",
    }
    has_question_cue = any(
        qw in q_lower
        for qw in [
            "kitna", "kitne", "kya", "kaun", "batao", "show", "dikhao", "top", "best",
            "worst", "lowest", "highest", "compare", "trend", "chart", "graph",
            "summary", "summarize", "why", "kyu", "tip", "recommend", "improve",
            "drop", "spike", "anomaly", "report", "excel", "csv", "download", "export",
            "how many", "what is", "which", "list",
        ]
    )

    if action_notes:
        answer_lines.append("✅ **Task Executed Successfully:**")
        for note in action_notes:
            answer_lines.append(f"- {note}")
        answer_lines.append("")

    if work_df.empty and not action_notes:
        return {
            "answer_md": (
                f"⚠️ No data found for **{scope_date_lbl}** ({scope_ch_lbl} • {scope_sec_lbl}). "
                "Please check the selected date range or filters."
            ),
            "actions": actions,
            "actions_taken": action_notes,
            "engine": "GSC Smart Agent",
        }

    overall_m = calculate_overall_metrics(work_df) if not work_df.empty else {"clicks": 0, "impressions": 0, "ctr": 0.0, "avg_position": None}
    sec_df = analyze_sections_performance(work_df) if not work_df.empty else pd.DataFrame()
    top_k_m = re.search(r"\btop\s+(\d{1,2})\b|\bbottom\s+(\d{1,2})\b|\bworst\s+(\d{1,2})\b", q_lower)
    top_k = int(next((g for g in top_k_m.groups() if g), 5)) if top_k_m else 5
    top_k = max(1, min(20, top_k))

    # Branch 1: Export / Download File Generation
    if any(w in q_lower for w in ["export", "download", "excel", "csv", "sheet do", "report bana"]):
        use_csv = "csv" in q_lower and "excel" not in q_lower and "xlsx" not in q_lower
        if "section" in q_lower and not sec_df.empty:
            rep_df = sec_df
            sheet_lbl = "Section Report"
            fname_base = "GSC_Agent_Sections_Report"
        else:
            rep_df = aggregate_by_period(work_df, granularity=gran)
            sheet_lbl = f"{scope_ch_lbl} Report"
            fname_base = "GSC_Agent_Performance_Report"

        if use_csv:
            download_bytes = export_dataframe_to_csv(rep_df)
            download_name = f"{fname_base}_{datetime.now().strftime('%Y%m%d_%H%M')}.csv"
            download_mime = "text/csv"
            fmt_name = "CSV"
        else:
            download_bytes = generate_single_report_excel(rep_df, sheet_name=sheet_lbl).getvalue()
            download_name = f"{fname_base}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            download_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            fmt_name = "Excel (.xlsx)"

        table_df = rep_df.head(15)
        answer_lines.extend([
            f"📥 **Your {fmt_name} Report is Ready!** (`{scope_date_lbl}` • {scope_ch_lbl})",
            f"- Total Clicks: **{_fmt_m(overall_m['clicks'])}** | Impressions: **{_fmt_m(overall_m['impressions'])}** | CTR: **{overall_m['ctr']:.2f}%**",
            "- Click the **Download** button below to save the file.",
        ])

    # Branch 2: Multi-Month or Channel or Active Period Comparison
    elif date_info.get("kind") == "multi_month" and len(date_info.get("multi_spans", [])) >= 2:
        (s1, e1, l1), (s2, e2, l2) = date_info["multi_spans"][:2]
        df_tmp = raw_df.copy()
        df_tmp["_dt"] = pd.to_datetime(df_tmp["Date"]).dt.date
        if channels:
            df_tmp = df_tmp[df_tmp["Channel"].isin(channels)]
        if sections:
            df_tmp = df_tmp[df_tmp["Section"].isin(sections)]
        df1 = df_tmp[(df_tmp["_dt"] >= s1) & (df_tmp["_dt"] <= e1)]
        df2 = df_tmp[(df_tmp["_dt"] >= s2) & (df_tmp["_dt"] <= e2)]
        m1, m2 = calculate_overall_metrics(df1), calculate_overall_metrics(df2)
        comp = calculate_custom_comparison_metrics(m2, m1)
        table_df = pd.DataFrame([
            {"Period": l1, "Clicks": m1["clicks"], "Impressions": m1["impressions"], "CTR (%)": m1["ctr"], "Avg Position": m1["avg_position"]},
            {"Period": l2, "Clicks": m2["clicks"], "Impressions": m2["impressions"], "CTR (%)": m2["ctr"], "Avg Position": m2["avg_position"]},
        ])
        answer_lines.extend([
            f"🔄 **Comparison: {l2} vs {l1}** ({scope_ch_lbl} • {scope_sec_lbl}):",
            f"- **Clicks:** **{_fmt_m(m2['clicks'])}** vs {_fmt_m(m1['clicks'])} (**{comp['clicks_pct']:+.1f}%** | diff: `{_fmt_m_short(comp['clicks_delta'])}`)",
            f"- **Impressions:** **{_fmt_m(m2['impressions'])}** vs {_fmt_m(m1['impressions'])} (**{comp['impr_pct']:+.1f}%**)",
            f"- **CTR:** **{m2['ctr']:.2f}%** vs {m1['ctr']:.2f}% (**{comp['ctr_delta']:+.2f}%**)",
        ])

    elif len(channels) >= 2 or ("compare" in q_lower and ("channel" in q_lower or "discover" in q_lower or "search" in q_lower or "news" in q_lower)):
        ch_rows = []
        for ch in ["Google Search", "Google Discover", "Google News"]:
            sl = work_df[work_df["Channel"] == ch]
            if not sl.empty:
                mc = calculate_overall_metrics(sl)
                ch_rows.append({
                    "Channel": ch,
                    "Clicks": mc["clicks"],
                    "Impressions": mc["impressions"],
                    "CTR (%)": mc["ctr"],
                    "Avg Position": mc["avg_position"],
                })
        table_df = pd.DataFrame(ch_rows).sort_values("Clicks", ascending=False)
        chart_fig = create_channels_trend_chart(work_df, granularity=gran, metric="Clicks", chart_type="Line")
        answer_lines.append(f"📡 **Channel Comparison ({scope_date_lbl}):**")
        for _, r in table_df.iterrows():
            pos_txt = f" | Pos: {r['Avg Position']:.1f}" if pd.notna(r["Avg Position"]) else ""
            answer_lines.append(f"- **{r['Channel']}:** Clicks **{_fmt_m(r['Clicks'])}** | Impr **{_fmt_m(r['Impressions'])}** | CTR **{r['CTR (%)']:.2f}%**{pos_txt}")

    elif ("compare" in q_lower or "wow" in q_lower or "mom" in q_lower or "growth" in q_lower) and not action_notes:
        if not compare_df.empty and not used_custom_scope:
            cm = calculate_overall_metrics(compare_df)
            delta = calculate_custom_comparison_metrics(overall_m, cm)
            c_lbl = context.get("comp_sub_label", "vs Compare Period")
            answer_lines.extend([
                f"🔄 **Active Period Comparison ({scope_date_lbl} {c_lbl}):**",
                f"- **Clicks:** **{_fmt_m(overall_m['clicks'])}** vs {_fmt_m(cm['clicks'])} (**{delta['clicks_pct']:+.1f}%**)",
                f"- **Impressions:** **{_fmt_m(overall_m['impressions'])}** vs {_fmt_m(cm['impressions'])} (**{delta['impr_pct']:+.1f}%**)",
                f"- **CTR:** **{overall_m['ctr']:.2f}%** vs {cm['ctr']:.2f}% (**{delta['ctr_delta']:+.2f}%**)",
            ])
        else:
            pcomp = compute_period_comparisons(work_df)
            wow = pcomp.get("wow", {})
            prev_w = wow.get("previous", {})
            cur_w = wow.get("current", {})
            answer_lines.extend([
                f"📈 **Week-over-Week Growth ({scope_ch_lbl}):**",
                f"- **Latest 7d ({wow.get('range_curr', '')}):** Clicks **{_fmt_m(cur_w.get('clicks', 0))}** | CTR **{cur_w.get('ctr', 0):.2f}%**",
                f"- **Prev 7d ({wow.get('range_prev', '')}):** Clicks **{_fmt_m(prev_w.get('clicks', 0))}** | CTR **{prev_w.get('ctr', 0):.2f}%**",
                f"- **Change:** Clicks **{wow.get('clicks_pct', 0):+.1f}%** (`{wow.get('clicks_delta', 0):+,.0f}`) | Impr **{wow.get('impr_pct', 0):+.1f}%**",
            ])

    # Branch 3: Traffic Spikes / Drops / Anomalies
    elif any(w in q_lower for w in ["spike", "drop", "anomaly", "anomalies", "sudden", "gir", "badh", "alert"]):
        anom_df = detect_traffic_anomalies(work_df)
        if anom_df.empty:
            answer_lines.append(f"✅ No abnormal traffic spikes or major drops were detected during **{scope_date_lbl}**.")
        else:
            table_df = anom_df.head(12)
            answer_lines.append(f"🚨 **Detected Traffic Spikes & Drops ({scope_date_lbl}):**")
            for _, r in anom_df.head(5).iterrows():
                dt_s = pd.to_datetime(r["Date"]).strftime("%d %b %Y")
                answer_lines.append(f"- **{dt_s} ({r['Channel']} • {r['Section']}):** {r['Type']} — **{_fmt_m(r['Clicks'])}** clicks ({r['Change vs Avg']})")

    # Branch 4: Best / Worst Performing Dates
    elif any(w in q_lower for w in ["best day", "best date", "highest day", "highest date", "peak day", "worst day", "lowest day", "sabse zyada kis din", "kis date"]):
        daily_agg = aggregate_by_period(work_df, granularity="Daily")
        is_lowest = any(w in q_lower for w in ["worst", "lowest", "kam", "minimum"])
        sort_col = "Impressions" if "impression" in q_lower else "Clicks"
        ranked = daily_agg.sort_values(sort_col, ascending=is_lowest).head(top_k)
        table_df = ranked[["Period", "Clicks", "Impressions", "CTR", "Average Position"]]
        top_row = ranked.iloc[0]
        kind_lbl = "Lowest" if is_lowest else "Highest"
        answer_lines.extend([
            f"🏆 **{kind_lbl} Traffic Dates ({scope_ch_lbl} • {scope_date_lbl}):**",
            f"- #1 Date: **{top_row['Period']}** — **{_fmt_m(top_row['Clicks'])}** clicks | **{_fmt_m(top_row['Impressions'])}** impressions | CTR **{top_row['CTR']:.2f}%**",
        ])

    # Branch 5: Top / Bottom / Fastest-Growing Sections
    elif (any(w in q_lower for w in ["section", "vertical", "category", "categories", "top", "worst", "lowest", "best", "highest", "rank"]) and not sections) or "fastest" in q_lower:
        if not sec_df.empty:
            is_bottom = any(w in q_lower for w in ["worst", "lowest", "sabse kam", "weak", "decline", "bottom"])
            if "ctr" in q_lower:
                sort_c = "CTR (%)"
            elif "position" in q_lower or "rank" in q_lower:
                sort_c = "Average Position"
                is_bottom = not is_bottom  # Lower rank #1 is better
            elif "growth" in q_lower or "fastest" in q_lower or "decline" in q_lower:
                sort_c = "Growth vs Prev (%)"
            elif "impression" in q_lower:
                sort_c = "Total Impressions"
            else:
                sort_c = "Total Clicks"

            ranked_sec = sec_df.dropna(subset=[sort_c]).sort_values(sort_c, ascending=is_bottom).head(top_k)
            table_df = ranked_sec[["Rank", "Section", "Total Clicks", "Total Impressions", "CTR (%)", "Average Position", "Clicks Share (%)", "Growth vs Prev (%)"]]
            chart_fig = create_section_comparison_bar(ranked_sec, metric="Total Impressions" if sort_c == "Total Impressions" else "Total Clicks")
            hdr = "Bottom" if is_bottom else f"Top {len(ranked_sec)}"
            answer_lines.append(f"🏅 **{hdr} Sections by {sort_c} ({scope_date_lbl} • {scope_ch_lbl}):**")
            for idx_r, (_, r) in enumerate(ranked_sec.iterrows(), 1):
                answer_lines.append(
                    f"{idx_r}. **{r['Section']}:** Clicks **{_fmt_m(r['Total Clicks'])}** ({r['Clicks Share (%)']}% share) • "
                    f"Impr **{_fmt_m(r['Total Impressions'])}** • CTR **{r['CTR (%)']:.2f}%** • Growth **{r['Growth vs Prev (%)']:+.1f}%**"
                )

    # Branch 6: SEO Tips / Recommendations / Insights
    elif any(w in q_lower for w in ["tip", "recommend", "suggest", "improve", "seo", "strategy", "kya kare", "badhaye", "increase"]):
        answer_lines.append(f"💡 **Data-Driven SEO Insights & Action Plan ({scope_date_lbl}):**")
        if not sec_df.empty:
            low_ctr_high_impr = sec_df[(sec_df["CTR (%)"] < sec_df["CTR (%)"].median()) & (sec_df["Total Impressions"] > sec_df["Total Impressions"].median())]
            if not low_ctr_high_impr.empty:
                opps = ", ".join(low_ctr_high_impr.head(3)["Section"].tolist())
                answer_lines.append(f"- 🎯 **CTR Optimization Opportunity:** **{opps}** show below-median CTR despite high impressions — test stronger headlines, meta titles, and Discover thumbnails.")
            striking = sec_df[(sec_df["Average Position"].notna()) & (sec_df["Average Position"] >= 4.0) & (sec_df["Average Position"] <= 12.0)]
            if not striking.empty:
                sd_list = ", ".join(striking.head(3)["Section"].tolist())
                answer_lines.append(f"- 🚀 **Striking-Distance Rankings (Pos 4–12):** **{sd_list}** are close to Top-3 — strengthen internal linking and content freshness to capture significant click gains.")
            decliners = sec_df[sec_df["Growth vs Prev (%)"] < 0].sort_values("Growth vs Prev (%)")
            if not decliners.empty:
                dec_top = decliners.iloc[0]
                answer_lines.append(f"- ⚠️ **Focus Section:** **{dec_top['Section']}** declined by `{dec_top['Growth vs Prev (%)']:+.1f}%` vs prior period; audit recent top stories and keyword rankings.")
            table_df = sec_df.head(8)[["Section", "Total Clicks", "Total Impressions", "CTR (%)", "Average Position", "Growth vs Prev (%)"]]

    # Branch 7: Inline Trend Chart / General Summary Answer
    else:
        if not action_notes or has_question_cue:
            pos_str = f"**{overall_m['avg_position']:.1f}**" if overall_m["avg_position"] else "N/A"
            answer_lines.extend([
                f"📊 **Performance Summary ({scope_date_lbl} • {scope_ch_lbl} • {scope_sec_lbl}):**",
                f"- **Total Clicks:** **{_fmt_m(overall_m['clicks'])}**",
                f"- **Total Impressions:** **{_fmt_m(overall_m['impressions'])}**",
                f"- **Average CTR:** **{overall_m['ctr']:.2f}%**",
                f"- **Avg Search Position:** {pos_str}",
            ])
            if not work_df.empty:
                # Add channel split if multiple channels present
                ch_present = work_df["Channel"].unique()
                if len(ch_present) > 1:
                    splits = []
                    for ch in ["Google Search", "Google Discover", "Google News"]:
                        c_sub = work_df[work_df["Channel"] == ch]["Clicks"].sum()
                        if c_sub > 0:
                            pct = round(c_sub / overall_m["clicks"] * 100, 1) if overall_m["clicks"] > 0 else 0
                            splits.append(f"{ch}: **{_fmt_m_short(c_sub)}** ({pct}%)")
                    if splits:
                        answer_lines.append("- **Channel Split:** " + " | ".join(splits))

                if not sec_df.empty and not sections:
                    top_s = sec_df.iloc[0]
                    answer_lines.append(f"- **#1 Top Section:** **{top_s['Section']}** (**{_fmt_m(top_s['Total Clicks'])}** clicks)")

                # Show trend chart if user explicitly asked for chart/trend/graph OR for summary view
                if any(w in q_lower for w in ["trend", "chart", "graph", "summary", "summarize", "dikhao", "performance", "batao"]):
                    agg_t = aggregate_by_period(work_df, granularity=gran)
                    if not agg_t.empty:
                        chart_fig = create_advanced_gsc_visualizer_chart(
                            agg_df=agg_t,
                            selected_metrics=["Clicks", "Impressions"],
                            channel=channels[0] if len(channels) == 1 else "Google Search",
                            title=f"{scope_ch_lbl} Trend ({scope_date_lbl})",
                            chart_type="Bar" if "bar" in q_lower else "Line",
                            height=330,
                        )
                        table_df = agg_t.tail(10)

    base_answer = "\n".join(answer_lines).strip()
    engine_name = "GSC Smart Agent"

    # Optional Gemini LLM polish on top of exact verified data (when API key provided & not a pure action)
    if gemini_api_key and not action_notes and not download_bytes:
        grounded_facts = {
            "scope_date": scope_date_lbl,
            "scope_channel": scope_ch_lbl,
            "scope_sections": scope_sec_lbl,
            "overall_metrics": overall_m,
            "top_sections": sec_df.head(5)[["Section", "Total Clicks", "Total Impressions", "CTR (%)", "Growth vs Prev (%)"]].to_dict("records") if not sec_df.empty else [],
        }
        ai_text = _synthesize_with_gemini(gemini_api_key, q, grounded_facts, base_answer)
        if ai_text:
            base_answer = ai_text
            engine_name = "Gemini AI + Live GSC Data"

    return {
        "answer_md": base_answer,
        "actions": actions,
        "actions_taken": action_notes,
        "table_df": table_df,
        "chart_fig": chart_fig,
        "download_bytes": download_bytes,
        "download_name": download_name,
        "download_mime": download_mime,
        "engine": engine_name,
    }
