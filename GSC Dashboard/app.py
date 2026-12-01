"""
Enterprise Google Search Console (GSC) Analytics Dashboard
Built with Streamlit, Plotly, Pandas, and OpenPyXL.
"""

import os
import sys
from datetime import datetime, timedelta
import pandas as pd
import numpy as np
import streamlit as st

# Add current directory to path for relative imports
CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
if CURRENT_DIR not in sys.path:
    sys.path.insert(0, CURRENT_DIR)

from modules.data_loader import (
    load_data_from_file,
    load_data_from_google_sheets,
    clean_and_standardize_data,
    STANDARD_SECTIONS
)
from modules.sample_data import generate_sample_gsc_data
from modules.analytics import (
    calculate_overall_metrics,
    aggregate_by_period,
    compute_period_comparisons,
    analyze_sections_performance,
    detect_traffic_anomalies,
    get_top_performing_dates,
    generate_executive_summary,
    calculate_custom_comparison_metrics,
    align_periods_for_comparison
)
from modules.charts import (
    create_channels_trend_chart,
    create_channel_share_donut,
    create_dual_axis_performance_chart,
    create_comparison_line_chart,
    create_advanced_gsc_visualizer_chart,
    create_section_comparison_bar,
    create_section_growth_divergence_chart,
    create_section_ctr_vs_position_scatter,
    create_multi_section_trend_chart,
    create_section_channel_breakdown_bar,
    COLOR_SEARCH,
    COLOR_DISCOVER,
    COLOR_NEWS
)
from modules.exporter import (
    generate_master_excel_workbook,
    generate_single_report_excel,
    export_dataframe_to_csv,
    export_to_google_sheet_via_gspread
)
from modules.ai_agent import run_agent_query


@st.cache_data(show_spinner=False)
def get_cached_master_excel(raw_df_bytes_hash, _raw_df, _filtered_df, _sec_summary_df, _exec_summary):
    """Cached master workbook generation."""
    return generate_master_excel_workbook(
        raw_df=_raw_df,
        filtered_df=_filtered_df,
        sec_summary_df=_sec_summary_df,
        exec_summary=_exec_summary
    ).getvalue()


@st.cache_data(show_spinner=False)
def get_cached_single_excel(df_len_hash, _df, sheet_name: str):
    """Cached single sheet excel generation."""
    return generate_single_report_excel(_df, sheet_name=sheet_name).getvalue()

# ---------------------------------------------------------
# Page Configuration
# ---------------------------------------------------------
st.set_page_config(
    page_title="GSC Enterprise Analytics Dashboard",
    page_icon=None,
    layout="wide",
    initial_sidebar_state="expanded"
)

# ---------------------------------------------------------
# Handle Google OAuth 2.0 Redirect Callback
# ---------------------------------------------------------
from modules.gsc_api import (
    exchange_code_for_token,
    get_google_auth_url,
    get_active_session,
    clear_user_session,
    list_authorized_sites,
    query_search_console_api,
    fetch_full_exact_gsc_dataset
)

if "code" in st.query_params:
    auth_code = st.query_params["code"]
    st.query_params.clear()  # Clean URL immediately so stale code cannot cause repeat errors
    with st.spinner("Authenticating with Google..."):
        tok, prof, err = exchange_code_for_token(auth_code)
        if err:
            st.error(f"❌ Google Login Error: {err}")
            st.info("💡 Please click **'Sign in with Google'** in the sidebar to try again.")
        elif tok and prof:
            st.session_state["user_token"] = tok
            st.session_state["user_profile"] = prof
            st.toast(f"🎉 Welcome, {prof.get('name', 'User')}!", icon="✅")
            st.rerun()

# ---------------------------------------------------------
# Custom Modern CSS Styling
# ---------------------------------------------------------
st.markdown("""
<style>
    /* Global Typography & Background */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    }

    /* Compact, Organized Sidebar Styling */
    section[data-testid="stSidebar"] > div:first-child {
        padding-top: 0.75rem !important;
        padding-bottom: 0.75rem !important;
    }
    section[data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
        gap: 0.42rem !important;
    }
    section[data-testid="stSidebar"] hr {
        margin: 0.35rem 0 !important;
    }
    section[data-testid="stSidebar"] .stRadio > div {
        gap: 0.2rem !important;
    }
    section[data-testid="stSidebar"] label[data-baseweb="radio"] {
        padding: 2px 4px !important;
        margin-bottom: 0px !important;
    }
    
    /* Top Header Bar */
    .top-header-banner {
        background: linear-gradient(135deg, #1E3A8A 0%, #2563EB 50%, #3B82F6 100%);
        padding: 20px 28px;
        border-radius: 14px;
        color: white;
        margin-bottom: 24px;
        box-shadow: 0 8px 20px -4px rgba(37, 99, 235, 0.25);
    }
    .top-header-title {
        font-size: 26px;
        font-weight: 700;
        margin: 0;
        letter-spacing: -0.5px;
    }
    .top-header-subtitle {
        font-size: 14px;
        opacity: 0.88;
        margin-top: 4px;
    }
    
    /* Custom KPI Metric Cards */
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 18px 20px;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.04);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 16px rgba(0, 0, 0, 0.08);
    }
    .kpi-label {
        font-size: 13px;
        font-weight: 600;
        color: #64748B;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 6px;
    }
    .kpi-value {
        font-size: 26px;
        font-weight: 700;
        color: #0F172A;
        line-height: 1.2;
    }
    .kpi-sub {
        font-size: 12px;
        color: #64748B;
        margin-top: 6px;
        display: flex;
        align-items: center;
        flex-wrap: wrap;
        gap: 4px 6px;
    }
    .kpi-badge-positive {
        display: inline-block;
        background-color: #DCFCE7;
        color: #166534;
        padding: 2px 8px;
        border-radius: 20px;
        font-size: 12px;
        font-weight: 600;
    }
    .kpi-badge-negative {
        display: inline-block;
        background-color: #FEE2E2;
        color: #991B1B;
        padding: 2px 8px;
        border-radius: 20px;
        font-size: 12px;
        font-weight: 600;
    }
    
    /* Channel Specific Color Accents */
    .kpi-search {
        border-left: 5px solid #1A73E8;
    }
    .kpi-discover {
        border-left: 5px solid #FF7043;
    }
    .kpi-news {
        border-left: 5px solid #0F9D58;
    }
    
    /* Section / Executive Cards */
    .summary-box {
        background-color: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 20px 24px;
        margin-bottom: 20px;
    }
    .summary-heading {
        font-size: 16px;
        font-weight: 700;
        color: #1E293B;
        margin-bottom: 12px;
        display: flex;
        align-items: center;
        gap: 8px;
    }
    
    /* Data table header tweak */
    .stDataFrame {
        border-radius: 8px;
        overflow: hidden;
    }
    
    /* Alert badges */
    .alert-pill {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 12px;
        font-size: 11px;
        font-weight: 600;
    }

    /* Instant Hover Full Number Tooltip for M-formatted Metrics */
    .m-val-hover {
        position: relative;
        cursor: help;
        border-bottom: 1px dotted rgba(100, 116, 139, 0.5);
        display: inline-block;
    }
    .m-val-hover::after {
        content: attr(data-full);
        position: absolute;
        bottom: 118%;
        left: 50%;
        transform: translateX(-50%);
        background: #0F172A;
        color: #FFFFFF;
        padding: 5px 10px;
        border-radius: 6px;
        font-size: 12px;
        font-weight: 600;
        line-height: 1.3;
        white-space: nowrap;
        opacity: 0;
        pointer-events: none;
        transition: opacity 0.14s ease;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.28);
        z-index: 9999;
    }
    .m-val-hover:hover::after {
        opacity: 1;
    }

    /* Removable Active Filter Pill Chips (GSC Style with X) */
    div[class*="st-key-rm_chip_"] button {
        border-radius: 999px !important;
        padding: 3px 12px !important;
        min-height: 30px !important;
        height: auto !important;
        font-size: 12.5px !important;
        font-weight: 600 !important;
        background-color: #EFF6FF !important;
        border: 1px solid #BFDBFE !important;
        color: #1D4ED8 !important;
        white-space: nowrap !important;
        width: auto !important;
        transition: all 0.14s ease !important;
    }
    div[class*="st-key-rm_chip_"] button:hover {
        background-color: #FEE2E2 !important;
        border-color: #FCA5A5 !important;
        color: #B91C1C !important;
    }
    div[class*="st-key-rm_chip_all"] button {
        background-color: #F8FAFC !important;
        border: 1px solid #CBD5E1 !important;
        color: #475569 !important;
    }
    div[class*="st-key-rm_chip_all"] button:hover {
        background-color: #FEE2E2 !important;
        border-color: #FCA5A5 !important;
        color: #B91C1C !important;
    }
    div[class*="st-key-sb_rm_"] button, div[class*="st-key-sb_reset_all"] button {
        border-radius: 999px !important;
        padding: 2px 10px !important;
        min-height: 26px !important;
        height: auto !important;
        font-size: 11.5px !important;
        font-weight: 600 !important;
        background-color: #FEF2F2 !important;
        border: 1px solid #FECACA !important;
        color: #B91C1C !important;
        transition: all 0.14s ease !important;
    }
    div[class*="st-key-sb_rm_"] button:hover, div[class*="st-key-sb_reset_all"] button:hover {
        background-color: #FEE2E2 !important;
        border-color: #F87171 !important;
    }

    /* Sticky Floating Bottom-Right Ask Dashboard AI Pill & Chat Card (Matched to Dashboard Blue Theme) */
    div[class*="st-key-sticky_ai_fab"] {
        position: fixed !important;
        bottom: 54px !important;
        right: 24px !important;
        z-index: 99995 !important;
        width: auto !important;
    }
    div[class*="st-key-sticky_ai_fab"] button {
        border-radius: 999px !important;
        background: linear-gradient(135deg, #1E3A8A 0%, #2563EB 55%, #3B82F6 100%) !important;
        color: #FFFFFF !important;
        border: 1px solid rgba(255, 255, 255, 0.2) !important;
        padding: 10px 20px !important;
        min-height: 44px !important;
        font-size: 14px !important;
        font-weight: 600 !important;
        letter-spacing: 0.1px !important;
        box-shadow: 0 10px 26px rgba(37, 99, 235, 0.36) !important;
        transition: transform 0.15s ease, box-shadow 0.15s ease !important;
    }
    div[class*="st-key-sticky_ai_fab"] button:hover {
        transform: translateY(-2px) !important;
        box-shadow: 0 14px 30px rgba(37, 99, 235, 0.48) !important;
        color: #FFFFFF !important;
    }
    div[class*="st-key-sticky_ai_panel"] {
        position: fixed !important;
        bottom: 108px !important;
        right: 24px !important;
        width: 420px !important;
        max-width: calc(100vw - 28px) !important;
        max-height: 75vh !important;
        background: #FFFFFF !important;
        border: 1px solid #BFDBFE !important;
        border-top: 4px solid #2563EB !important;
        border-radius: 16px !important;
        box-shadow: 0 20px 50px rgba(30, 58, 138, 0.2) !important;
        z-index: 99994 !important;
        padding: 14px 16px !important;
    }
    div[class*="st-key-sticky_ai_close"] button {
        border-radius: 8px !important;
        border: none !important;
        background: transparent !important;
        color: #64748B !important;
        font-size: 15px !important;
        padding: 4px 8px !important;
        min-height: 30px !important;
    }
    div[class*="st-key-sticky_ai_close"] button:hover,
    div[class*="st-key-ai_close_full_tab_btn"] button:hover {
        background: #FEE2E2 !important;
        border-color: #FCA5A5 !important;
        color: #B91C1C !important;
    }
    div[class*="st-key-sticky_ai_form"] button[kind="primaryFormSubmit"] {
        background: linear-gradient(135deg, #1E3A8A 0%, #2563EB 100%) !important;
        border-color: #2563EB !important;
        color: #FFFFFF !important;
        border-radius: 10px !important;
    }
    div[class*="st-key-sticky_ai_form"] button[kind="primaryFormSubmit"]:hover {
        background: linear-gradient(135deg, #1D4ED8 0%, #3B82F6 100%) !important;
        border-color: #1D4ED8 !important;
    }
    div[class*="st-key-sticky_ex_"] button, div[class*="st-key-ai_quick_prompt_"] button {
        border-radius: 10px !important;
        background: #EFF6FF !important;
        border: 1px solid #BFDBFE !important;
        color: #1E40AF !important;
        font-weight: 600 !important;
    }
    div[class*="st-key-sticky_ex_"] button:hover, div[class*="st-key-ai_quick_prompt_"] button:hover {
        background: #DBEAFE !important;
        border-color: #60A5FA !important;
        color: #1E3A8A !important;
    }
    @media (max-width: 640px) {
        div[class*="st-key-sticky_ai_fab"],
        div[class*="st-key-sticky_ai_panel"] {
            right: 12px !important;
        }
    }
</style>
""", unsafe_allow_html=True)


# ---------------------------------------------------------
# Session State Initialization (Auto-refreshes if dataset file updates)
# ---------------------------------------------------------
@st.cache_data(show_spinner=False)
def _load_default_csv_cached(file_path: str, file_sig: str) -> pd.DataFrame:
    df = pd.read_csv(file_path)
    return clean_and_standardize_data(df)


sample_file_path = os.path.join(CURRENT_DIR, "data", "sample_gsc_data.csv")
current_file_sig = f"csv_{os.path.getsize(sample_file_path)}" if os.path.exists(sample_file_path) else "generated"

if (
    "raw_data" not in st.session_state
    or st.session_state.get("loaded_file_sig") not in (current_file_sig, "custom_source")
):
    if os.path.exists(sample_file_path):
        st.session_state["raw_data"] = _load_default_csv_cached(sample_file_path, current_file_sig)
    else:
        st.session_state["raw_data"] = generate_sample_gsc_data(days=485)
    st.session_state["loaded_file_sig"] = current_file_sig
    st.session_state["data_source_name"] = "Live GSC API (https://indianexpress.com/)"
    st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

if "data_source_name" not in st.session_state:
    st.session_state["data_source_name"] = "Live GSC API (https://indianexpress.com/)"

if "last_refresh_time" not in st.session_state:
    st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

if "custom_sections" not in st.session_state:
    st.session_state["custom_sections"] = []

if "selected_sections_state" not in st.session_state:
    st.session_state["selected_sections_state"] = None

if st.session_state.get("refresh_flash_msg"):
    st.toast(st.session_state.pop("refresh_flash_msg"), icon="✅")

if "agent_chat_history" not in st.session_state:
    st.session_state["agent_chat_history"] = []

if "sticky_ai_open" not in st.session_state:
    st.session_state["sticky_ai_open"] = False

if "ai_return_page" not in st.session_state:
    st.session_state["ai_return_page"] = "Overall Performance"

if "agent_default_chart_type" not in st.session_state:
    st.session_state["agent_default_chart_type"] = "📈 Line"

if "agent_gemini_key" not in st.session_state:
    try:
        st.session_state["agent_gemini_key"] = st.secrets.get("GEMINI_API_KEY", "")
    except Exception:
        st.session_state["agent_gemini_key"] = ""


def _process_pending_agent_actions():
    """Executes queued AI Agent dashboard commands BEFORE any sidebar/main widgets instantiate."""
    pending = st.session_state.pop("_agent_pending_actions", [])
    if not pending:
        return

    raw_df_cur = st.session_state.get("raw_data")
    chart_keys = [
        "overall_norm_chart_type_seg",
        "overall_comp_chart_type_seg",
        "search_viz_chart_type_seg",
        "disc_viz_chart_type_seg",
        "news_viz_chart_type_seg",
        "sec_multi_chart_type_seg",
    ]
    for k in list(st.session_state.keys()):
        if k.startswith("drill_viz_") and k.endswith("_chart_type_seg"):
            chart_keys.append(k)

    for act in pending:
        atype = act.get("type")
        if atype == "reset_all":
            st.session_state["gsc_date_mode_seg"] = "📅 Filter"
            st.session_state["date_range_preset_select"] = "Last 28 Days"
            st.session_state["global_granularity_select"] = "Daily"
            st.session_state["global_channel_select"] = "All Channels"
            st.session_state["sec_filter_selection"] = None
            for k in ["custom_start_applied", "custom_end_applied", "custom_start_date_input", "custom_end_date_input", "by_month_select", "gsc_compare_preset_select", "comp_custom_start_applied", "comp_custom_end_applied"]:
                st.session_state.pop(k, None)
        elif atype == "remove_compare":
            st.session_state["gsc_date_mode_seg"] = "📅 Filter"
            for k in ["gsc_compare_preset_select", "comp_custom_start_applied", "comp_custom_end_applied"]:
                st.session_state.pop(k, None)
        elif atype == "remove_date":
            st.session_state["date_range_preset_select"] = "Last 28 Days"
            for k in ["custom_start_applied", "custom_end_applied", "custom_start_date_input", "custom_end_date_input", "by_month_select"]:
                st.session_state.pop(k, None)
        elif atype == "remove_channel":
            st.session_state["global_channel_select"] = "All Channels"
        elif atype == "remove_sections":
            st.session_state["sec_filter_selection"] = None
        elif atype == "navigate":
            st.session_state["nav_radio_select"] = act["value"]
        elif atype == "enable_compare":
            st.session_state["gsc_date_mode_seg"] = "🔄 Compare"
            st.session_state["gsc_compare_preset_select"] = act["preset"]
        elif atype == "set_date_preset":
            st.session_state["gsc_date_mode_seg"] = "📅 Filter"
            st.session_state["date_range_preset_select"] = act["value"]
        elif atype == "set_month":
            st.session_state["gsc_date_mode_seg"] = "📅 Filter"
            avail_months = []
            if raw_df_cur is not None and not raw_df_cur.empty:
                avail_months = [p.strftime("%B %Y") for p in sorted(raw_df_cur["Date"].dt.to_period("M").unique(), reverse=True)]
            if act.get("month_label") in avail_months:
                st.session_state["date_range_preset_select"] = "By Month (Select Month)"
                st.session_state["by_month_select"] = act["month_label"]
            else:
                st.session_state["date_range_preset_select"] = "Custom Range"
                st.session_state["custom_start_applied"] = act["start"]
                st.session_state["custom_end_applied"] = act["end"]
        elif atype == "set_custom_date":
            st.session_state["gsc_date_mode_seg"] = "📅 Filter"
            st.session_state["date_range_preset_select"] = "Custom Range"
            st.session_state["custom_start_applied"] = act["start"]
            st.session_state["custom_end_applied"] = act["end"]
        elif atype == "set_channel":
            st.session_state["global_channel_select"] = act["value"]
        elif atype == "set_granularity":
            st.session_state["global_granularity_select"] = act["value"]
        elif atype == "set_sections":
            st.session_state["sec_filter_selection"] = list(act["value"])
        elif atype == "set_chart_type":
            val = act["value"]
            st.session_state["agent_default_chart_type"] = val
            for ck in set(chart_keys):
                st.session_state[ck] = val


_process_pending_agent_actions()

# Safe defaults prior to widget instantiation (prevents Session State API warnings)
st.session_state.setdefault("nav_radio_select", "Overall Performance")
st.session_state.setdefault("gsc_date_mode_seg", "📅 Filter")
st.session_state.setdefault("date_range_preset_select", "Last 28 Days")
st.session_state.setdefault("gsc_compare_preset_select", "Compare last 28 days to previous period")
st.session_state.setdefault("global_granularity_select", "Daily")
st.session_state.setdefault("global_channel_select", "All Channels")


# ---------------------------------------------------------
# Number Formatting Helpers (Millions 'M' + Hover Full Number)
# ---------------------------------------------------------
def format_in_millions(val) -> str:
    """Formats numbers >= 10,000 into clean Millions (e.g., 22.58M, 1,714.85M)."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "0"
    v = float(val)
    if abs(v) >= 10_000:
        return f"{v / 1_000_000:,.2f}M"
    return f"{int(round(v)):,}"


def m_hover_html(val, suffix: str = "") -> str:
    """Wraps a Millions-formatted number with an instant full-number hover tooltip."""
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return f"0{suffix}"
    full_str = f"{int(round(float(val))):,}"
    short_str = format_in_millions(val)
    return f'<span class="m-val-hover" data-full="Exact: {full_str}{suffix}" title="{full_str}{suffix}">{short_str}</span>'


# ---------------------------------------------------------
# Helper Component: Render KPI Metric Card
# ---------------------------------------------------------
def render_metric_card(
    label: str,
    value: str,
    sub_text: str = "",
    delta_pct: float = None,
    delta_is_inverted: bool = False,
    card_type: str = "default",
    raw_number: float = None,
    delta_abs: float = None,
    prev_value_str: str = "",
    prev_raw_number: float = None,
    delta_unit: str = "%",
    sub_tooltip: str = ""
):
    """Render HTML styled KPI card cleanly, supporting M-display, exact hover numbers, and clear comparison values."""
    accent_class = ""
    if card_type == "search":
        accent_class = "kpi-search"
    elif card_type == "discover":
        accent_class = "kpi-discover"
    elif card_type == "news":
        accent_class = "kpi-news"

    display_val = m_hover_html(raw_number) if raw_number is not None else value

    badge_html = ""
    if delta_pct is not None:
        # For rankings/positions, a negative delta (e.g. from 5 to 4) is an improvement
        is_positive = (delta_pct < 0) if delta_is_inverted else (delta_pct >= 0)
        cls = "kpi-badge-positive" if is_positive else "kpi-badge-negative"
        arrow = "▲" if delta_pct >= 0 else "▼"
        fmt = ".2f" if abs(delta_pct) < 1.0 else ".1f"
        abs_part = ""
        badge_title = ""
        if delta_abs is not None:
            sign = "+" if delta_abs >= 0 else "-"
            abs_part = f" ({sign}{format_in_millions(abs(delta_abs))})"
            badge_title = f' title="Exact diff: {sign}{int(round(abs(delta_abs))):,}"'
        badge_html = f'<span class="{cls}"{badge_title}>{arrow} {abs(delta_pct):{fmt}}{delta_unit}{abs_part}</span>'

    tip_attr = f' title="{sub_tooltip}"' if sub_tooltip else ""
    if prev_raw_number is not None:
        prev_disp = m_hover_html(prev_raw_number)
        sub_span = f'<span{tip_attr}>{sub_text}: <b>{prev_disp}</b></span>'
    elif prev_value_str:
        sub_span = f'<span{tip_attr}>{sub_text}: <b>{prev_value_str}</b></span>'
    else:
        sub_span = f'<span{tip_attr}>{sub_text}</span>' if sub_text else ""

    html = f'<div class="kpi-card {accent_class}"><div class="kpi-label">{label}</div><div class="kpi-value">{display_val}</div><div class="kpi-sub">{badge_html}{sub_span}</div></div>'
    st.markdown(html, unsafe_allow_html=True)


def render_kpi_summary_row(
    metrics: dict,
    comp_dict: dict,
    sub_label: str,
    prefix: str = "",
    card_type: str = "default",
    include_position: bool = True
):
    """Renders 3 or 4 KPI cards with M values, exact hover totals, delta numbers, and previous-period values."""
    prev_m = (comp_dict or {}).get("previous") or {}
    has_prev = prev_m.get("clicks", 0) > 0 or prev_m.get("impressions", 0) > 0

    sub_tip = f"Previous period: {comp_dict['range_prev']}" if (comp_dict or {}).get("range_prev") else ""
    prev_clicks = prev_m.get("clicks") if has_prev else None
    prev_impr = prev_m.get("impressions") if has_prev else None
    prev_ctr_str = f"{prev_m['ctr']:.2f}%" if has_prev else ""
    prev_pos_str = f"{prev_m['avg_position']:.1f}" if (has_prev and prev_m.get("avg_position")) else ""

    lbl_clicks = f"{prefix} Clicks".strip() if prefix else "Total Organic Clicks"
    lbl_impr = f"{prefix} Impressions".strip() if prefix else "Total Impressions"
    lbl_ctr = f"{prefix} CTR".strip() if prefix else "Average CTR"
    lbl_pos = f"{prefix} Avg Position".strip() if prefix else "Avg Search Position"

    cols = st.columns(4 if include_position else 3)
    with cols[0]:
        render_metric_card(
            label=lbl_clicks,
            value=format_in_millions(metrics["clicks"]),
            sub_text=sub_label,
            delta_pct=comp_dict.get("clicks_pct", 0.0) if has_prev else None,
            delta_abs=comp_dict.get("clicks_delta") if has_prev else None,
            prev_raw_number=prev_clicks,
            sub_tooltip=sub_tip,
            card_type=card_type,
            raw_number=metrics["clicks"]
        )
    with cols[1]:
        render_metric_card(
            label=lbl_impr,
            value=format_in_millions(metrics["impressions"]),
            sub_text=sub_label,
            delta_pct=comp_dict.get("impr_pct", 0.0) if has_prev else None,
            delta_abs=comp_dict.get("impr_delta") if has_prev else None,
            prev_raw_number=prev_impr,
            sub_tooltip=sub_tip,
            card_type=card_type,
            raw_number=metrics["impressions"]
        )
    with cols[2]:
        render_metric_card(
            label=lbl_ctr,
            value=f"{metrics['ctr']:.2f}%",
            sub_text=sub_label,
            delta_pct=comp_dict.get("ctr_delta", 0.0) if has_prev else None,
            prev_value_str=prev_ctr_str,
            sub_tooltip=sub_tip,
            card_type=card_type
        )
    if include_position:
        with cols[3]:
            pos_val = f"{metrics['avg_position']:.1f}" if metrics.get("avg_position") else "N/A"
            render_metric_card(
                label=lbl_pos,
                value=pos_val,
                sub_text=sub_label if prev_pos_str else "Weighted Rank",
                delta_pct=comp_dict.get("pos_delta") if has_prev else None,
                delta_is_inverted=True,
                delta_unit=" pos",
                prev_value_str=prev_pos_str,
                sub_tooltip=sub_tip,
                card_type=card_type
            )


def render_gsc_visualizer_section(
    primary_df: pd.DataFrame,
    comp_df: pd.DataFrame,
    compare_enabled: bool,
    default_granularity: str,
    channel: str,
    title_prefix: str,
    has_position: bool,
    key_prefix: str,
    height: int = 430
):
    """
    Renders a clean, clutter-free Advanced GSC Visualizer control bar and multi-line chart.
    Supports interactive metric toggling (Clicks, Impressions, CTR, Position),
    7D Moving Average, Peak/Drop markers, Range Zoom, and automatic Compare overlays.
    """
    with st.container(border=True):
        vc1, vc2, vc3, vc4 = st.columns([0.95, 0.78, 1.85, 1.25])
        with vc1:
            selected_g = st.segmented_control(
                "Granularity",
                options=["Daily", "Weekly", "Monthly"],
                default=default_granularity,
                label_visibility="collapsed",
                key=f"{key_prefix}_gran_seg"
            ) or default_granularity
        with vc2:
            ct_key = f"{key_prefix}_chart_type_seg"
            st.session_state.setdefault(ct_key, st.session_state.get("agent_default_chart_type", "📈 Line"))
            selected_chart_type = st.segmented_control(
                "Chart Type",
                options=["📈 Line", "📊 Bar"],
                label_visibility="collapsed",
                key=ct_key
            ) or "📈 Line"
        with vc3:
            metric_choices = (
                ["🟦 Clicks", "🟪 Impressions", "🟩 CTR", "🟧 Position"]
                if has_position
                else ["🟦 Clicks", "🟪 Impressions", "🟩 CTR"]
            )
            selected_metrics = st.pills(
                "Metrics to Plot",
                options=metric_choices,
                selection_mode="multi",
                default=["🟦 Clicks", "🟪 Impressions"],
                label_visibility="collapsed",
                key=f"{key_prefix}_metric_pills"
            )
            if not selected_metrics:
                selected_metrics = ["🟦 Clicks"]
        with vc4:
            viz_tools = st.pills(
                "Visualizer Options",
                options=["📈 7D Avg", "⭐ Peaks", "🎚️ Zoom"],
                selection_mode="multi",
                default=[],
                label_visibility="collapsed",
                key=f"{key_prefix}_viz_tools"
            ) or []

        agg_cur = aggregate_by_period(primary_df, granularity=selected_g)
        aligned_comp = (
            align_periods_for_comparison(primary_df, comp_df, granularity=selected_g)
            if (compare_enabled and comp_df is not None and not comp_df.empty)
            else None
        )

        clean_names = [m.split(" ", 1)[-1] for m in selected_metrics]
        chart_title = f"{title_prefix}: {' & '.join(clean_names)} ({selected_g})"

        fig = create_advanced_gsc_visualizer_chart(
            agg_df=agg_cur,
            selected_metrics=clean_names,
            aligned_df=aligned_comp,
            channel=channel,
            title=chart_title,
            chart_type=selected_chart_type,
            show_moving_avg=("📈 7D Avg" in viz_tools),
            show_peaks_drops=("⭐ Peaks" in viz_tools),
            show_range_slider=("🎚️ Zoom" in viz_tools),
            primary_label="Current",
            comp_label="Compare",
            height=height
        )
        st.plotly_chart(fig, use_container_width=True)

    return selected_g, agg_cur, aligned_comp


# ---------------------------------------------------------
# Sidebar: Navigation & Advanced Filters
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("#### 📊 GSC Analytics Pro")
    src_short = "Live GSC API" if "Live GSC" in st.session_state["data_source_name"] else st.session_state["data_source_name"][:24]
    st.caption(f"🟢 **{src_short}** • {st.session_state['last_refresh_time'][5:16]}")
    
    # ---------------------------------------------------------
    # Indian Express SSO User Profile Widget (Compact)
    # ---------------------------------------------------------
    from modules.gsc_api import get_active_session, clear_user_session, run_oauth_flow_for_user

    if "user_token" not in st.session_state:
        st.session_state["user_token"] = None
        st.session_state["user_profile"] = None

    if st.session_state["user_token"] is None:
        saved_tok, saved_prof, _ = get_active_session()
        if saved_tok:
            st.session_state["user_token"] = saved_tok
            st.session_state["user_profile"] = saved_prof

    active_user = st.session_state.get("user_profile")
    saved_oauth_client_path = os.path.join(CURRENT_DIR, "data", "client_secret.json")

    if active_user and active_user.get("email"):
        u_email = active_user.get("email", "")
        u_name = active_user.get("name", u_email.split("@")[0])
        is_ie = u_email.endswith("@indianexpress.com")

        with st.container(border=True):
            badge_clr = "#137333" if is_ie else "#92400E"
            badge_bg = "#E6F4EA" if is_ie else "#FEF3C7"
            badge_txt = "IE SSO" if is_ie else "External"
            st.markdown(f'👤 <b>{u_name}</b> <span style="background:{badge_bg};color:{badge_clr};padding:1px 6px;border-radius:8px;font-size:10px;font-weight:600;">{badge_txt}</span>', unsafe_allow_html=True)
            st.caption(f"`{u_email}`")

            u_col1, u_col2 = st.columns(2)
            with u_col1:
                if st.button("🚪 Logout", key="btn_user_logout_sidebar", use_container_width=True):
                    clear_user_session()
                    st.session_state["user_token"] = None
                    st.session_state["user_profile"] = None
                    st.rerun()
            with u_col2:
                if st.button("🚀 Sync GSC", key="btn_user_sync_sidebar", type="primary", use_container_width=True):
                    with st.spinner("Fetching exact 16-month live Search Console data (Search, Discover, News)..."):
                        token = st.session_state.get("user_token")
                        if token:
                            end_dt = datetime.now() - timedelta(days=2)
                            start_dt = end_dt - timedelta(days=486)
                            start_str = start_dt.strftime("%Y-%m-%d")
                            end_str = end_dt.strftime("%Y-%m-%d")

                            exact_df, q_err = fetch_full_exact_gsc_dataset(
                                site_url="https://indianexpress.com/",
                                access_token=token,
                                start_date=start_str,
                                end_date=end_str,
                                channels=["Google Search", "Google Discover", "Google News"],
                                client_email=u_email
                            )

                            if exact_df is not None and not exact_df.empty:
                                cleaned_df = clean_and_standardize_data(exact_df)
                                st.session_state["raw_data"] = cleaned_df
                                st.session_state["loaded_file_sig"] = "custom_source"
                                st.session_state["data_source_name"] = "Live GSC API (https://indianexpress.com/)"
                                st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                st.cache_data.clear()
                                st.session_state["refresh_flash_msg"] = "Full 16-month live GSC data synced across Search, Discover & News!"
                                st.rerun()
                            elif q_err:
                                st.error(q_err)
                            else:
                                st.warning("No rows returned or permissions pending.")
    else:
        auth_url, auth_err = get_google_auth_url()
        if auth_url:
            st.link_button("🔐 Sign in with Google (@indianexpress)", url=auth_url, type="primary", use_container_width=True)
        else:
            with st.expander("🔐 Google SSO Login (Setup)", expanded=False):
                st.caption("Upload `client_secret.json` to enable `@indianexpress.com` Google Login:")
                up_oauth_cfg = st.file_uploader(
                    "Upload client_secret.json",
                    type=["json"],
                    key="sidebar_sso_client_secret_upload",
                    label_visibility="collapsed"
                )
                if up_oauth_cfg is not None:
                    try:
                        parsed_cfg = json.load(up_oauth_cfg)
                        st.session_state["oauth_client_config"] = parsed_cfg
                        st.success("✅ Configured!")
                        st.rerun()
                    except Exception as e_cfg:
                        st.error(f"❌ Invalid JSON: {str(e_cfg)}")

    st.divider()

    # Navigation Menu
    nav_selection = st.radio(
        "Navigation",
        options=[
            "Overall Performance",
            "🤖 AI Assistant",
            "Google Search",
            "Google Discover",
            "Google News",
            "Section-Wise Performance",
            "Data Upload & Integration",
            "Export & Download Center"
        ],
        key="nav_radio_select",
        label_visibility="collapsed"
    )
    if nav_selection != "🤖 AI Assistant":
        st.session_state["ai_return_page"] = nav_selection

    st.divider()

    def _reset_date_filter():
        st.session_state.pop("date_range_preset_select", None)
        st.session_state.pop("custom_start_applied", None)
        st.session_state.pop("custom_end_applied", None)
        st.session_state.pop("custom_start_date_input", None)
        st.session_state.pop("custom_end_date_input", None)
        st.session_state.pop("by_month_select", None)

    def _reset_compare_filter():
        st.session_state.pop("gsc_date_mode_seg", None)
        st.session_state.pop("gsc_compare_preset_select", None)
        st.session_state.pop("comp_custom_start_applied", None)
        st.session_state.pop("comp_custom_end_applied", None)
        st.session_state.pop("comp_custom_start", None)
        st.session_state.pop("comp_custom_end", None)

    def _reset_granularity_filter():
        st.session_state.pop("global_granularity_select", None)

    def _reset_channel_filter():
        st.session_state.pop("global_channel_select", None)

    def _reset_section_filter():
        st.session_state["sec_filter_selection"] = None

    def _reset_all_filters():
        _reset_compare_filter()
        _reset_date_filter()
        _reset_granularity_filter()
        _reset_channel_filter()
        _reset_section_filter()

    st.markdown("**⚙️ Global Filters**")

    raw_df = st.session_state["raw_data"]

    # 1. GSC Style Date Range & Compare Selector (Filter | Compare)
    min_date = raw_df["Date"].min().date()
    max_date = raw_df["Date"].max().date()

    date_mode_tab = st.segmented_control(
        "Date Mode",
        options=["📅 Filter", "🔄 Compare"],
        label_visibility="collapsed",
        key="gsc_date_mode_seg"
    ) or "📅 Filter"
    compare_enabled = (date_mode_tab == "🔄 Compare")

    date_preset = st.session_state.get("date_range_preset_select", "Last 28 Days")
    comp_start = None
    comp_end = None
    comp_mode = None

    def _sync_live_range(s_dt, e_dt):
        """Pulls exact Live GSC API data for custom dates when Google SSO is signed in."""
        active_tok = st.session_state.get("user_token")
        active_prof = st.session_state.get("user_profile") or {}
        if active_tok:
            with st.spinner("Refreshing live GSC data for selected range..."):
                exact_df, _ = fetch_full_exact_gsc_dataset(
                    site_url="https://indianexpress.com/",
                    access_token=active_tok,
                    start_date=s_dt.strftime("%Y-%m-%d"),
                    end_date=e_dt.strftime("%Y-%m-%d"),
                    channels=["Google Search", "Google Discover", "Google News"],
                    client_email=active_prof.get("email", "")
                )
                if exact_df is not None and not exact_df.empty:
                    new_range_df = clean_and_standardize_data(exact_df)
                    existing_df = st.session_state["raw_data"]
                    mask_outside = (existing_df["Date"].dt.date < s_dt) | (existing_df["Date"].dt.date > e_dt)
                    merged_df = pd.concat([existing_df[mask_outside], new_range_df], ignore_index=True)
                    st.session_state["raw_data"] = clean_and_standardize_data(merged_df)

    if not compare_enabled:
        date_preset = st.selectbox(
            "Date Range",
            options=[
                "Last 7 Days",
                "Last 28 Days",
                "Last 90 Days (3 Months)",
                "Last 6 Months (180 Days)",
                "Last 12 Months (1 Year)",
                "Full History (16 Months)",
                "By Month (Select Month)",
                "Custom Range"
            ],
            key="date_range_preset_select"
        )

        if date_preset == "Full History (16 Months)":
            start_filter, end_filter = min_date, max_date
        elif date_preset == "Last 12 Months (1 Year)":
            start_filter, end_filter = max(min_date, max_date - timedelta(days=365)), max_date
        elif date_preset == "Last 6 Months (180 Days)":
            start_filter, end_filter = max(min_date, max_date - timedelta(days=180)), max_date
        elif date_preset == "Last 90 Days (3 Months)":
            start_filter, end_filter = max(min_date, max_date - timedelta(days=89)), max_date
        elif date_preset == "Last 28 Days":
            start_filter, end_filter = max(min_date, max_date - timedelta(days=27)), max_date
        elif date_preset == "Last 7 Days":
            start_filter, end_filter = max(min_date, max_date - timedelta(days=6)), max_date
        elif date_preset == "By Month (Select Month)":
            import calendar
            month_periods = sorted(raw_df["Date"].dt.to_period("M").unique(), reverse=True)
            month_labels = [p.strftime("%B %Y") for p in month_periods]
            if st.session_state.get("by_month_select") not in month_labels:
                st.session_state["by_month_select"] = month_labels[0]
            selected_month_label = st.selectbox(
                "Select Month",
                options=month_labels,
                key="by_month_select"
            )
            sel_p = month_periods[month_labels.index(selected_month_label)]
            m_start = datetime(sel_p.year, sel_p.month, 1).date()
            last_day = calendar.monthrange(sel_p.year, sel_p.month)[1]
            m_end = datetime(sel_p.year, sel_p.month, last_day).date()
            start_filter = max(min_date, m_start)
            end_filter = min(max_date, m_end)
            st.caption(f"📅 `{start_filter.strftime('%d %b %Y')} – {end_filter.strftime('%d %b %Y')}` ({(end_filter - start_filter).days + 1}d)")
        else:  # Custom Range
            default_custom_start = max(min_date, max_date - timedelta(days=29))
            if "custom_start_applied" not in st.session_state:
                st.session_state["custom_start_applied"] = default_custom_start
            if "custom_end_applied" not in st.session_state:
                st.session_state["custom_end_applied"] = max_date

            with st.form("custom_date_range_form", border=True):
                st.caption("📅 Pick dates & click **Refresh Data**:")
                custom_s_input = st.date_input(
                    "Start Date",
                    value=st.session_state["custom_start_applied"],
                    min_value=datetime(2020, 1, 1).date(),
                    max_value=datetime(2035, 12, 31).date(),
                    format="YYYY-MM-DD",
                    key="custom_start_date_input"
                )
                custom_e_input = st.date_input(
                    "End Date",
                    value=st.session_state["custom_end_applied"],
                    min_value=datetime(2020, 1, 1).date(),
                    max_value=datetime(2035, 12, 31).date(),
                    format="YYYY-MM-DD",
                    key="custom_end_date_input"
                )
                apply_custom_btn = st.form_submit_button("🔄 Refresh Data", type="primary", use_container_width=True)

            if apply_custom_btn:
                if custom_s_input > custom_e_input:
                    st.error("Start Date cannot be after End Date.")
                else:
                    st.session_state["custom_start_applied"] = custom_s_input
                    st.session_state["custom_end_applied"] = custom_e_input
                    st.cache_data.clear()
                    _sync_live_range(custom_s_input, custom_e_input)
                    raw_df = st.session_state["raw_data"]
                    st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    st.session_state["refresh_flash_msg"] = f"Data refreshed for {custom_s_input.strftime('%d %b %Y')} – {custom_e_input.strftime('%d %b %Y')}"
                    st.rerun()

            start_filter = st.session_state["custom_start_applied"]
            end_filter = st.session_state["custom_end_applied"]
            applied_days = (end_filter - start_filter).days + 1
            st.caption(f"🗓️ `{start_filter.strftime('%d %b %Y')} → {end_filter.strftime('%d %b %Y')}` (**{applied_days}d**)")
            if start_filter.year != end_filter.year and applied_days > 180:
                st.warning(f"⚠️ Start year is **{start_filter.year}** ({applied_days}d). Use **By Month** for a single month.")

        if date_preset != "Last 28 Days":
            st.button(
                "✕ Remove Date Filter",
                key="sb_rm_date",
                on_click=_reset_date_filter,
                help="Reset date range back to default Last 28 Days",
                width="content"
            )

    else:  # Official GSC Compare Mode
        gsc_compare_options = [
            "Compare last 7 days to previous period",
            "Compare last 7 days year over year",
            "Compare last 28 days to previous period",
            "Compare last 28 days year over year",
            "Compare last 3 months to previous period",
            "Compare last 3 months year over year",
            "Compare last 6 months to previous period",
            "Custom Compare"
        ]
        comp_mode = st.selectbox(
            "Compare Date Range (GSC Presets)",
            options=gsc_compare_options,
            key="gsc_compare_preset_select"
        )

        if comp_mode == "Compare last 7 days to previous period":
            end_filter = max_date
            start_filter = max(min_date, end_filter - timedelta(days=6))
            comp_end = start_filter - timedelta(days=1)
            comp_start = comp_end - timedelta(days=6)
        elif comp_mode == "Compare last 7 days year over year":
            end_filter = max_date
            start_filter = max(min_date, end_filter - timedelta(days=6))
            comp_start = start_filter - timedelta(days=365)
            comp_end = end_filter - timedelta(days=365)
        elif comp_mode == "Compare last 28 days to previous period":
            end_filter = max_date
            start_filter = max(min_date, end_filter - timedelta(days=27))
            comp_end = start_filter - timedelta(days=1)
            comp_start = comp_end - timedelta(days=27)
        elif comp_mode == "Compare last 28 days year over year":
            end_filter = max_date
            start_filter = max(min_date, end_filter - timedelta(days=27))
            comp_start = start_filter - timedelta(days=365)
            comp_end = end_filter - timedelta(days=365)
        elif comp_mode == "Compare last 3 months to previous period":
            end_filter = max_date
            start_filter = max(min_date, end_filter - timedelta(days=89))
            comp_end = start_filter - timedelta(days=1)
            comp_start = comp_end - timedelta(days=89)
        elif comp_mode == "Compare last 3 months year over year":
            end_filter = max_date
            start_filter = max(min_date, end_filter - timedelta(days=89))
            comp_start = start_filter - timedelta(days=365)
            comp_end = end_filter - timedelta(days=365)
        elif comp_mode == "Compare last 6 months to previous period":
            end_filter = max_date
            start_filter = max(min_date, end_filter - timedelta(days=179))
            comp_end = start_filter - timedelta(days=1)
            comp_start = comp_end - timedelta(days=179)
        else:  # Custom Compare
            default_cur_s = max(min_date, max_date - timedelta(days=27))
            if "custom_start_applied" not in st.session_state:
                st.session_state["custom_start_applied"] = default_cur_s
            if "custom_end_applied" not in st.session_state:
                st.session_state["custom_end_applied"] = max_date
            if "comp_custom_start_applied" not in st.session_state:
                st.session_state["comp_custom_start_applied"] = default_cur_s - timedelta(days=28)
            if "comp_custom_end_applied" not in st.session_state:
                st.session_state["comp_custom_end_applied"] = default_cur_s - timedelta(days=1)

            with st.form("custom_comp_range_form", border=True):
                st.caption("🔵 **Period 1 (Current):**")
                cur_s_in = st.date_input("Start Date", value=st.session_state["custom_start_applied"], format="YYYY-MM-DD", key="custom_start_date_input")
                cur_e_in = st.date_input("End Date", value=st.session_state["custom_end_applied"], format="YYYY-MM-DD", key="custom_end_date_input")
                st.caption("⚪ **vs. Period 2 (Compare):**")
                cmp_s_in = st.date_input("Comp Start", value=st.session_state["comp_custom_start_applied"], format="YYYY-MM-DD", key="comp_custom_start")
                cmp_e_in = st.date_input("Comp End", value=st.session_state["comp_custom_end_applied"], format="YYYY-MM-DD", key="comp_custom_end")
                apply_cmp_btn = st.form_submit_button("🔄 Apply & Refresh", type="primary", use_container_width=True)

            if apply_cmp_btn:
                if cur_s_in > cur_e_in or cmp_s_in > cmp_e_in:
                    st.error("Start Date cannot be after End Date.")
                else:
                    st.session_state["custom_start_applied"] = cur_s_in
                    st.session_state["custom_end_applied"] = cur_e_in
                    st.session_state["comp_custom_start_applied"] = cmp_s_in
                    st.session_state["comp_custom_end_applied"] = cmp_e_in
                    st.cache_data.clear()
                    _sync_live_range(min(cur_s_in, cmp_s_in), max(cur_e_in, cmp_e_in))
                    raw_df = st.session_state["raw_data"]
                    st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    st.session_state["refresh_flash_msg"] = "Comparison date ranges applied!"
                    st.rerun()

            start_filter = st.session_state["custom_start_applied"]
            end_filter = st.session_state["custom_end_applied"]
            comp_start = st.session_state["comp_custom_start_applied"]
            comp_end = st.session_state["comp_custom_end_applied"]

        if comp_start and comp_end:
            st.caption(f"🔵 `{start_filter.strftime('%d %b %Y')} – {end_filter.strftime('%d %b %Y')}`")
            st.caption(f"⚪ `vs {comp_start.strftime('%d %b %Y')} – {comp_end.strftime('%d %b %Y')}`")
        st.button(
            "✕ Remove Compare",
            key="sb_rm_compare",
            on_click=_reset_compare_filter,
            help="Turn off comparison and return to Filter mode",
            width="content"
        )

    if start_filter > end_filter:
        st.error("Start Date cannot be after End Date.")
        start_filter = min_date

    # 2. Aggregation & Channel Filter (Compact Side-by-Side Row)
    all_channels = ["All Channels"] + sorted(list(raw_df["Channel"].unique()))
    f_col1, f_col2 = st.columns([1, 1.35])
    with f_col1:
        granularity = st.selectbox(
            "Aggregation",
            options=["Daily", "Weekly", "Monthly"],
            key="global_granularity_select",
            help="Aggregates performance trends by day, week, or month."
        )
    with f_col2:
        if st.session_state.get("global_channel_select") not in all_channels:
            st.session_state["global_channel_select"] = all_channels[0]
        channel_filter = st.selectbox(
            "Channel",
            options=all_channels,
            key="global_channel_select"
        )

    # 3. Website Section Filter (Compact Expander)
    data_sections = sorted(list(raw_df["Section"].dropna().unique())) if "Section" in raw_df.columns else []
    all_sections_list = []
    for s in STANDARD_SECTIONS:
        if s not in all_sections_list:
            all_sections_list.append(s)
    for s in data_sections:
        if s not in all_sections_list and s != "General":
            all_sections_list.append(s)
    for s in st.session_state["custom_sections"]:
        if s not in all_sections_list:
            all_sections_list.append(s)

    if "sec_filter_selection" not in st.session_state or st.session_state["sec_filter_selection"] is None:
        st.session_state["sec_filter_selection"] = list(all_sections_list)
    else:
        st.session_state["sec_filter_selection"] = [s for s in st.session_state["sec_filter_selection"] if s in all_sections_list]

    sel_sec_count = len(st.session_state["sec_filter_selection"]) or len(all_sections_list)
    with st.expander(f"🗂️ Sections ({sel_sec_count}/{len(all_sections_list)} Selected)", expanded=False):
        col_sec_btn1, col_sec_btn2 = st.columns(2)
        with col_sec_btn1:
            if st.button("Select All", use_container_width=True, key="btn_sel_all"):
                st.session_state["sec_filter_selection"] = list(all_sections_list)
                st.rerun()
        with col_sec_btn2:
            if st.button("Clear All", use_container_width=True, key="btn_clear_all"):
                st.session_state["sec_filter_selection"] = []
                st.rerun()

        selected_sections = st.multiselect(
            "Website Sections",
            options=all_sections_list,
            default=st.session_state["sec_filter_selection"],
            label_visibility="collapsed",
            help="Select one, several, or all website sections."
        )
        st.session_state["sec_filter_selection"] = selected_sections

        st.markdown("**➕ Add Custom Section**")
        new_sec_name = st.text_input(
            "Section Name",
            placeholder="e.g. Auto, Health, Podcasts",
            key="input_new_section"
        )
        url_kw = st.text_input(
            "URL Keyword (Optional)",
            placeholder="e.g. auto, podcast",
            help="If provided, URLs containing this keyword will automatically be assigned to this section.",
            key="input_url_keyword"
        )
        if st.button("➕ Add Section", type="primary", use_container_width=True, key="btn_confirm_add_sec"):
            clean_name = new_sec_name.strip().title()
            if not clean_name:
                st.error("Please enter a section name.")
            elif clean_name in all_sections_list:
                st.warning(f"Section '{clean_name}' already exists!")
            else:
                st.session_state["custom_sections"].append(clean_name)
                if "sec_filter_selection" in st.session_state and st.session_state["sec_filter_selection"] is not None:
                    st.session_state["sec_filter_selection"].append(clean_name)
                
                if url_kw.strip() and "Page" in st.session_state["raw_data"].columns:
                    kw_clean = url_kw.strip().lower()
                    mask = st.session_state["raw_data"]["Page"].astype(str).str.lower().str.contains(f"/{kw_clean}/", na=False)
                    if mask.any():
                        st.session_state["raw_data"].loc[mask, "Section"] = clean_name
                
                st.success(f"Section '{clean_name}' added!")
                st.rerun()

        if st.session_state["custom_sections"]:
            st.divider()
            st.caption("Remove Custom Section:")
            sec_to_del = st.selectbox("Select section to remove", options=st.session_state["custom_sections"], key="sel_sec_to_del")
            if st.button("🗑️ Remove", use_container_width=True, key="btn_del_sec"):
                st.session_state["custom_sections"].remove(sec_to_del)
                if "sec_filter_selection" in st.session_state and sec_to_del in st.session_state["sec_filter_selection"]:
                    st.session_state["sec_filter_selection"].remove(sec_to_del)
                st.rerun()

    if not selected_sections:
        selected_sections = all_sections_list

    has_active_filters = (
        compare_enabled
        or date_preset != "Last 28 Days"
        or granularity != "Daily"
        or channel_filter != "All Channels"
        or len(selected_sections) < len(all_sections_list)
    )
    if has_active_filters:
        st.button(
            "✕ Clear All Active Filters",
            key="sb_reset_all",
            on_click=_reset_all_filters,
            help="Reset Date Range, Compare, Channel, Aggregation, and Sections back to default",
            use_container_width=True
        )

    # Reset button
    if st.button("🔄 Reload 16-Month Dataset", use_container_width=True):
        st.cache_data.clear()
        if os.path.exists(sample_file_path):
            st.session_state["raw_data"] = _load_default_csv_cached(sample_file_path, current_file_sig)
            st.session_state["loaded_file_sig"] = current_file_sig
            st.session_state["data_source_name"] = "Live GSC API (https://indianexpress.com/)"
        else:
            st.session_state["raw_data"] = generate_sample_gsc_data(days=485)
            st.session_state["loaded_file_sig"] = "generated"
            st.session_state["data_source_name"] = "The Indian Express GSC Dataset (Full 16 Months)"
        st.session_state.pop("custom_start_applied", None)
        st.session_state.pop("custom_end_applied", None)
        st.session_state.pop("custom_start_date_input", None)
        st.session_state.pop("custom_end_date_input", None)
        st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        st.session_state["refresh_flash_msg"] = "Reloaded full 16-month live dataset!"
        st.rerun()


# ---------------------------------------------------------
# Apply Global Filters to Data
# ---------------------------------------------------------
filtered_df = raw_df[
    (raw_df["Date"].dt.date >= start_filter) &
    (raw_df["Date"].dt.date <= end_filter) &
    (raw_df["Section"].isin(selected_sections))
].copy()

if channel_filter != "All Channels":
    filtered_df = filtered_df[filtered_df["Channel"] == channel_filter]

compare_df = pd.DataFrame()
if compare_enabled and comp_start and comp_end:
    compare_df = raw_df[
        (raw_df["Date"].dt.date >= comp_start) &
        (raw_df["Date"].dt.date <= comp_end) &
        (raw_df["Section"].isin(selected_sections))
    ].copy()
    if channel_filter != "All Channels":
        compare_df = compare_df[compare_df["Channel"] == channel_filter]


# Precompute common analytics
overall_metrics = calculate_overall_metrics(filtered_df)
comp_metrics = calculate_overall_metrics(compare_df) if (compare_enabled and not compare_df.empty) else {}

if compare_enabled and not compare_df.empty:
    custom_comp = calculate_custom_comparison_metrics(overall_metrics, comp_metrics)
    comp_sub_label = f"vs {comp_start.strftime('%d %b')}–{comp_end.strftime('%d %b')}"
    period_comp = {
        "wow": custom_comp,
        "mom": custom_comp,
        "is_custom_compare": True,
        "comp_sub_label": comp_sub_label,
        "comp_range_str": f"{comp_start.strftime('%d %b %Y')} – {comp_end.strftime('%d %b %Y')}"
    }
else:
    period_comp = compute_period_comparisons(filtered_df)
    period_comp["is_custom_compare"] = False
    period_comp["comp_sub_label"] = "vs prev week"
    period_comp["comp_range_str"] = ""

sec_summary_df = analyze_sections_performance(filtered_df)
exec_summary = generate_executive_summary(filtered_df, period_comp, sec_summary_df)


# ---------------------------------------------------------
# Header Banner
# ---------------------------------------------------------
date_span_str = f"{start_filter.strftime('%d %b %Y')} – {end_filter.strftime('%d %b %Y')}"
if compare_enabled and comp_start and comp_end:
    comp_span_str = f" • Compare: <b>{comp_start.strftime('%d %b %Y')} – {comp_end.strftime('%d %b %Y')}</b>"
    rows_badge_str = f"🟢 Live Sync • {len(filtered_df):,} vs {len(compare_df):,} Rows"
else:
    comp_span_str = ""
    rows_badge_str = f"🟢 Live Sync • {len(filtered_df):,} Rows"

st.markdown(f"""
<div class="top-header-banner">
    <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap;">
        <div>
            <div class="top-header-title">Google Search Console Analytics Dashboard</div>
            <div class="top-header-subtitle">Enterprise SEO Intelligence • Active Period: <b>{date_span_str}</b>{comp_span_str} ({granularity}) • Channel: <b>{channel_filter}</b></div>
        </div>
        <div style="text-align: right; margin-top: 6px;">
            <span style="background: rgba(255,255,255,0.2); padding: 4px 12px; border-radius: 20px; font-size: 12px; font-weight: 600;">
                {rows_badge_str}
            </span>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)

# Removable Active Filter Chips Bar (Click ✕ to remove any applied filter)
active_filter_chips = []
if not compare_enabled and date_preset != "Last 28 Days":
    if date_preset in ("Custom Range", "By Month (Select Month)"):
        d_chip_lbl = f"📅 {start_filter.strftime('%d %b %Y')} – {end_filter.strftime('%d %b %Y')}  ✕"
    else:
        d_chip_lbl = f"📅 {date_preset}  ✕"
    active_filter_chips.append(("rm_chip_date", d_chip_lbl, _reset_date_filter, "Remove date range filter (reset to Last 28 Days)"))

if compare_enabled:
    if comp_start and comp_end:
        c_chip_lbl = f"🔄 Compare: {comp_start.strftime('%d %b')}–{comp_end.strftime('%d %b %Y')}  ✕"
    else:
        c_chip_lbl = "🔄 Compare Mode  ✕"
    active_filter_chips.append(("rm_chip_compare", c_chip_lbl, _reset_compare_filter, "Remove Compare mode"))

if channel_filter != "All Channels":
    active_filter_chips.append(("rm_chip_channel", f"📡 {channel_filter}  ✕", _reset_channel_filter, "Reset channel filter to All Channels"))

if granularity != "Daily":
    active_filter_chips.append(("rm_chip_granularity", f"⏱️ {granularity}  ✕", _reset_granularity_filter, "Reset aggregation to Daily"))

if len(selected_sections) < len(all_sections_list):
    sec_summary = ", ".join(selected_sections) if len(selected_sections) <= 2 else f"{len(selected_sections)}/{len(all_sections_list)} selected"
    active_filter_chips.append(("rm_chip_sections", f"🗂️ Sections: {sec_summary}  ✕", _reset_section_filter, "Reset sections back to All"))

def _execute_agent_turn(prompt_text: str):
    """Runs one AI Agent turn, updates chat history, and queues any dashboard tasks."""
    clean_p = (prompt_text or "").strip()
    if not clean_p:
        return
    agent_ctx_q = {
        "start_filter": start_filter,
        "end_filter": end_filter,
        "channel_filter": channel_filter,
        "granularity": granularity,
        "selected_sections": selected_sections,
        "all_sections": all_sections_list,
        "comp_sub_label": period_comp.get("comp_sub_label", ""),
    }
    res_q = run_agent_query(
        clean_p,
        raw_df=raw_df,
        filtered_df=filtered_df,
        compare_df=compare_df,
        context=agent_ctx_q,
        gemini_api_key=st.session_state.get("agent_gemini_key", "")
    )
    st.session_state["agent_chat_history"].append({"role": "user", "content": clean_p})
    st.session_state["agent_chat_history"].append({"role": "assistant", **res_q})
    st.session_state["agent_chat_history"] = st.session_state["agent_chat_history"][-30:]
    if res_q.get("actions"):
        st.session_state["_agent_pending_actions"] = res_q["actions"]
        st.rerun()


def _render_agent_message_item(msg_idx: int, msg: dict, scope_key: str, compact: bool = False):
    """Renders a single user or assistant chat message cleanly."""
    role = msg.get("role", "assistant")
    with st.chat_message(role):
        if role == "user":
            st.markdown(msg.get("content", ""))
        else:
            st.caption(f"⚙️ Engine: **{msg.get('engine', 'GSC Smart Agent')}**")
            st.markdown(msg.get("answer_md", ""))
            if msg.get("chart_fig") is not None:
                st.plotly_chart(msg["chart_fig"], use_container_width=True, key=f"ai_hist_chart_{scope_key}_{msg_idx}")
            if msg.get("table_df") is not None and not msg["table_df"].empty:
                df_show = msg["table_df"].head(6) if compact else msg["table_df"]
                st.dataframe(df_show, use_container_width=True, height=180 if compact else 260)
            if msg.get("download_bytes"):
                st.download_button(
                    label=f"📥 Download {msg['download_name']}",
                    data=msg["download_bytes"],
                    file_name=msg["download_name"],
                    mime=msg["download_mime"],
                    key=f"ai_hist_dl_{scope_key}_{msg_idx}",
                    type="primary",
                    use_container_width=compact
                )


if active_filter_chips:
    with st.container(horizontal=True, horizontal_alignment="left", vertical_alignment="center", gap="small"):
        st.markdown(
            '<span style="font-size:12px;font-weight:700;color:#64748B;text-transform:uppercase;letter-spacing:0.4px;margin-right:4px;">Active Filters:</span>',
            unsafe_allow_html=True,
            width="content"
        )
        for chip_key, chip_label, chip_cb, chip_help in active_filter_chips:
            st.button(chip_label, key=chip_key, on_click=chip_cb, help=chip_help, width="content")
        if len(active_filter_chips) >= 2:
            st.button("✖ Clear All", key="rm_chip_all", on_click=_reset_all_filters, help="Clear all active filters", width="content")


# =========================================================
# 1. OVERALL PERFORMANCE (MAIN DASHBOARD)
# =========================================================
if nav_selection == "Overall Performance":
    st.subheader("Executive Performance Overview")
    
    # 4 Main High-Level Metric Cards
    wow = period_comp.get("wow", {})
    mom = period_comp.get("mom", {})
    sub_label = period_comp.get("comp_sub_label", "vs prev week")

    render_kpi_summary_row(
        metrics=overall_metrics,
        comp_dict=wow,
        sub_label=sub_label,
        prefix="",
        card_type="default",
        include_position=True
    )

    st.write("")

    # Channel-Specific Performance Cards (Search, Discover, News)
    st.markdown("#### Channel Performance Breakdown")
    ch_col1, ch_col2, ch_col3 = st.columns(3)

    search_slice = filtered_df[filtered_df["Channel"] == "Google Search"]
    disc_slice = filtered_df[filtered_df["Channel"] == "Google Discover"]
    news_slice = filtered_df[filtered_df["Channel"] == "Google News"]

    m_search = calculate_overall_metrics(search_slice)
    m_disc = calculate_overall_metrics(disc_slice)
    m_news = calculate_overall_metrics(news_slice)

    # Compute comparison badges if comparison is enabled
    s_badge = ""
    d_badge = ""
    n_badge = ""
    if compare_enabled and not compare_df.empty:
        c_s_slice = compare_df[compare_df["Channel"] == "Google Search"]
        c_d_slice = compare_df[compare_df["Channel"] == "Google Discover"]
        c_n_slice = compare_df[compare_df["Channel"] == "Google News"]
        cm_search = calculate_overall_metrics(c_s_slice)
        cm_disc = calculate_overall_metrics(c_d_slice)
        cm_news = calculate_overall_metrics(c_n_slice)

        s_pct = round(((m_search["clicks"] - cm_search["clicks"]) / cm_search["clicks"] * 100), 1) if cm_search["clicks"] > 0 else 0.0
        d_pct = round(((m_disc["clicks"] - cm_disc["clicks"]) / cm_disc["clicks"] * 100), 1) if cm_disc["clicks"] > 0 else 0.0
        n_pct = round(((m_news["clicks"] - cm_news["clicks"]) / cm_news["clicks"] * 100), 1) if cm_news["clicks"] > 0 else 0.0

        s_cls = "kpi-badge-positive" if s_pct >= 0 else "kpi-badge-negative"
        d_cls = "kpi-badge-positive" if d_pct >= 0 else "kpi-badge-negative"
        n_cls = "kpi-badge-positive" if n_pct >= 0 else "kpi-badge-negative"

        s_badge = f' <span class="{s_cls}" style="font-size:11px;">{"▲" if s_pct>=0 else "▼"} {abs(s_pct):.1f}%</span>'
        d_badge = f' <span class="{d_cls}" style="font-size:11px;">{"▲" if d_pct>=0 else "▼"} {abs(d_pct):.1f}%</span>'
        n_badge = f' <span class="{n_cls}" style="font-size:11px;">{"▲" if n_pct>=0 else "▼"} {abs(n_pct):.1f}%</span>'

    with ch_col1:
        search_pos_str = f"• Avg Pos: <b>{m_search['avg_position']:.1f}</b>" if m_search['avg_position'] else ""
        s_clicks_html = m_hover_html(m_search["clicks"], " clicks")
        s_impr_html = m_hover_html(m_search["impressions"], " impr")
        st.markdown(f'<div class="kpi-card kpi-search"><div style="display: flex; justify-content: space-between; align-items: center;"><span class="kpi-label" style="color: #1A73E8;">🔍 Google Search</span><span class="alert-pill" style="background: #E8F0FE; color: #1A73E8;">Core Organic{s_badge}</span></div><div class="kpi-value">{s_clicks_html} <span style="font-size: 14px; font-weight: normal; color: #64748B;">clicks</span></div><div class="kpi-sub"><span>{s_impr_html} impr • CTR: <b>{m_search["ctr"]:.2f}%</b> {search_pos_str}</span></div></div>', unsafe_allow_html=True)

    with ch_col2:
        d_clicks_html = m_hover_html(m_disc["clicks"], " clicks")
        d_impr_html = m_hover_html(m_disc["impressions"], " impr")
        st.markdown(f'<div class="kpi-card kpi-discover"><div style="display: flex; justify-content: space-between; align-items: center;"><span class="kpi-label" style="color: #FF7043;">🧭 Google Discover</span><span class="alert-pill" style="background: #FFF3E0; color: #E65100;">Feed & Visual{d_badge}</span></div><div class="kpi-value">{d_clicks_html} <span style="font-size: 14px; font-weight: normal; color: #64748B;">clicks</span></div><div class="kpi-sub"><span>{d_impr_html} impr • CTR: <b>{m_disc["ctr"]:.2f}%</b> (No Pos)</span></div></div>', unsafe_allow_html=True)

    with ch_col3:
        n_clicks_html = m_hover_html(m_news["clicks"], " clicks")
        n_impr_html = m_hover_html(m_news["impressions"], " impr")
        st.markdown(f'<div class="kpi-card kpi-news"><div style="display: flex; justify-content: space-between; align-items: center;"><span class="kpi-label" style="color: #0F9D58;">📰 Google News</span><span class="alert-pill" style="background: #E6F4EA; color: #137333;">Top Stories{n_badge}</span></div><div class="kpi-value">{n_clicks_html} <span style="font-size: 14px; font-weight: normal; color: #64748B;">clicks</span></div><div class="kpi-sub"><span>{n_impr_html} impr • CTR: <b>{m_news["ctr"]:.2f}%</b> (No Pos)</span></div></div>', unsafe_allow_html=True)

    st.write("")

    # Visual Trends & Share Split
    t_col1, t_col2 = st.columns([2.3, 1.2])
    with t_col1:
        if compare_enabled and not compare_df.empty:
            aligned_overall = align_periods_for_comparison(filtered_df, compare_df, granularity=granularity)
            oc1, oc2, oc3 = st.columns([1.8, 1.1, 0.8])
            with oc1:
                o_metrics = st.pills(
                    "Metrics",
                    options=["🟦 Clicks", "🟪 Impressions", "🟩 CTR", "🟧 Position"],
                    selection_mode="multi",
                    default=["🟦 Clicks", "🟪 Impressions"],
                    label_visibility="collapsed",
                    key="overall_comp_metric_pills"
                ) or ["🟦 Clicks"]
            with oc2:
                o_mode = st.segmented_control(
                    "View",
                    options=["Period Compare", "Channel View"],
                    default="Period Compare",
                    label_visibility="collapsed",
                    key="overall_comp_view_seg"
                ) or "Period Compare"
            with oc3:
                st.session_state.setdefault("overall_comp_chart_type_seg", st.session_state.get("agent_default_chart_type", "📈 Line"))
                o_chart_type = st.segmented_control(
                    "Chart Type",
                    options=["📈 Line", "📊 Bar"],
                    label_visibility="collapsed",
                    key="overall_comp_chart_type_seg"
                ) or "📈 Line"
            if o_mode == "Channel View":
                m_ch = "Impressions" if any("Impr" in x for x in o_metrics) and not any("Click" in x for x in o_metrics) else "Clicks"
                fig_trend = create_channels_trend_chart(filtered_df, granularity=granularity, metric=m_ch, chart_type=o_chart_type)
            else:
                fig_trend = create_advanced_gsc_visualizer_chart(
                    agg_df=aggregate_by_period(filtered_df, granularity=granularity),
                    selected_metrics=[m.split(" ", 1)[-1] for m in o_metrics],
                    aligned_df=aligned_overall,
                    channel="Google Search",
                    title=f"Overall Performance Comparison ({sub_label})",
                    chart_type=o_chart_type,
                    primary_label="Current",
                    comp_label="Compare",
                    height=380
                )
            st.plotly_chart(fig_trend, use_container_width=True)
        else:
            oc_n1, oc_n2 = st.columns([2.2, 0.9])
            with oc_n1:
                trend_metric = st.segmented_control(
                    "Trend Metric",
                    options=["Clicks", "Impressions", "Compare (Clicks vs Impressions)"],
                    default="Clicks",
                    label_visibility="collapsed",
                    key="overall_trend_metric_seg"
                ) or "Clicks"
            with oc_n2:
                st.session_state.setdefault("overall_norm_chart_type_seg", st.session_state.get("agent_default_chart_type", "📈 Line"))
                o_chart_type = st.segmented_control(
                    "Chart Type",
                    options=["📈 Line", "📊 Bar"],
                    label_visibility="collapsed",
                    key="overall_norm_chart_type_seg"
                ) or "📈 Line"
            fig_trend = create_channels_trend_chart(filtered_df, granularity=granularity, metric=trend_metric, chart_type=o_chart_type)
            st.plotly_chart(fig_trend, use_container_width=True)

    with t_col2:
        metric_pie_choice = st.segmented_control(
            "Channel Share",
            options=["Clicks", "Impressions"],
            default="Clicks",
            label_visibility="collapsed",
            key="share_metric_seg"
        ) or "Clicks"
        fig_donut = create_channel_share_donut(filtered_df, metric=metric_pie_choice)
        st.plotly_chart(fig_donut, use_container_width=True)

    # Date-Wise Performance Table
    st.subheader(f"📅 Date-Wise Performance Breakdown ({granularity})")

    if compare_enabled and not compare_df.empty:
        date_tab0, date_tab1, date_tab2 = st.tabs([
            f"🔄 Date Range Comparison ({sub_label})",
            "📊 Summary by Date / Period",
            "🌐 Detailed by Date & Channel"
        ])
    else:
        date_tab0 = None
        date_tab1, date_tab2 = st.tabs([
            "📊 Summary by Date / Period",
            "🌐 Detailed by Date & Channel"
        ])

    if date_tab0 is not None:
        with date_tab0:
            aligned_dt = align_periods_for_comparison(filtered_df, compare_df, granularity=granularity)
            disp_comp_dt = aligned_dt[[
                "Index", "Current_Period", "Previous_Period",
                "Clicks_Current", "Clicks_Previous", "Clicks_Diff_Pct",
                "Impressions_Current", "Impressions_Previous", "Impressions_Diff_Pct",
                "CTR_Current", "CTR_Previous"
            ]].copy()
            disp_comp_dt = disp_comp_dt.rename(columns={
                "Current_Period": "Current Date",
                "Previous_Period": "Comparison Date",
                "Clicks_Current": "Current Clicks",
                "Clicks_Previous": "Previous Clicks",
                "Clicks_Diff_Pct": "Clicks Diff (%)",
                "Impressions_Current": "Current Impr",
                "Impressions_Previous": "Previous Impr",
                "Impressions_Diff_Pct": "Impr Diff (%)",
                "CTR_Current": "Current CTR (%)",
                "CTR_Previous": "Previous CTR (%)"
            })
            st.dataframe(
                disp_comp_dt.style.format({
                    "Current Clicks": "{:,.0f}",
                    "Previous Clicks": "{:,.0f}",
                    "Clicks Diff (%)": "{:+.1f}%",
                    "Current Impr": "{:,.0f}",
                    "Previous Impr": "{:,.0f}",
                    "Impr Diff (%)": "{:+.1f}%",
                    "Current CTR (%)": "{:.2f}%",
                    "Previous CTR (%)": "{:.2f}%"
                }),
                height=320,
                use_container_width=True
            )
            cd_c1, cd_c2 = st.columns(2)
            with cd_c1:
                excel_bytes_comp = get_cached_single_excel(f"comp_{len(disp_comp_dt)}_{granularity}", disp_comp_dt, sheet_name="Date Comparison")
                st.download_button(
                    label="📥 Download Date Comparison Table in Excel (.xlsx)",
                    data=excel_bytes_comp,
                    file_name=f"Date_Range_Comparison_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            with cd_c2:
                csv_str_comp = export_dataframe_to_csv(disp_comp_dt)
                st.download_button(
                    label="📥 Download Date Comparison Table in CSV",
                    data=csv_str_comp,
                    file_name=f"Date_Range_Comparison_{datetime.now().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                    use_container_width=True
                )

    with date_tab1:
        agg_daily = aggregate_by_period(filtered_df, granularity=granularity)
        
        # Channel-specific clicks pivot
        ch_pivot = filtered_df.pivot_table(
            index="Date" if granularity == "Daily" else pd.Grouper(key="Date", freq="W-SUN" if granularity == "Weekly" else "MS"),
            columns="Channel",
            values="Clicks",
            aggfunc="sum",
            fill_value=0
        ).reset_index()

        if granularity == "Weekly":
            ch_pivot["Period"] = ch_pivot["Date"].dt.to_period("W-SUN").apply(lambda r: r.start_time.strftime("%Y-%m-%d"))
        elif granularity == "Monthly":
            ch_pivot["Period"] = ch_pivot["Date"].dt.strftime("%Y-%m")
        else:
            ch_pivot["Period"] = ch_pivot["Date"].dt.strftime("%Y-%m-%d")

        summary_table = pd.merge(
            agg_daily[["Period", "Clicks", "Impressions", "CTR", "Average Position"]],
            ch_pivot.drop(columns=["Date"], errors="ignore"),
            on="Period",
            how="left"
        )

        rename_map = {}
        for ch in ["Google Search", "Google Discover", "Google News"]:
            if ch in summary_table.columns:
                rename_map[ch] = f"{ch} Clicks"
        summary_table = summary_table.rename(columns=rename_map)
        summary_table = summary_table.sort_values(by="Period", ascending=False).reset_index(drop=True)

        format_dict = {
            "Clicks": "{:,.0f}",
            "Impressions": "{:,.0f}",
            "CTR": "{:.2f}%",
            "Average Position": "{:.1f}"
        }
        for ch_col in ["Google Search Clicks", "Google Discover Clicks", "Google News Clicks"]:
            if ch_col in summary_table.columns:
                format_dict[ch_col] = "{:,.0f}"

        st.dataframe(
            summary_table.style.format(format_dict, na_rep="-"),
            height=320,
            use_container_width=True
        )

        dt_c1, dt_c2 = st.columns(2)
        with dt_c1:
            excel_bytes_dt = get_cached_single_excel(f"dt_{len(summary_table)}_{granularity}", summary_table, sheet_name="Date-Wise Summary")
            st.download_button(
                label="📥 Download Date-Wise Table in Excel (.xlsx)",
                data=excel_bytes_dt,
                file_name=f"Date_Wise_Performance_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with dt_c2:
            csv_str_dt = export_dataframe_to_csv(summary_table)
            st.download_button(
                label="📥 Download Date-Wise Table in CSV",
                data=csv_str_dt,
                file_name=f"Date_Wise_Performance_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )

    with date_tab2:
        if granularity == "Weekly":
            grouped_ch = filtered_df.groupby([pd.Grouper(key="Date", freq="W-SUN"), "Channel"]).agg(
                Clicks=("Clicks", "sum"),
                Impressions=("Impressions", "sum")
            ).reset_index()
            grouped_ch["Period"] = grouped_ch["Date"].dt.to_period("W-SUN").apply(lambda r: r.start_time.strftime("%Y-%m-%d"))
        elif granularity == "Monthly":
            grouped_ch = filtered_df.groupby([pd.Grouper(key="Date", freq="MS"), "Channel"]).agg(
                Clicks=("Clicks", "sum"),
                Impressions=("Impressions", "sum")
            ).reset_index()
            grouped_ch["Period"] = grouped_ch["Date"].dt.strftime("%b %Y")
        else:
            grouped_ch = filtered_df.groupby([pd.Grouper(key="Date", freq="D"), "Channel"]).agg(
                Clicks=("Clicks", "sum"),
                Impressions=("Impressions", "sum")
            ).reset_index()
            grouped_ch["Period"] = grouped_ch["Date"].dt.strftime("%Y-%m-%d")

        grouped_ch["CTR (%)"] = round((grouped_ch["Clicks"] / grouped_ch["Impressions"] * 100), 2)
        grouped_ch = grouped_ch.sort_values(by=["Date", "Channel"], ascending=[False, True]).reset_index(drop=True)
        display_ch = grouped_ch[["Period", "Channel", "Clicks", "Impressions", "CTR (%)"]]

        st.dataframe(
            display_ch.style.format({
                "Clicks": "{:,.0f}",
                "Impressions": "{:,.0f}",
                "CTR (%)": "{:.2f}%"
            }),
            height=320,
            use_container_width=True
        )

    st.write("")

    # Executive Summary Card
    with st.container(border=True):
        st.markdown("#### 📋 Executive SEO Management Brief")
        st.markdown(f"**{exec_summary['headline']}**")
        for bullet in exec_summary["bullets"]:
            st.markdown(f"- {bullet}")

        st.markdown("##### Strategic Action Recommendations")
        for rec in exec_summary["recommendations"]:
            st.markdown(f"1. {rec}")

    # Traffic Anomalies & Alerts
    drops_df, spikes_df = detect_traffic_anomalies(filtered_df)
    if not drops_df.empty or not spikes_df.empty:
        st.subheader("🚨 Traffic Anomaly & Volatility Alerts")
        a1, a2 = st.columns(2)
        with a1:
            if not drops_df.empty:
                st.warning(f"**Traffic Drops Detected:** {len(drops_df)} date(s) had sudden declines (>18% below 7-day average):")
                drops_display = drops_df[["Date", "Clicks", "Rolling_Avg", "Pct_Diff"]].copy()
                drops_display["Date"] = drops_display["Date"].dt.strftime("%Y-%m-%d")
                drops_display = drops_display.rename(columns={"Rolling_Avg": "7D Avg", "Pct_Diff": "Decline (%)"})
                st.dataframe(drops_display.head(5), hide_index=True, use_container_width=True)
            else:
                st.success("✅ No severe traffic drops detected in the current window.")
        with a2:
            if not spikes_df.empty:
                st.info(f"**Traffic Spikes Detected:** {len(spikes_df)} date(s) had viral surges (>22% above 7-day average):")
                spikes_display = spikes_df[["Date", "Clicks", "Rolling_Avg", "Pct_Diff"]].copy()
                spikes_display["Date"] = spikes_display["Date"].dt.strftime("%Y-%m-%d")
                spikes_display = spikes_display.rename(columns={"Rolling_Avg": "7D Avg", "Pct_Diff": "Surge (%)"})
                st.dataframe(spikes_display.head(5), hide_index=True, use_container_width=True)
            else:
                st.info("ℹ️ Traffic momentum is steady without extreme volatility spikes.")


# =========================================================
# 2. GOOGLE SEARCH PERFORMANCE
# =========================================================
elif nav_selection == "Google Search":
    st.subheader("🔍 Google Search Performance Analysis")
    
    search_data = filtered_df[filtered_df["Channel"] == "Google Search"].copy()
    
    if search_data.empty:
        st.warning("No Google Search data found for the selected date range and sections.")
    else:
        m_s = calculate_overall_metrics(search_data)
        comp_s = compute_period_comparisons(search_data)
        wow_s = comp_s.get("wow", {})

        if compare_enabled and not compare_df.empty:
            search_comp = compare_df[compare_df["Channel"] == "Google Search"].copy()
            cm_s = calculate_overall_metrics(search_comp)
            s_comp_dict = calculate_custom_comparison_metrics(m_s, cm_s)
            s_sub_label = period_comp.get("comp_sub_label", "vs compare")
        else:
            search_comp = pd.DataFrame()
            s_comp_dict = wow_s
            s_sub_label = "vs prev week"

        render_kpi_summary_row(
            metrics=m_s,
            comp_dict=s_comp_dict,
            sub_label=s_sub_label,
            prefix="Search",
            card_type="search",
            include_position=True
        )

        st.write("")

        selected_g, agg_search, s_aligned = render_gsc_visualizer_section(
            primary_df=search_data,
            comp_df=search_comp,
            compare_enabled=compare_enabled,
            default_granularity=granularity,
            channel="Google Search",
            title_prefix="Google Search",
            has_position=True,
            key_prefix="search_viz",
            height=450
        )

        # Top Performing Dates & Data Table
        col_tab1, col_tab2 = st.columns([1.5, 2.5])
        with col_tab1:
            st.markdown("##### 🏆 Top Performing Search Dates")
            top_c, _ = get_top_performing_dates(search_data, top_n=5)
            if not top_c.empty:
                top_c_disp = top_c.copy()
                top_c_disp["Date"] = top_c_disp["Date"].dt.strftime("%Y-%m-%d")
                top_c_disp["Clicks"] = top_c_disp["Clicks"].apply(lambda x: f"{x:,}")
                top_c_disp["Impressions"] = top_c_disp["Impressions"].apply(lambda x: f"{x:,}")
                top_c_disp["CTR (%)"] = top_c_disp["CTR (%)"].apply(lambda x: f"{x:.2f}%")
                st.dataframe(top_c_disp, hide_index=True, use_container_width=True)

        with col_tab2:
            if compare_enabled and not search_comp.empty:
                s_tab_comp, s_tab_hist = st.tabs(["🔄 Search Date Comparison", "📄 Historical Performance Table"])
                with s_tab_comp:
                    s_disp_comp = s_aligned[[
                        "Index", "Current_Period", "Previous_Period",
                        "Clicks_Current", "Clicks_Previous", "Clicks_Diff_Pct",
                        "Impressions_Current", "Impressions_Previous", "Impressions_Diff_Pct",
                        "CTR_Current", "CTR_Previous"
                    ]].copy().rename(columns={
                        "Current_Period": "Current Date",
                        "Previous_Period": "Compare Date",
                        "Clicks_Current": "Current Clicks",
                        "Clicks_Previous": "Compare Clicks",
                        "Clicks_Diff_Pct": "Clicks Diff (%)",
                        "Impressions_Current": "Current Impr",
                        "Impressions_Previous": "Compare Impr",
                        "Impressions_Diff_Pct": "Impr Diff (%)",
                        "CTR_Current": "Current CTR (%)",
                        "CTR_Previous": "Compare CTR (%)"
                    })
                    st.dataframe(
                        s_disp_comp.style.format({
                            "Current Clicks": "{:,.0f}",
                            "Compare Clicks": "{:,.0f}",
                            "Clicks Diff (%)": "{:+.1f}%",
                            "Current Impr": "{:,.0f}",
                            "Compare Impr": "{:,.0f}",
                            "Impr Diff (%)": "{:+.1f}%",
                            "Current CTR (%)": "{:.2f}%",
                            "Compare CTR (%)": "{:.2f}%"
                        }),
                        height=260,
                        use_container_width=True
                    )
                with s_tab_hist:
                    display_table = agg_search.sort_values(by="Period", ascending=False).reset_index(drop=True)
                    st.dataframe(
                        display_table[["Period", "Clicks", "Impressions", "CTR", "Average Position"]].style.format({
                            "Clicks": "{:,.0f}",
                            "Impressions": "{:,.0f}",
                            "CTR": "{:.2f}%",
                            "Average Position": "{:.1f}"
                        }),
                        height=260,
                        hide_index=True,
                        use_container_width=True
                    )
            else:
                st.markdown("##### 📄 Search Historical Performance Table")
                display_table = agg_search.sort_values(by="Period", ascending=False).reset_index(drop=True)
                st.dataframe(
                    display_table[["Period", "Clicks", "Impressions", "CTR", "Average Position"]].style.format({
                        "Clicks": "{:,.0f}",
                        "Impressions": "{:,.0f}",
                        "CTR": "{:.2f}%",
                        "Average Position": "{:.1f}"
                    }),
                    height=260,
                    hide_index=True,
                    use_container_width=True
                )

        # Download Buttons for Search Report
        st.write("")
        d_col1, d_col2 = st.columns(2)
        with d_col1:
            excel_bytes = get_cached_single_excel(f"{start_filter}_{end_filter}_{len(agg_search)}_{selected_g}", agg_search, sheet_name="Google Search Report")
            st.download_button(
                label="📥 Download Search Report in Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"GSC_Search_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with d_col2:
            csv_str = export_dataframe_to_csv(agg_search)
            st.download_button(
                label="📥 Download Search Report in CSV",
                data=csv_str,
                file_name=f"GSC_Search_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )


# =========================================================
# 3. GOOGLE DISCOVER PERFORMANCE
# =========================================================
elif nav_selection == "Google Discover":
    st.subheader("🧭 Google Discover Performance Analysis")
    
    disc_data = filtered_df[filtered_df["Channel"] == "Google Discover"].copy()

    if disc_data.empty:
        st.warning("No Google Discover data found for the selected date range and sections.")
    else:
        m_d = calculate_overall_metrics(disc_data)
        comp_d = compute_period_comparisons(disc_data)
        wow_d = comp_d.get("wow", {})

        if compare_enabled and not compare_df.empty:
            disc_comp = compare_df[compare_df["Channel"] == "Google Discover"].copy()
            cm_d = calculate_overall_metrics(disc_comp)
            d_comp_dict = calculate_custom_comparison_metrics(m_d, cm_d)
            d_sub_label = period_comp.get("comp_sub_label", "vs compare")
        else:
            disc_comp = pd.DataFrame()
            d_comp_dict = wow_d
            d_sub_label = "vs prev week"

        render_kpi_summary_row(
            metrics=m_d,
            comp_dict=d_comp_dict,
            sub_label=d_sub_label,
            prefix="Discover",
            card_type="discover",
            include_position=False
        )

        st.info("💡 **GSC Note on Discover:** Google Search Console does not report Average Position for Google Discover because content is surfaced algorithmically based on user interests rather than query rankings.")

        selected_dg, agg_disc, d_aligned_table = render_gsc_visualizer_section(
            primary_df=disc_data,
            comp_df=disc_comp,
            compare_enabled=compare_enabled,
            default_granularity=granularity,
            channel="Google Discover",
            title_prefix="Google Discover",
            has_position=False,
            key_prefix="disc_viz",
            height=430
        )

        # 1. Section-wise Discover Contribution (Always Visible)
        st.markdown("##### 🌟 Top Discover Content Categories")
        disc_sec = disc_data.groupby("Section").agg(
            Clicks=("Clicks", "sum"),
            Impressions=("Impressions", "sum")
        ).reset_index()
        disc_sec["CTR (%)"] = np.where(
            disc_sec["Impressions"] > 0,
            np.round((disc_sec["Clicks"] / disc_sec["Impressions"]) * 100, 2),
            0.0
        )
        disc_sec = disc_sec.sort_values(by="Clicks", ascending=False).reset_index(drop=True)

        st.dataframe(
            disc_sec.style.format({
                "Clicks": "{:,.0f}",
                "Impressions": "{:,.0f}",
                "CTR (%)": "{:.2f}%"
            }),
            use_container_width=True
        )

        st.write("")

        # 2. Top Performing Dates & Date-Wise Performance Table (Just like Google Search)
        d_col_tab1, d_col_tab2 = st.columns([1.5, 2.5])
        with d_col_tab1:
            st.markdown("##### 🏆 Top Performing Discover Dates")
            top_dc, _ = get_top_performing_dates(disc_data, top_n=5)
            if not top_dc.empty:
                top_dc_disp = top_dc.copy()
                top_dc_disp["Date"] = top_dc_disp["Date"].dt.strftime("%Y-%m-%d")
                top_dc_disp["Clicks"] = top_dc_disp["Clicks"].apply(lambda x: f"{x:,}")
                top_dc_disp["Impressions"] = top_dc_disp["Impressions"].apply(lambda x: f"{x:,}")
                top_dc_disp["CTR (%)"] = top_dc_disp["CTR (%)"].apply(lambda x: f"{x:.2f}%")
                st.dataframe(top_dc_disp, hide_index=True, use_container_width=True)

        with d_col_tab2:
            if compare_enabled and d_aligned_table is not None and not d_aligned_table.empty:
                d_tab_comp, d_tab_hist = st.tabs([
                    f"🔄 Discover Date Comparison ({d_sub_label})",
                    "📄 Discover Historical Performance Table"
                ])
                with d_tab_comp:
                    d_disp_comp = d_aligned_table[[
                        "Index", "Current_Period", "Previous_Period",
                        "Clicks_Current", "Clicks_Previous", "Clicks_Diff_Pct",
                        "Impressions_Current", "Impressions_Previous", "Impressions_Diff_Pct",
                        "CTR_Current", "CTR_Previous"
                    ]].copy().rename(columns={
                        "Current_Period": "Current Date",
                        "Previous_Period": "Compare Date",
                        "Clicks_Current": "Current Clicks",
                        "Clicks_Previous": "Compare Clicks",
                        "Clicks_Diff_Pct": "Clicks Diff (%)",
                        "Impressions_Current": "Current Impr",
                        "Impressions_Previous": "Compare Impr",
                        "Impressions_Diff_Pct": "Impr Diff (%)",
                        "CTR_Current": "Current CTR (%)",
                        "CTR_Previous": "Compare CTR (%)"
                    })
                    st.dataframe(
                        d_disp_comp.style.format({
                            "Current Clicks": "{:,.0f}",
                            "Compare Clicks": "{:,.0f}",
                            "Clicks Diff (%)": "{:+.1f}%",
                            "Current Impr": "{:,.0f}",
                            "Compare Impr": "{:,.0f}",
                            "Impr Diff (%)": "{:+.1f}%",
                            "Current CTR (%)": "{:.2f}%",
                            "Compare CTR (%)": "{:.2f}%"
                        }),
                        height=260,
                        use_container_width=True
                    )
                    cd_c1, cd_c2 = st.columns(2)
                    with cd_c1:
                        d_excel_bytes_comp = get_cached_single_excel(f"disc_comp_{len(d_disp_comp)}_{selected_dg}", d_disp_comp, sheet_name="Discover Date Comparison")
                        st.download_button(
                            label="📥 Download Comparison (.xlsx)",
                            data=d_excel_bytes_comp,
                            file_name=f"Discover_Date_Comparison_{datetime.now().strftime('%Y%m%d')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True
                        )
                    with cd_c2:
                        d_csv_str_comp = export_dataframe_to_csv(d_disp_comp)
                        st.download_button(
                            label="📥 Download Comparison (CSV)",
                            data=d_csv_str_comp,
                            file_name=f"Discover_Date_Comparison_{datetime.now().strftime('%Y%m%d')}.csv",
                            mime="text/csv",
                            use_container_width=True
                        )
                with d_tab_hist:
                    agg_disc_disp = agg_disc.sort_values(by="Period", ascending=False).reset_index(drop=True)
                    st.dataframe(
                        agg_disc_disp[["Period", "Clicks", "Impressions", "CTR"]].style.format({
                            "Clicks": "{:,.0f}",
                            "Impressions": "{:,.0f}",
                            "CTR": "{:.2f}%"
                        }),
                        height=260,
                        hide_index=True,
                        use_container_width=True
                    )
            else:
                st.markdown("##### 📄 Discover Historical Performance Table")
                agg_disc_disp = agg_disc.sort_values(by="Period", ascending=False).reset_index(drop=True)
                st.dataframe(
                    agg_disc_disp[["Period", "Clicks", "Impressions", "CTR"]].style.format({
                        "Clicks": "{:,.0f}",
                        "Impressions": "{:,.0f}",
                        "CTR": "{:.2f}%"
                    }),
                    height=260,
                    hide_index=True,
                    use_container_width=True
                )

        st.write("")
        d_col1, d_col2 = st.columns(2)
        with d_col1:
            excel_bytes = get_cached_single_excel(f"{start_filter}_{end_filter}_{len(agg_disc)}_{selected_dg}", agg_disc, sheet_name="Google Discover Report")
            st.download_button(
                label="📥 Download Discover Report in Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"GSC_Discover_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with d_col2:
            csv_str = export_dataframe_to_csv(agg_disc)
            st.download_button(
                label="📥 Download Discover Report in CSV",
                data=csv_str,
                file_name=f"GSC_Discover_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )


# =========================================================
# 4. GOOGLE NEWS PERFORMANCE
# =========================================================
elif nav_selection == "Google News":
    st.subheader("📰 Google News Performance Analysis")
    
    news_data = filtered_df[filtered_df["Channel"] == "Google News"].copy()

    if news_data.empty:
        st.warning("No Google News data found for the selected date range and sections.")
    else:
        m_n = calculate_overall_metrics(news_data)
        comp_n = compute_period_comparisons(news_data)
        wow_n = comp_n.get("wow", {})

        if compare_enabled and not compare_df.empty:
            news_comp = compare_df[compare_df["Channel"] == "Google News"].copy()
            cm_n = calculate_overall_metrics(news_comp)
            n_comp_dict = calculate_custom_comparison_metrics(m_n, cm_n)
            n_sub_label = period_comp.get("comp_sub_label", "vs compare")
        else:
            news_comp = pd.DataFrame()
            n_comp_dict = wow_n
            n_sub_label = "vs prev week"

        render_kpi_summary_row(
            metrics=m_n,
            comp_dict=n_comp_dict,
            sub_label=n_sub_label,
            prefix="News",
            card_type="news",
            include_position=False
        )

        selected_ng, agg_news, n_aligned_table = render_gsc_visualizer_section(
            primary_df=news_data,
            comp_df=news_comp,
            compare_enabled=compare_enabled,
            default_granularity=granularity,
            channel="Google News",
            title_prefix="Google News",
            has_position=False,
            key_prefix="news_viz",
            height=430
        )

        # Downloadable News Data Table & Comparison Table
        if compare_enabled and n_aligned_table is not None and not n_aligned_table.empty:
            n_tab0, n_tab1 = st.tabs([
                f"🔄 News Date Comparison ({n_sub_label})",
                "📄 Google News Historical Table"
            ])
            with n_tab0:
                n_disp_comp = n_aligned_table[[
                    "Index", "Current_Period", "Previous_Period",
                    "Clicks_Current", "Clicks_Previous", "Clicks_Diff_Pct",
                    "Impressions_Current", "Impressions_Previous", "Impressions_Diff_Pct",
                    "CTR_Current", "CTR_Previous"
                ]].copy().rename(columns={
                    "Current_Period": "Current Date",
                    "Previous_Period": "Compare Date",
                    "Clicks_Current": "Current Clicks",
                    "Clicks_Previous": "Compare Clicks",
                    "Clicks_Diff_Pct": "Clicks Diff (%)",
                    "Impressions_Current": "Current Impr",
                    "Impressions_Previous": "Compare Impr",
                    "Impressions_Diff_Pct": "Impr Diff (%)",
                    "CTR_Current": "Current CTR (%)",
                    "CTR_Previous": "Compare CTR (%)"
                })
                st.dataframe(
                    n_disp_comp.style.format({
                        "Current Clicks": "{:,.0f}",
                        "Compare Clicks": "{:,.0f}",
                        "Clicks Diff (%)": "{:+.1f}%",
                        "Current Impr": "{:,.0f}",
                        "Compare Impr": "{:,.0f}",
                        "Impr Diff (%)": "{:+.1f}%",
                        "Current CTR (%)": "{:.2f}%",
                        "Compare CTR (%)": "{:.2f}%"
                    }),
                    height=280,
                    use_container_width=True
                )
                cn_c1, cn_c2 = st.columns(2)
                with cn_c1:
                    n_excel_bytes_comp = get_cached_single_excel(f"news_comp_{len(n_disp_comp)}_{selected_ng}", n_disp_comp, sheet_name="News Date Comparison")
                    st.download_button(
                        label="📥 Download News Comparison in Excel (.xlsx)",
                        data=n_excel_bytes_comp,
                        file_name=f"News_Date_Comparison_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                with cn_c2:
                    n_csv_str_comp = export_dataframe_to_csv(n_disp_comp)
                    st.download_button(
                        label="📥 Download News Comparison in CSV",
                        data=n_csv_str_comp,
                        file_name=f"News_Date_Comparison_{datetime.now().strftime('%Y%m%d')}.csv",
                        mime="text/csv",
                        use_container_width=True
                    )
            with n_tab1:
                st.markdown("##### 📄 Google News Historical Table")
                agg_news_disp = agg_news.sort_values(by="Period", ascending=False).reset_index(drop=True)
                st.dataframe(
                    agg_news_disp[["Period", "Clicks", "Impressions", "CTR"]].style.format({
                        "Clicks": "{:,.0f}",
                        "Impressions": "{:,.0f}",
                        "CTR": "{:.2f}%"
                    }),
                    height=280,
                    hide_index=True,
                    use_container_width=True
                )
        else:
            st.markdown("##### 📄 Google News Historical Table")
            agg_news_disp = agg_news.sort_values(by="Period", ascending=False).reset_index(drop=True)
            st.dataframe(
                agg_news_disp[["Period", "Clicks", "Impressions", "CTR"]].style.format({
                    "Clicks": "{:,.0f}",
                    "Impressions": "{:,.0f}",
                    "CTR": "{:.2f}%"
                }),
                height=280,
                hide_index=True,
                use_container_width=True
            )

        st.write("")
        d_col1, d_col2 = st.columns(2)
        with d_col1:
            excel_bytes = get_cached_single_excel(f"{start_filter}_{end_filter}_{len(agg_news)}_{selected_ng}", agg_news, sheet_name="Google News Report")
            st.download_button(
                label="📥 Download Google News Report in Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"GSC_News_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with d_col2:
            csv_str = export_dataframe_to_csv(agg_news)
            st.download_button(
                label="📥 Download Google News Report in CSV",
                data=csv_str,
                file_name=f"GSC_News_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )


# =========================================================
# 5. SECTION-WISE PERFORMANCE ANALYSIS (CORE REQUIREMENT)
# =========================================================
elif nav_selection == "Section-Wise Performance":
    st.subheader("📑 Section-Wise Performance Analysis (14 Verticals)")
    st.caption("Comprehensive analysis of all 14 website sections across Google Search, Discover, and News.")

    if sec_summary_df.empty:
        st.warning("No section performance data available for the selected filters.")
    else:
        # Top-performing & Lowest-performing Highlights
        top_by_clicks = sec_summary_df.sort_values(by="Total Clicks", ascending=False).iloc[0]
        lowest_by_clicks = sec_summary_df.sort_values(by="Total Clicks", ascending=True).iloc[0]
        top_by_impr = sec_summary_df.sort_values(by="Total Impressions", ascending=False).iloc[0]
        fastest_grower = sec_summary_df.sort_values(by="Growth vs Prev (%)", ascending=False).iloc[0]

        h1, h2, h3, h4 = st.columns(4)
        with h1:
            render_metric_card(
                "Highest Clicks Section",
                top_by_clicks["Section"],
                f"{m_hover_html(top_by_clicks['Total Clicks'], ' clicks')} clicks ({top_by_clicks['Clicks Share (%)']}%)"
            )
        with h2:
            render_metric_card(
                "Highest Impressions Section",
                top_by_impr["Section"],
                f"{m_hover_html(top_by_impr['Total Impressions'], ' impr')} impr ({top_by_impr['Impressions Share (%)']}%)"
            )
        with h3:
            render_metric_card(
                "Top Growth Vertical",
                fastest_grower["Section"],
                "14-Day Velocity",
                delta_pct=fastest_grower["Growth vs Prev (%)"]
            )
        with h4:
            render_metric_card(
                "Lowest Clicks Section",
                lowest_by_clicks["Section"],
                f"{m_hover_html(lowest_by_clicks['Total Clicks'], ' clicks')} clicks ({lowest_by_clicks['Clicks Share (%)']}%)"
            )

        st.write("")

        # Leaderboard Table for all 14 Sections
        st.markdown("#### 🏅 Master Section Performance Leaderboard")
        st.dataframe(
            sec_summary_df[[
                "Rank", "Section", "Total Clicks", "Total Impressions", "CTR (%)",
                "Average Position", "Clicks Share (%)", "Impressions Share (%)", "Growth vs Prev (%)"
            ]].style.format({
                "Total Clicks": "{:,.0f}",
                "Total Impressions": "{:,.0f}",
                "CTR (%)": "{:.2f}%",
                "Average Position": "{:.1f}",
                "Clicks Share (%)": "{:.1f}%",
                "Impressions Share (%)": "{:.1f}%",
                "Growth vs Prev (%)": "{:+.1f}%"
            }),
            height=340,
            use_container_width=True
        )

        st.write("")

        # Visual Section Comparisons
        sec_tab0, sec_tab1, sec_tab2, sec_tab3, sec_tab4 = st.tabs([
            "📈 Section Trends Over Time (Multi-Line)",
            "📊 Volume Rankings",
            "🚀 Section Growth vs Decline",
            "🎯 Search Efficiency (CTR vs Pos)",
            "🌐 Channel Composition"
        ])

        with sec_tab0:
            st.markdown("##### 📈 Section Trends Comparison Over Time")
            st_c1, st_c2, _ = st.columns([1.2, 1.0, 2.0])
            with st_c1:
                sec_trend_metric = st.segmented_control(
                    "Section Trend Metric",
                    options=["Clicks", "Impressions"],
                    default="Clicks",
                    label_visibility="collapsed",
                    key="sec_multi_line_metric_seg"
                ) or "Clicks"
            with st_c2:
                st.session_state.setdefault("sec_multi_chart_type_seg", st.session_state.get("agent_default_chart_type", "📈 Line"))
                sec_chart_type = st.segmented_control(
                    "Section Chart Type",
                    options=["📈 Line", "📊 Bar"],
                    label_visibility="collapsed",
                    key="sec_multi_chart_type_seg"
                ) or "📈 Line"
            fig_multi_sec = create_multi_section_trend_chart(
                filtered_df,
                selected_sections=selected_sections[:10] if len(selected_sections) > 10 else selected_sections,
                granularity=granularity,
                metric=sec_trend_metric,
                chart_type=sec_chart_type
            )
            st.plotly_chart(fig_multi_sec, use_container_width=True)

        with sec_tab1:
            metric_bar_choice = st.segmented_control(
                "Rank By",
                options=["Total Clicks", "Total Impressions"],
                default="Total Clicks",
                label_visibility="collapsed",
                key="sec_rank_metric_seg"
            ) or "Total Clicks"
            fig_sec_bar = create_section_comparison_bar(sec_summary_df, metric=metric_bar_choice)
            st.plotly_chart(fig_sec_bar, use_container_width=True)

        with sec_tab2:
            fig_growth = create_section_growth_divergence_chart(sec_summary_df)
            st.plotly_chart(fig_growth, use_container_width=True)

        with sec_tab3:
            fig_scatter = create_section_ctr_vs_position_scatter(sec_summary_df)
            st.plotly_chart(fig_scatter, use_container_width=True)

        with sec_tab4:
            fig_ch_breakdown = create_section_channel_breakdown_bar(filtered_df)
            st.plotly_chart(fig_ch_breakdown, use_container_width=True)

        # Section Drill-Down Section
        st.divider()
        st.markdown("#### 🔍 Individual Section Drill-Down")
        drill_section = st.selectbox(
            "Select Section to Inspect",
            options=all_sections_list,
            index=0
        )

        drill_df = filtered_df[filtered_df["Section"] == drill_section].copy()
        if not drill_df.empty:
            dm = calculate_overall_metrics(drill_df)
            dcomp = compute_period_comparisons(drill_df)
            dwow = dcomp.get("wow", {})

            if compare_enabled and not compare_df.empty:
                drill_comp = compare_df[compare_df["Section"] == drill_section].copy()
                cm_drill = calculate_overall_metrics(drill_comp)
                drill_comp_dict = calculate_custom_comparison_metrics(dm, cm_drill)
                drill_sub_label = period_comp.get("comp_sub_label", "vs compare")
            else:
                drill_comp = pd.DataFrame()
                drill_comp_dict = dwow
                drill_sub_label = "vs prev week"

            render_kpi_summary_row(
                metrics=dm,
                comp_dict=drill_comp_dict,
                sub_label=drill_sub_label,
                prefix=drill_section,
                card_type="default",
                include_position=True
            )

            _, drill_agg, drill_aligned_table = render_gsc_visualizer_section(
                primary_df=drill_df,
                comp_df=drill_comp,
                compare_enabled=compare_enabled,
                default_granularity=granularity,
                channel="Google Search",
                title_prefix=drill_section,
                has_position=True,
                key_prefix=f"drill_viz_{drill_section}",
                height=420
            )

            # Drill-Down Table / Comparison Table
            if compare_enabled and drill_aligned_table is not None and not drill_aligned_table.empty:
                dr_disp_comp = drill_aligned_table[[
                    "Index", "Current_Period", "Previous_Period",
                    "Clicks_Current", "Clicks_Previous", "Clicks_Diff_Pct",
                    "Impressions_Current", "Impressions_Previous", "Impressions_Diff_Pct",
                    "CTR_Current", "CTR_Previous"
                ]].copy().rename(columns={
                    "Current_Period": "Current Date",
                    "Previous_Period": "Compare Date",
                    "Clicks_Current": "Current Clicks",
                    "Clicks_Previous": "Compare Clicks",
                    "Clicks_Diff_Pct": "Clicks Diff (%)",
                    "Impressions_Current": "Current Impr",
                    "Impressions_Previous": "Compare Impr",
                    "Impressions_Diff_Pct": "Impr Diff (%)",
                    "CTR_Current": "Current CTR (%)",
                    "CTR_Previous": "Compare CTR (%)"
                })
                with st.expander(f"🔄 {drill_section} Comparison Breakdown ({drill_sub_label})", expanded=True):
                    st.dataframe(
                        dr_disp_comp.style.format({
                            "Current Clicks": "{:,.0f}",
                            "Compare Clicks": "{:,.0f}",
                            "Clicks Diff (%)": "{:+.1f}%",
                            "Current Impr": "{:,.0f}",
                            "Compare Impr": "{:,.0f}",
                            "Impr Diff (%)": "{:+.1f}%",
                            "Current CTR (%)": "{:.2f}%",
                            "Compare CTR (%)": "{:.2f}%"
                        }),
                        height=240,
                        use_container_width=True
                    )

        st.write("")
        d_col1, d_col2 = st.columns(2)
        with d_col1:
            excel_bytes = get_cached_single_excel(f"{len(sec_summary_df)}_sections", sec_summary_df, sheet_name="Section Report")
            st.download_button(
                label="📥 Download Section Report in Excel (.xlsx)",
                data=excel_bytes,
                file_name=f"GSC_Section_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with d_col2:
            csv_str = export_dataframe_to_csv(sec_summary_df)
            st.download_button(
                label="📥 Download Section Report in CSV",
                data=csv_str,
                file_name=f"GSC_Section_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )


# =========================================================
# 6. DATA UPLOAD & INTEGRATION
# =========================================================
elif nav_selection == "Data Upload & Integration":
    st.subheader("📥 Data Upload & Integration Hub")
    st.caption("Upload your Google Search Console datasets or connect cloud sources.")

    up_tab1, up_tab2, up_tab3 = st.tabs([
        "📁 Upload Excel / CSV",
        "🔗 Connect Google Sheets",
        "🔌 Google Search Console API"
    ])

    with up_tab1:
        st.markdown("##### Upload GSC Excel (.xlsx) or CSV Files")
        st.write("The dashboard automatically maps standard columns (`Date`, `Clicks`, `Impressions`, `CTR`, `Average Position`, `Channel`, `Section`, `Page`). It also automatically infers sections from URLs if section names are missing.")

        uploaded_file = st.file_uploader(
            "Choose an Excel, CSV, or GSC Export ZIP file",
            type=["xlsx", "xls", "csv", "zip"],
            help="Upload your export from Google Search Console (Excel, CSV, or native GSC ZIP export)."
        )

        if uploaded_file is not None:
            with st.spinner("Analyzing and standardizing uploaded dataset..."):
                loaded_df, err = load_data_from_file(uploaded_file)
                if err:
                    st.error(f"❌ {err}")
                else:
                    st.session_state["raw_data"] = loaded_df
                    st.session_state["loaded_file_sig"] = "custom_source"
                    st.session_state["data_source_name"] = uploaded_file.name
                    st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    st.success(f"✅ Successfully loaded **{len(loaded_df):,}** records from `{uploaded_file.name}`!")
                    st.rerun()

        st.divider()
        st.markdown("##### Need a template format?")
        st.write("Download the reference dataset format matching the 14 sections and 3 search channels:")
        t_col1, t_col2 = st.columns(2)
        with t_col1:
            sample_excel_path = os.path.join(CURRENT_DIR, "data", "sample_gsc_data.xlsx")
            if os.path.exists(sample_excel_path):
                with open(sample_excel_path, "rb") as f:
                    st.download_button(
                        label="📥 Download Excel Template (.xlsx)",
                        data=f.read(),
                        file_name="GSC_Upload_Template.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
        with t_col2:
            sample_csv_path = os.path.join(CURRENT_DIR, "data", "sample_gsc_data.csv")
            if os.path.exists(sample_csv_path):
                with open(sample_csv_path, "rb") as f:
                    st.download_button(
                        label="📥 Download CSV Template (.csv)",
                        data=f.read(),
                        file_name="GSC_Upload_Template.csv",
                        mime="text/csv",
                        use_container_width=True
                    )

    with up_tab2:
        st.markdown("##### Import Directly from Google Sheets")
        st.write("Paste your Google Sheets URL below. Ensure sharing is set to **'Anyone with the link can view'**.")
        
        gsheet_url_input = st.text_input(
            "Google Sheets URL",
            placeholder="https://docs.google.com/spreadsheets/d/1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms/edit#gid=0"
        )
        
        if st.button("🚀 Import from Google Sheets", type="primary"):
            if not gsheet_url_input.strip():
                st.warning("Please enter a valid Google Sheets URL.")
            else:
                with st.spinner("Connecting and importing Google Sheet data..."):
                    imported_df, err = load_data_from_google_sheets(gsheet_url_input)
                    if err:
                        st.error(f"❌ {err}")
                    else:
                        st.session_state["raw_data"] = imported_df
                        st.session_state["loaded_file_sig"] = "custom_source"
                        st.session_state["data_source_name"] = "Google Sheets Cloud Sync"
                        st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                        st.success(f"✅ Imported {len(imported_df):,} rows from Google Sheets!")
                        st.rerun()

    with up_tab3:
        st.markdown("##### Connect Google Search Console API")
        st.info("👤 **Authorized User:** `lalit.bora@indianexpress.com` • **Target Property:** `https://indianexpress.com/`")

        saved_sa_path = os.path.join(CURRENT_DIR, "data", "gsc_service_account.json")
        saved_sa_email = None
        if os.path.exists(saved_sa_path):
            try:
                with open(saved_sa_path, "r") as f:
                    sa_data = json.load(f)
                    saved_sa_email = sa_data.get("client_email")
            except Exception:
                saved_sa_email = None

        saved_token_path = os.path.join(CURRENT_DIR, "data", "gsc_user_token.json")
        saved_oauth_client_path = os.path.join(CURRENT_DIR, "data", "client_secret.json")
        has_oauth_token = os.path.exists(saved_token_path)

        if has_oauth_token:
            st.success("🟢 **Google User Account Connected via OAuth 2.0** (`lalit.bora@indianexpress.com`)")
        elif saved_sa_email:
            st.success(f"🔑 **Saved Google Service Account Detected:** `{saved_sa_email}`")
            
            # Connection verification button
            from modules.gsc_api import get_token_from_service_account, list_authorized_sites, query_search_console_api
            test_c1, test_c2 = st.columns([1, 2])
            with test_c1:
                if st.button("🔍 Check GSC Access Status", key="btn_check_gsc_status"):
                    with st.spinner("Checking Google Cloud & Search Console permissions..."):
                        with open(saved_sa_path, "r") as f:
                            sa_dict = json.load(f)
                        tok, tok_err = get_token_from_service_account(sa_dict)
                        if tok_err:
                            st.error(f"❌ Google Auth Error: {tok_err}")
                        else:
                            sites, site_err = list_authorized_sites(tok)
                            if site_err:
                                st.error(f"❌ {site_err}")
                            elif not sites:
                                st.warning(
                                    f"⚠️ **Access Pending in Search Console:**\n\n"
                                    f"The Service Account `{saved_sa_email}` is successfully authenticated with Google Cloud, but **has not been added** inside Google Search Console for `https://indianexpress.com/`.\n\n"
                                    f"**👉 1-Minute Fix:**\n"
                                    f"1. Open [Google Search Console](https://search.google.com/search-console)\n"
                                    f"2. Select property: `https://indianexpress.com/`\n"
                                    f"3. Go to **Settings (⚙️) ➡️ Users and permissions**\n"
                                    f"4. Click **Add User** (blue button)\n"
                                    f"5. Enter Email: `{saved_sa_email}`\n"
                                    f"6. Permission: **Full** (or **Restricted**) ➡️ Click **Add**."
                                )
                            else:
                                st.success(f"🎉 **Verified!** Service account has access to: {', '.join(sites)}")

        prop_col1, prop_col2 = st.columns(2)
        with prop_col1:
            property_url = st.text_input(
                "GSC Property URL",
                value="https://indianexpress.com/",
                placeholder="https://indianexpress.com/ or sc-domain:indianexpress.com"
            )
        with prop_col2:
            auth_mode = st.selectbox(
                "Authentication Mode",
                [
                    "OAuth 2.0 Sign-In (Direct with lalit.bora@indianexpress.com)",
                    "Saved Service Account Key (Auto)" if saved_sa_email else "Service Account Key (JSON)",
                    "Upload Credentials Key (JSON)"
                ]
            )

        service_key_file = None
        if "OAuth" in auth_mode:
            st.info("💡 **OAuth 2.0 Direct Sign-in:** Uses your personal Google account (`lalit.bora@indianexpress.com`). No GSC Owner approval needed!")
            if not has_oauth_token and not os.path.exists(saved_oauth_client_path):
                service_key_file = st.file_uploader(
                    "Upload OAuth 2.0 Client Secret (client_secret.json)",
                    type=["json"],
                    help="Created under Google Cloud Console -> APIs & Services -> Credentials -> Create Credentials -> OAuth client ID -> Desktop App."
                )
        elif "Upload" in auth_mode or not saved_sa_email:
            service_key_file = st.file_uploader(
                "Upload Google API Credentials Key (JSON)",
                type=["json"],
                help="Upload your Google Cloud Service Account JSON key or OAuth client_secret.json."
            )

        api_col1, api_col2 = st.columns(2)
        with api_col1:
            fetch_channels = st.multiselect(
                "Channels to Sync",
                options=["Google News", "Google Search", "Google Discover"],
                default=["Google News", "Google Search", "Google Discover"]
            )
        with api_col2:
            sync_range_label = st.selectbox(
                "Historical Range to Pull",
                [
                    "Last 16 Months (Full GSC History - 485 Days)",
                    "Last 12 Months (365 Days)",
                    "Last 6 Months (180 Days)",
                    "Last 90 Days (3 Months)",
                    "Last 30 Days"
                ],
                index=0
            )
            days_map = {
                "Last 16 Months (Full GSC History - 485 Days)": 485,
                "Last 12 Months (365 Days)": 365,
                "Last 6 Months (180 Days)": 180,
                "Last 90 Days (3 Months)": 90,
                "Last 30 Days": 30
            }
            days_to_sync = days_map[sync_range_label]

        if st.button("🚀 Sync Live GSC Data for The Indian Express", type="primary", use_container_width=True):
            if not property_url:
                st.warning("Please specify a GSC Property URL.")
            else:
                try:
                    import json
                    from modules.gsc_api import get_token_from_service_account, run_oauth_flow_for_user, query_search_console_api
                    from modules.data_loader import clean_and_standardize_data

                    token = None
                    client_email = ""

                    if "OAuth" in auth_mode:
                        with st.spinner("Authorizing via Google OAuth 2.0 (opening login in browser if needed)..."):
                            client_cfg = None
                            if service_key_file is not None:
                                client_cfg = json.load(service_key_file)
                                # save client_secret.json for persistence
                                with open(saved_oauth_client_path, "w") as cf:
                                    json.dump(client_cfg, cf, indent=2)
                            elif os.path.exists(saved_oauth_client_path):
                                with open(saved_oauth_client_path, "r") as cf:
                                    client_cfg = json.load(cf)
                            elif has_oauth_token:
                                client_cfg = {}
                            else:
                                st.warning("Please upload your OAuth 2.0 `client_secret.json` from Google Cloud Console (Desktop App).")
                                st.stop()

                            token, prof, auth_err = run_oauth_flow_for_user(client_cfg)
                            if auth_err:
                                st.error(f"❌ {auth_err}")
                                st.stop()
                            if prof:
                                st.session_state["user_token"] = token
                                st.session_state["user_profile"] = prof
                                client_email = prof.get("email", "lalit.bora@indianexpress.com")
                            else:
                                client_email = "lalit.bora@indianexpress.com"
                    else:
                        with st.spinner("Authenticating Service Account with Google Cloud..."):
                            if service_key_file is not None:
                                key_info = json.load(service_key_file)
                            elif os.path.exists(saved_sa_path):
                                with open(saved_sa_path, "r") as f:
                                    key_info = json.load(f)
                            else:
                                st.warning("Please upload a Service Account JSON key.")
                                st.stop()

                            client_email = key_info.get("client_email", "")
                            token, auth_err = get_token_from_service_account(key_info)
                            if auth_err:
                                st.error(f"❌ {auth_err}")
                                st.stop()

                    if token:
                        with st.spinner(f"Fetching Exact Live GSC Data for {property_url}..."):
                            end_dt = datetime.now() - timedelta(days=2)
                            start_dt = end_dt - timedelta(days=days_to_sync)
                            start_str = start_dt.strftime("%Y-%m-%d")
                            end_str = end_dt.strftime("%Y-%m-%d")

                            exact_api_df, q_err = fetch_full_exact_gsc_dataset(
                                site_url=property_url,
                                access_token=token,
                                start_date=start_str,
                                end_date=end_str,
                                channels=fetch_channels or ["Google Search", "Google Discover", "Google News"],
                                client_email=client_email
                            )

                            if exact_api_df is not None and not exact_api_df.empty:
                                cleaned_api = clean_and_standardize_data(exact_api_df)
                                st.session_state["raw_data"] = cleaned_api
                                st.session_state["loaded_file_sig"] = "custom_source"
                                st.session_state["data_source_name"] = f"Live GSC API ({property_url})"
                                st.session_state["last_refresh_time"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                st.cache_data.clear()
                                st.success(f"✅ Successfully fetched {len(cleaned_api):,} exact live rows from GSC API for {property_url}!")
                                st.rerun()
                            elif q_err:
                                st.error(q_err)
                            else:
                                st.warning("No rows returned from GSC API for the selected range.")
                except Exception as ex:
                    st.error(f"API Execution Error: {str(ex)}")


# =========================================================
# 7. EXPORT & DOWNLOAD CENTER (REQUIREMENT 9)
# =========================================================
elif nav_selection == "Export & Download Center":
    st.subheader("📤 Export & Reporting Center")
    st.write("Download formatted enterprise reports in Excel (.xlsx) and CSV, or push directly to Google Sheets.")

    exp_tab1, exp_tab2, exp_tab3 = st.tabs([
        "📊 Complete Master Workbooks",
        "🌐 Search, Discover & News Reports",
        "📑 Section & Filtered Data Reports"
    ])

    with exp_tab1:
        st.markdown("##### Complete Dashboard Data Export (All Channels & 14 Sections)")
        exp_col1, exp_col2 = st.columns(2)

        with exp_col1:
            st.markdown('<div class="kpi-card" style="border-top: 4px solid #1E3A8A;"><div class="kpi-label">Enterprise Multi-Tab Excel Workbook</div><div style="font-size: 14px; color: #475569; margin: 8px 0 16px 0;">Includes 6 professionally styled worksheets with executive summary, search, discover, news, and 14 sections leaderboard.</div></div>', unsafe_allow_html=True)

            if "master_excel_ready" not in st.session_state:
                st.session_state["master_excel_ready"] = None

            if st.button("⚡ Generate Master Multi-Sheet Excel Workbook", type="primary", use_container_width=True):
                with st.spinner("Generating 6-sheet formatted Excel workbook..."):
                    st.session_state["master_excel_ready"] = get_cached_master_excel(
                        raw_df_bytes_hash=f"{len(raw_df)}_{len(filtered_df)}_{granularity}",
                        _raw_df=raw_df,
                        _filtered_df=filtered_df,
                        _sec_summary_df=sec_summary_df,
                        _exec_summary=exec_summary
                    )
                st.success("✅ Workbook ready for download!")

            if st.session_state["master_excel_ready"] is not None:
                st.download_button(
                    label="📥 Click Here to Download Master Excel (.xlsx)",
                    data=st.session_state["master_excel_ready"],
                    file_name=f"GSC_Master_Analytics_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )

        with exp_col2:
            st.markdown('<div class="kpi-card" style="border-top: 4px solid #0F9D58;"><div class="kpi-label">Google Sheets Export</div><div style="font-size: 14px; color: #475569; margin: 8px 0 16px 0;">Download complete dataset ready for instant Google Sheets import or sync directly to your Google account.</div></div>', unsafe_allow_html=True)

            full_csv = export_dataframe_to_csv(filtered_df)
            st.download_button(
                label="📥 Download Data for Google Sheets (CSV)",
                data=full_csv,
                file_name=f"GSC_Data_For_Google_Sheets_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )

        if compare_enabled and not compare_df.empty:
            st.divider()
            st.markdown(f"##### 🔄 Full Date Range Comparison Report ({period_comp.get('comp_sub_label', 'vs compare')})")
            aligned_full = align_periods_for_comparison(filtered_df, compare_df, granularity=granularity)
            exp_c_col1, exp_c_col2 = st.columns(2)
            with exp_c_col1:
                comp_full_excel = get_cached_single_excel(f"full_comp_{len(aligned_full)}_{granularity}", aligned_full, sheet_name="Date Range Comparison")
                st.download_button(
                    label="📥 Download Full Date Comparison (.xlsx)",
                    data=comp_full_excel,
                    file_name=f"Full_Date_Range_Comparison_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True
                )
            with exp_c_col2:
                comp_full_csv = export_dataframe_to_csv(aligned_full)
                st.download_button(
                    label="📥 Download Full Date Comparison (CSV)",
                    data=comp_full_csv,
                    file_name=f"Full_Date_Range_Comparison_{datetime.now().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                    use_container_width=True
                )

    with exp_tab2:
        st.markdown("##### Individual Channel Performance Reports")
        r1, r2, r3 = st.columns(3)

        with r1:
            st.markdown("###### 🔍 Google Search Report")
            s_data = filtered_df[filtered_df["Channel"] == "Google Search"]
            s_agg = aggregate_by_period(s_data, granularity=granularity)
            s_excel = get_cached_single_excel(f"{len(s_agg)}_search_{granularity}", s_agg, sheet_name="Search Performance")
            st.download_button(
                "Download Search Report (.xlsx)",
                data=s_excel,
                file_name=f"GSC_Search_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            st.download_button(
                "Download Search Report (CSV)",
                data=export_dataframe_to_csv(s_agg),
                file_name=f"GSC_Search_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )

        with r2:
            st.markdown("###### 🧭 Google Discover Report")
            d_data = filtered_df[filtered_df["Channel"] == "Google Discover"]
            d_agg = aggregate_by_period(d_data, granularity=granularity)
            d_excel = get_cached_single_excel(f"{len(d_agg)}_disc_{granularity}", d_agg, sheet_name="Discover Performance")
            st.download_button(
                "Download Discover Report (.xlsx)",
                data=d_excel,
                file_name=f"GSC_Discover_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            st.download_button(
                "Download Discover Report (CSV)",
                data=export_dataframe_to_csv(d_agg),
                file_name=f"GSC_Discover_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )

        with r3:
            st.markdown("###### 📰 Google News Report")
            n_data = filtered_df[filtered_df["Channel"] == "Google News"]
            n_agg = aggregate_by_period(n_data, granularity=granularity)
            n_excel = get_cached_single_excel(f"{len(n_agg)}_news_{granularity}", n_agg, sheet_name="Google News Report")
            st.download_button(
                "Download Google News Report (.xlsx)",
                data=n_excel,
                file_name=f"GSC_News_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            st.download_button(
                "Download Google News Report (CSV)",
                data=export_dataframe_to_csv(n_agg),
                file_name=f"GSC_News_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )

    with exp_tab3:
        st.markdown("##### Section-Wise and Filtered Data Reports")
        sf1, sf2 = st.columns(2)

        with sf1:
            st.markdown("###### 📑 Section-Wise Performance Report (14 Verticals)")
            sec_excel = get_cached_single_excel(f"{len(sec_summary_df)}_sec_export", sec_summary_df, sheet_name="Section Leaderboard")
            st.download_button(
                "Download Section-Wise Report (.xlsx)",
                data=sec_excel,
                file_name=f"GSC_Section_Wise_Report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            st.download_button(
                "Download Section-Wise Report (CSV)",
                data=export_dataframe_to_csv(sec_summary_df),
                file_name=f"GSC_Section_Wise_Report_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )

        with sf2:
            st.markdown("###### 🎯 Active Filtered Dataset")
            filt_excel = get_cached_single_excel(f"{len(filtered_df)}_filt_export", filtered_df, sheet_name="Filtered Data")
            st.download_button(
                "Download Active Filtered Data (.xlsx)",
                data=filt_excel,
                file_name=f"GSC_Filtered_Data_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
            st.download_button(
                "Download Active Filtered Data (CSV)",
                data=export_dataframe_to_csv(filtered_df),
                file_name=f"GSC_Filtered_Data_{datetime.now().strftime('%Y%m%d')}.csv",
                mime="text/csv",
                use_container_width=True
            )


# =========================================================
# 8. AI ASSISTANT & ACTION AGENT CHATBOT
# =========================================================
elif nav_selection == "🤖 AI Assistant":
    return_page = st.session_state.get("ai_return_page", "Overall Performance")
    ai_hdr1, ai_hdr2, ai_hdr3 = st.columns([3.0, 1.0, 0.72])
    with ai_hdr1:
        st.subheader("🤖 GSC AI Assistant & Action Agent")
        st.caption(
            "Ask any question about your live GSC metrics, charts, or anomalies — "
            "or tell the Agent to apply filters, switch tabs, change Bar/Line charts, or generate Excel/CSV reports."
        )
    with ai_hdr2:
        if st.button("🗑️ Clear Chat", key="ai_clear_chat_btn", use_container_width=True):
            st.session_state["agent_chat_history"] = []
            st.rerun()
    with ai_hdr3:
        if st.button("✕ Close", key="ai_close_full_tab_btn", help=f"Close AI chat and return to {return_page}", use_container_width=True):
            st.session_state["sticky_ai_open"] = False
            st.session_state["_agent_pending_actions"] = [{"type": "navigate", "value": return_page}]
            st.rerun()

    # Optional Gemini LLM Enhancement (BYOK)
    with st.expander("✨ Optional: Connect Google Gemini API Key (For Natural Conversational Synthesis)", expanded=False):
        st.caption("By default, **GSC Smart Agent** runs 100% locally with zero API key needed. Add a Gemini key below if you also want conversational LLM responses grounded in verified dashboard metrics:")
        g_k1, g_k2 = st.columns([3, 1])
        with g_k1:
            new_gem_key = st.text_input(
                "Gemini API Key",
                value=st.session_state.get("agent_gemini_key", ""),
                type="password",
                placeholder="AIza...",
                label_visibility="collapsed",
                key="ai_gemini_key_input"
            )
        with g_k2:
            if st.button("Save Key", key="ai_save_gem_key", use_container_width=True):
                st.session_state["agent_gemini_key"] = new_gem_key.strip()
                st.toast("Gemini API settings updated!", icon="✅")

    # Quick Action Prompt Chips
    st.markdown("**⚡ Quick Commands & Sample Queries:**")
    quick_prompts = [
        ("📊 Current Summary", "Summarize current filtered performance and channel breakdown"),
        ("🏆 Top 5 Sections", "Show top 5 sections by clicks with chart"),
        ("🚨 Spikes & Drops", "Detect traffic spikes and sudden drops"),
        ("💡 SEO Improvement Tips", "Give SEO recommendations to improve CTR and rankings"),
        ("📅 Filter April 2026", "Apply April 2026 filter and show performance summary"),
        ("📥 Export Excel Report", "Generate an Excel report for current filtered data"),
    ]
    with st.container(horizontal=True, horizontal_alignment="left", vertical_alignment="center", gap="small"):
        for q_idx, (btn_lbl, prompt_q) in enumerate(quick_prompts):
            if st.button(btn_lbl, key=f"ai_quick_prompt_{q_idx}", width="content"):
                _execute_agent_turn(prompt_q)
                st.rerun()

    st.divider()

    # Welcome Message when chat is empty
    if not st.session_state["agent_chat_history"]:
        with st.chat_message("assistant"):
            st.markdown(
                "Hello! I am your **GSC AI Agent**. Ask me any question about your search analytics data or give me a dashboard task to execute:\n\n"
                "- **Data Questions:** *\"What were Google Discover clicks in April 2026?\"*, *\"Compare Sports vs Entertainment\"*, *\"Which was the best performing day?\"*\n"
                "- **Execute Dashboard Tasks:** *\"Filter to Last 90 Days\"*, *\"Open Google News page\"*, *\"Switch to Bar graph\"*, *\"Enable Compare mode\"*, *\"Reset all filters\"*\n"
                "- **Instant Reports & Charts:** *\"Show top 5 sections chart\"*, *\"Export March vs April CSV report\"*"
            )

    # Render Chat History
    for msg_idx, msg in enumerate(st.session_state["agent_chat_history"]):
        _render_agent_message_item(msg_idx, msg, scope_key="full", compact=False)

    # Chat Input
    user_chat_input = st.chat_input(
        "Ask a question or enter a command (e.g. 'Show top 5 sections' or 'Filter April 2026')...",
        key="ai_assistant_chat_input"
    )
    if user_chat_input:
        _execute_agent_turn(user_chat_input)
        st.rerun()


# =========================================================
# FLOATING STICKY BOTTOM-RIGHT ASK DASHBOARD AI WIDGET
# =========================================================
if nav_selection != "🤖 AI Assistant":
    if st.session_state.get("sticky_ai_open", False):
        with st.container(key="sticky_ai_panel", border=True):
            sh_c1, sh_c2 = st.columns([4.6, 0.9])
            with sh_c1:
                st.markdown(
                    '<div style="display:flex;align-items:center;gap:10px;">'
                    '<div style="width:34px;height:34px;border-radius:10px;background:linear-gradient(135deg, #1E3A8A 0%, #2563EB 100%);color:#FFFFFF;display:flex;align-items:center;justify-content:center;font-size:17px;flex-shrink:0;box-shadow:0 4px 10px rgba(37,99,235,0.28);">🤖</div>'
                    '<div>'
                    '<div style="font-size:14.5px;font-weight:700;color:#1E3A8A;line-height:1.2;">Ask Dashboard AI</div>'
                    '<div style="font-size:11.5px;color:#64748B;">Ask anything about your dashboard data</div>'
                    '</div>'
                    '</div>',
                    unsafe_allow_html=True
                )
            with sh_c2:
                if st.button("✕", key="sticky_ai_close", help="Close Ask Dashboard AI", width="content"):
                    st.session_state["sticky_ai_open"] = False
                    st.rerun()

            with st.container(height=330, border=False):
                if not st.session_state["agent_chat_history"]:
                    with st.container(border=True):
                        st.markdown(
                            "**👋 Ask Dashboard AI**\n\n"
                            "Ask questions or give commands across any dashboard tab.\n\n"
                            "**Examples:**\n"
                            "- Last 7 days vs previous 7 days\n"
                            "- Compare Google Search and Google Discover\n"
                            "- Top 5 sections by clicks\n"
                            "- Filter April 2026 and switch to Bar chart"
                        )
                    ex_c1, ex_c2 = st.columns(2)
                    with ex_c1:
                        if st.button("📊 Current Summary", key="sticky_ex_1", use_container_width=True):
                            _execute_agent_turn("Summarize current filtered performance and channel breakdown")
                            st.rerun()
                    with ex_c2:
                        if st.button("🏆 Top 5 Sections", key="sticky_ex_2", use_container_width=True):
                            _execute_agent_turn("Show top 5 sections by clicks")
                            st.rerun()
                else:
                    recent_msgs = st.session_state["agent_chat_history"][-10:]
                    offset = max(0, len(st.session_state["agent_chat_history"]) - len(recent_msgs))
                    for rel_idx, msg in enumerate(recent_msgs):
                        _render_agent_message_item(offset + rel_idx, msg, scope_key="sticky", compact=True)

            with st.form("sticky_ai_form", clear_on_submit=True):
                sf_c1, sf_c2 = st.columns([4.4, 1.0])
                with sf_c1:
                    sticky_q = st.text_input(
                        "Ask Dashboard AI",
                        placeholder="Ask about clicks, traffic, sections...",
                        label_visibility="collapsed",
                        key="sticky_ai_input"
                    )
                with sf_c2:
                    sticky_send = st.form_submit_button("➤", type="primary", use_container_width=True)

            if sticky_send and sticky_q.strip():
                _execute_agent_turn(sticky_q.strip())
                st.rerun()

            foot_c1, foot_c2 = st.columns(2)
            with foot_c1:
                if st.button("↗ Open Full AI Tab", key="sticky_ai_expand", use_container_width=True):
                    st.session_state["sticky_ai_open"] = False
                    st.session_state["_agent_pending_actions"] = [{"type": "navigate", "value": "🤖 AI Assistant"}]
                    st.rerun()
            with foot_c2:
                if st.button("🗑️ Clear Chat", key="sticky_ai_clear", use_container_width=True):
                    st.session_state["agent_chat_history"] = []
                    st.rerun()

    fab_label = "✕ Close AI" if st.session_state.get("sticky_ai_open", False) else "💬 Ask Dashboard AI"
    if st.button(fab_label, key="sticky_ai_fab", help="Open Ask Dashboard AI"):
        st.session_state["sticky_ai_open"] = not st.session_state.get("sticky_ai_open", False)
        st.rerun()
