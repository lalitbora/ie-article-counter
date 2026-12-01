import os
import sys
from datetime import date
from streamlit.testing.v1 import AppTest


def get_bg(at_root, key: str):
    return [w for w in at_root.get("button_group") if w.key == key][0]


def run_tests():
    app_path = os.path.join(os.path.dirname(__file__), "app.py")
    print(f"Loading AppTest for {app_path}...")
    
    # Test 1: Baseline run (Default Last 28 Days, Overall Performance)
    print("\n--- Test 1: Baseline Run (Overall Performance) ---")
    at = AppTest.from_file(app_path, default_timeout=30)
    at.run()
    assert not at.exception, f"Test 1 exceptions: {at.exception}"
    kpi_htmls = [m.value for m in at.markdown if "kpi-card" in m.value]
    assert any("vs prev week:" in h and "M</span>" in h for h in kpi_htmls), "Expected prev week M number on Clicks/Impressions KPI cards"
    assert any(" pos</span>" in h for h in kpi_htmls), "Expected rank pos unit (not %) on Avg Position KPI card"
    assert get_bg(at, "overall_norm_chart_type_seg").value == "📈 Line", "Default chart type must be Line"
    get_bg(at, "overall_norm_chart_type_seg").set_value("📊 Bar").run()
    assert not at.exception, f"Test 1 Bar exceptions: {at.exception}"
    print("Test 1 PASSED! (0 exceptions, KPI prev numbers verified, Line default + Bar toggle)")

    # Test 2: Switch to GSC Compare Mode (Compare last 28 days to previous period)
    print("\n--- Test 2: GSC Compare Mode (28d Previous Period) ---")
    get_bg(at.sidebar, "gsc_date_mode_seg").set_value("🔄 Compare").run()
    assert not at.exception, f"Test 2 exceptions: {at.exception}"
    assert get_bg(at, "overall_comp_chart_type_seg").value == "📈 Line", "Default compare chart type must be Line"
    get_bg(at, "overall_comp_chart_type_seg").set_value("📊 Bar").run()
    assert not at.exception, f"Test 2 Bar exceptions: {at.exception}"
    print("Test 2 PASSED! (Compare mode active on Overall Performance, Line + Bar)")

    # Test 3: Google Search with Advanced GSC Visualizer Controls + Tools (7D Avg, Peaks, Zoom)
    print("\n--- Test 3: Google Search + Advanced GSC Visualizer ---")
    at.sidebar.radio[0].set_value("Google Search").run()
    assert not at.exception, f"Test 3a exceptions: {at.exception}"
    assert get_bg(at, "search_viz_chart_type_seg").value == "📈 Line", "Default search chart type must be Line"

    # Toggle all 4 GSC metrics + Moving Avg & Peaks tools + Bar Graph mode
    get_bg(at, "search_viz_metric_pills").set_value(["🟦 Clicks", "🟪 Impressions", "🟩 CTR", "🟧 Position"])
    get_bg(at, "search_viz_viz_tools").set_value(["📈 7D Avg", "⭐ Peaks", "🎚️ Zoom"])
    get_bg(at, "search_viz_chart_type_seg").set_value("📊 Bar").run()
    assert not at.exception, f"Test 3b Bar exceptions: {at.exception}"
    get_bg(at, "search_viz_chart_type_seg").set_value("📈 Line").run()
    assert not at.exception, f"Test 3c Line exceptions: {at.exception}"
    print("Test 3 PASSED! (All 4 metrics + 7D Avg + Peaks + Zoom + Bar/Line rendered cleanly)")

    # Test 4: Google Discover with Compare Mode + Visualizer
    print("\n--- Test 4: Google Discover (Compare + Visualizer) ---")
    at.sidebar.radio[0].set_value("Google Discover").run()
    assert not at.exception, f"Test 4 exceptions: {at.exception}"
    print("Test 4 PASSED! (Google Discover loaded with comparison)")

    # Test 5: Google News with Compare Mode + Visualizer
    print("\n--- Test 5: Google News (Compare + Visualizer) ---")
    at.sidebar.radio[0].set_value("Google News").run()
    assert not at.exception, f"Test 5 exceptions: {at.exception}"
    print("Test 5 PASSED! (Google News loaded with comparison)")

    # Test 6: Section-Wise Performance with Compare Mode + Drill-Down Visualizer + Bar/Line
    print("\n--- Test 6: Section-Wise Performance (Compare + Drill-Down) ---")
    at.sidebar.radio[0].set_value("Section-Wise Performance").run()
    assert not at.exception, f"Test 6 exceptions: {at.exception}"
    assert get_bg(at, "sec_multi_chart_type_seg").value == "📈 Line", "Default section chart type must be Line"
    get_bg(at, "sec_multi_chart_type_seg").set_value("📊 Bar").run()
    assert not at.exception, f"Test 6 Bar exceptions: {at.exception}"
    print("Test 6 PASSED! (Section-Wise Performance loaded with comparison + Bar)")

    # Test 7: Export & Download Center with Compare Mode
    print("\n--- Test 7: Export & Download Center (Compare Mode) ---")
    at.sidebar.radio[0].set_value("Export & Download Center").run()
    assert not at.exception, f"Test 7 exceptions: {at.exception}"
    print("Test 7 PASSED! (Export & Download Center loaded with comparison)")

    # Test 8: GSC Official Compare Preset: Last 3 Months YoY
    print("\n--- Test 8: GSC 3 Months Year-over-Year Preset ---")
    at.sidebar.radio[0].set_value("Overall Performance").run()
    comp_preset = at.sidebar.selectbox(key="gsc_compare_preset_select")
    comp_preset.set_value("Compare last 3 months year over year").run()
    assert not at.exception, f"Test 8 exceptions: {at.exception}"
    print("Test 8 PASSED! (GSC 3-month YoY preset works)")

    # Test 9: Switch back to Filter Mode & test Google Discover Normal Flow + Bar/Line
    print("\n--- Test 9: Switch back to Filter Mode ---")
    get_bg(at.sidebar, "gsc_date_mode_seg").set_value("📅 Filter").run()
    at.sidebar.radio[0].set_value("Google Discover").run()
    assert not at.exception, f"Test 9 exceptions: {at.exception}"
    assert get_bg(at, "disc_viz_chart_type_seg").value == "📈 Line", "Default discover chart type must be Line"
    get_bg(at, "disc_viz_chart_type_seg").set_value("📊 Bar").run()
    assert not at.exception, f"Test 9 Bar exceptions: {at.exception}"
    print("Test 9 PASSED! (Filter mode on Discover works cleanly in Line & Bar)")

    # Test 10: By Month Preset (April 2026) & Custom Range Refresh Button
    print("\n--- Test 10: By Month (April 2026) & Custom Range Refresh ---")
    preset_sb = at.sidebar.selectbox(key="date_range_preset_select")
    preset_sb.set_value("By Month (Select Month)").run()
    at.sidebar.selectbox(key="by_month_select").set_value("April 2026").run()
    assert not at.exception, f"Test 10a exceptions: {at.exception}"

    preset_sb = at.sidebar.selectbox(key="date_range_preset_select")
    preset_sb.set_value("Custom Range").run()
    at.sidebar.date_input(key="custom_start_date_input").set_value(date(2026, 4, 1))
    at.sidebar.date_input(key="custom_end_date_input").set_value(date(2026, 4, 30))
    refresh_btns = [b for b in at.sidebar.button if "Refresh Data" in b.label]
    assert len(refresh_btns) > 0, "Refresh Data button not found inside Custom Range form!"
    refresh_btns[0].click().run()
    assert not at.exception, f"Test 10b exceptions: {at.exception}"
    assert at.session_state["custom_start_applied"] == date(2026, 4, 1)
    assert at.session_state["custom_end_applied"] == date(2026, 4, 30)
    print("Test 10 PASSED! (By Month & Custom Range Refresh work cleanly)")

    # Test 11: Active Filter Removal (✕ Chips & Sidebar Reset) for Date Range, Compare, Channel, Aggregation
    print("\n--- Test 11: Removable Filter Chips (X Buttons) ---")
    # Verify Custom Range chip appears and clicking X resets Date Range back to Last 28 Days
    date_chips = [b for b in at.button if b.key == "rm_chip_date"]
    assert len(date_chips) == 1, "Expected rm_chip_date button when Custom Range is active!"
    date_chips[0].click().run()
    assert not at.exception, f"Test 11a exceptions: {at.exception}"
    assert at.sidebar.selectbox(key="date_range_preset_select").value == "Last 28 Days"

    # Enable Compare + Channel + Weekly Aggregation -> test remove Compare chip & Clear All chip
    get_bg(at.sidebar, "gsc_date_mode_seg").set_value("🔄 Compare").run()
    at.sidebar.selectbox(key="global_channel_select").set_value("Google Search").run()
    at.sidebar.selectbox(key="global_granularity_select").set_value("Weekly").run()
    cmp_chips = [b for b in at.button if b.key == "rm_chip_compare"]
    assert len(cmp_chips) == 1, "Expected rm_chip_compare chip when Compare mode is active!"
    cmp_chips[0].click().run()
    assert not at.exception, f"Test 11b exceptions: {at.exception}"
    assert get_bg(at.sidebar, "gsc_date_mode_seg").value == "📅 Filter"

    # Clear All remaining active filters (Channel + Granularity)
    all_chips = [b for b in at.button if b.key == "rm_chip_all"]
    assert len(all_chips) == 1, "Expected rm_chip_all button when 2+ filters active!"
    all_chips[0].click().run()
    assert not at.exception, f"Test 11c exceptions: {at.exception}"
    assert at.sidebar.selectbox(key="global_channel_select").value == "All Channels"
    assert at.sidebar.selectbox(key="global_granularity_select").value == "Daily"
    print("Test 11 PASSED! (Removable Filter X chips work for Date, Compare, Channel, Aggregation)")

    # Test 12: AI Assistant & Action Agent Chatbot (Q&A + Dashboard Task Execution + Export)
    print("\n--- Test 12: AI Assistant & Action Agent Chatbot ---")
    at.sidebar.radio[0].set_value("🤖 AI Assistant").run()
    assert not at.exception, f"Test 12a exceptions: {at.exception}"

    # Data Q&A query
    at.chat_input[0].set_value("April 2026 mein Google Discover clicks aur top 5 sections batao").run()
    assert not at.exception, f"Test 12b exceptions: {at.exception}"
    hist = at.session_state["agent_chat_history"]
    assert len(hist) >= 2 and "April 2026" in hist[-1]["answer_md"], "Expected grounded April 2026 answer"

    # Task execution command: apply Last 7 Days + switch to Bar graph
    at.chat_input[0].set_value("Last 7 days ka filter lagao aur bar graph kar do").run()
    assert not at.exception, f"Test 12c exceptions: {at.exception}"
    assert at.sidebar.selectbox(key="date_range_preset_select").value == "Last 7 Days"
    assert at.session_state["agent_default_chart_type"] == "📊 Bar"

    # Instant Report export task via chatbot
    at.chat_input[0].set_value("Current data ki Excel report export kro").run()
    assert not at.exception, f"Test 12d exceptions: {at.exception}"
    assert at.session_state["agent_chat_history"][-1].get("download_bytes") is not None

    # Navigate & reset via chatbot command
    at.chat_input[0].set_value("Sab filters reset kar do aur Google Search open kro").run()
    assert not at.exception, f"Test 12e exceptions: {at.exception}"
    assert at.sidebar.radio[0].value == "Google Search"
    assert at.sidebar.selectbox(key="date_range_preset_select").value == "Last 28 Days"

    # Sticky bottom-right Ask Dashboard AI floating widget test on Google Search page
    fab_btns = [b for b in at.button if b.key == "sticky_ai_fab"]
    assert len(fab_btns) == 1, "Expected sticky_ai_fab button on Google Search page!"
    fab_btns[0].click().run()
    assert not at.exception, f"Test 12f sticky open exceptions: {at.exception}"
    assert at.session_state["sticky_ai_open"] is True

    # Submit query inside sticky chat panel and ensure panel remains open with answer
    at.text_input(key="sticky_ai_input").set_value("Show top 5 sections by clicks")
    sticky_submit_btns = [b for b in at.button if "➤" in b.label]
    assert len(sticky_submit_btns) >= 1, "Expected send button inside sticky_ai_form!"
    sticky_submit_btns[0].click().run()
    assert not at.exception, f"Test 12g sticky submit exceptions: {at.exception}"
    assert at.session_state["sticky_ai_open"] is True
    assert "Top 5 Sections" in at.session_state["agent_chat_history"][-1]["answer_md"]

    # Close sticky panel cleanly
    close_btns = [b for b in at.button if b.key == "sticky_ai_close"]
    assert len(close_btns) == 1
    close_btns[0].click().run()
    assert not at.exception, f"Test 12h sticky close exceptions: {at.exception}"
    assert at.session_state["sticky_ai_open"] is False

    # Open AI Assistant from Google Search, then click X Close to return cleanly to Google Search
    at.sidebar.radio[0].set_value("🤖 AI Assistant").run()
    full_close_btns = [b for b in at.button if b.key == "ai_close_full_tab_btn"]
    assert len(full_close_btns) == 1, "Expected ai_close_full_tab_btn X button inside full AI tab!"
    full_close_btns[0].click().run()
    assert not at.exception, f"Test 12i full tab close exceptions: {at.exception}"
    assert at.sidebar.radio[0].value == "Google Search"
    print("Test 12 PASSED! (AI Agent full tab + X Close + Sticky Floating Ask Dashboard AI panel verified)")

    print("\n==========================================")
    print("ALL 12 COMPREHENSIVE TESTS PASSED WITH 0 ERRORS!")
    print("==========================================")
    return True


if __name__ == "__main__":
    success = run_tests()
    sys.exit(0 if success else 1)
