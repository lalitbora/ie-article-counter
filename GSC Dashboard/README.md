# Google Search Console (GSC) Enterprise Analytics Dashboard

A modern, enterprise-grade SEO analytics dashboard built for editorial and SEO management teams. It monitors **Google Search**, **Google Discover**, and **Google News** performance alongside **14 website sections**, with daily, weekly, and monthly tracking, period-over-period growth comparisons, anomaly detection, and automated exports.

---

## 🌟 Key Features

### 1. Unified Multi-Channel Tracking
- **Google Search**: Tracks Total Clicks, Total Impressions, Click-Through Rate (CTR), and Weighted Average Position with rank inversion.
- **Google Discover**: Feed and visual content tracking with engagement spikes and weekend surges. (No position, matching native GSC behavior).
- **Google News**: Top Stories and editorial performance monitoring across breaking news verticals.
- **Distinct Visual Themes**:
  - 🔍 **Google Search**: Classic Google Blue (`#1A73E8`)
  - 🧭 **Google Discover**: Warm Amber / Tangerine (`#FF7043`)
  - 📰 **Google News**: Emerald Green (`#0F9D58`)

### 2. Deep Section-Wise Performance Analysis (14 Verticals)
Individual performance reports and cross-comparisons across all 14 website sections:
1. **Entertainment**
2. **Cities**
3. **India**
4. **Sports**
5. **Lifestyle**
6. **World**
7. **Explained**
8. **Legal News**
9. **Trending**
10. **Political Pulse**
11. **Opinion**
12. **Education**
13. **Business**
14. **Technology**

- **Master Section Leaderboard**: Ranks sections by clicks, impressions, CTR, average search position, share of site traffic, and 14-day velocity.
- **Visual Analytics**:
  - Horizontal volume ranking charts
  - Diverging growth vs decline velocity bars
  - CTR vs Average Position efficiency bubble scatter plot (bubble size = clicks)
  - Stacked channel composition per vertical (Search vs Discover vs News split)
- **Individual Section Drill-Down**: Deep dive into any section's daily/weekly/monthly trends and metrics.

### 3. Mathematically Sound SEO Metrics
- **Overall CTR**:
  $$\text{CTR} = \frac{\sum \text{Clicks}}{\sum \text{Impressions}} \times 100\%$$
  *(Avoids the common flaw of averaging CTR percentages).*
- **Weighted Average Position**:
  $$\text{Avg Position} = \frac{\sum (\text{Position} \times \text{Impressions})}{\sum \text{Impressions}}$$
  *(Weighted by search impressions so high-volume queries dictate true average rank).*

### 4. Advanced Comparative Intelligence & Anomaly Detection
- **Period-over-Period Comparisons**:
  - Current Week vs Previous Week (WoW) with percentage deltas and colored badges
  - Current Month vs Previous Month (MoM)
- **Automated Anomaly Detection**:
  - **Traffic Drops Alert**: Identifies dates where clicks fell >18% below the 7-day rolling average.
  - **Traffic Spikes / Viral Surges**: Flags viral events exceeding >22% above normal momentum.
- **Executive Management Summary**: Auto-generated management takeaways with key traffic drivers, fastest growing verticals, lagging sections, and strategic action recommendations.

### 5. Multi-Source Data Ingestion & Auto-Mapping
- **Excel & CSV Uploads**: Accepts `.xlsx`, `.xls`, and `.csv` files.
- **Smart Column Detection**: Automatically detects column aliases (`date`, `day`, `click`, `impression`, `views`, `ctr`, `rank`, `source`, `category`, `landing_page`, etc.).
- **URL Path Auto-Extraction**: Automatically extracts and assigns sections from URL paths (e.g. `/entertainment/...`, `/india/...`, `/politics/...`) if section names are missing or blank.
- **Google Sheets Cloud Sync**: Connects directly via public Google Sheets URL or CSV export link.
- **Google Search Console API Ready**: UI connector ready for Google Service Account credentials or OAuth sync.

### 6. Enterprise Multi-Tab Excel & CSV Export Hub
- **Complete Dashboard Excel Workbook (`.xlsx`)**: Generates a formatted 6-sheet workbook with styled headers, alternating rows, custom number formatting (`#,##0`, `0.00%`, `0.0`), and auto-fitted column widths:
  1. *Executive Summary*
  2. *Section Leaderboard*
  3. *Google Search Performance*
  4. *Google Discover Performance*
  5. *Google News Performance*
  6. *Active Filtered Dataset*
- **Google Sheets Export**: Formatted CSV optimized for 1-click import into Google Sheets.
- **Individual Channel Reports**: One-click Excel & CSV downloads for Search, Discover, News, Sections, and Filtered Views.

---

## 🚀 Quick Start Guide

### Launching the Dashboard (One-Click)
Double-click either of the batch launcher files:
- **`run_gsc_dashboard.bat`** (located in the workspace root `IE Script/`)
- **`run_dashboard.bat`** (located inside `GSC Dashboard/`)

Or from PowerShell / Terminal:
```bash
cd "c:\Users\user\Desktop\IE Script\GSC Dashboard"
python -m streamlit run app.py
```
The dashboard will open automatically in your browser at `http://localhost:8501`.

---

## 📂 Project Structure

```text
GSC Dashboard/
├── app.py                      # Main Streamlit dashboard application
├── run_dashboard.bat           # 1-click Windows batch launcher
├── requirements.txt            # Python dependencies
├── README.md                   # Complete documentation
├── .streamlit/
│   └── config.toml             # Custom theme and server settings
├── data/
│   ├── sample_gsc_data.csv     # 90-day realistic sample dataset (3,780 rows)
│   └── sample_gsc_data.xlsx    # Pre-formatted Excel reference template
└── modules/
    ├── __init__.py             # Python package marker
    ├── data_loader.py          # Data ingestion, sanitization & URL section detection
    ├── analytics.py            # Aggregations, WoW/MoM, anomalies & executive summary
    ├── charts.py               # Plotly interactive visualizations & color palettes
    ├── exporter.py             # OpenPyXL styled multi-tab Excel & CSV generator
    └── sample_data.py          # Synthetic dataset generator for 14 sections & 3 channels
```

---

## 📋 Data Schema Reference

When uploading your own files or Google Sheets, the dashboard recognizes any of the following standard column headers:

| Field | Accepted Aliases | Format / Example |
| :--- | :--- | :--- |
| **Date** | `Date`, `Day`, `dt`, `timestamp`, `time` | `YYYY-MM-DD` or standard date format |
| **Channel** | `Channel`, `search_type`, `source`, `type` | `Google Search`, `Google Discover`, `Google News` |
| **Section** | `Section`, `category`, `vertical`, `topic` | One of the 14 verticals (e.g. `India`, `Sports`, `Explained`) |
| **Clicks** | `Clicks`, `click`, `total_clicks` | Numeric integer (e.g. `12450`) |
| **Impressions**| `Impressions`, `impr`, `views` | Numeric integer (e.g. `185000`) |
| **CTR** | `CTR`, `click_through_rate`, `ctr%` | Percentage or decimal (auto-calculated if missing) |
| **Average Position**| `Average Position`, `position`, `rank` | Float (e.g. `4.2`, applicable to Search) |
| **Page** | `Page`, `url`, `landing_page`, `link` | URL string (used for section auto-detection) |
