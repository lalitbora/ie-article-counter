"""
Sample Data Generator for Google Search Console (GSC) Analytics Dashboard
Generates realistic 90-day SEO performance data across 14 sections and 3 channels:
Google Search, Google Discover, and Google News.
"""

import os
import random
import numpy as np
import pandas as pd
from datetime import datetime, timedelta

SECTIONS = [
    "Entertainment",
    "Cities",
    "India",
    "Sports",
    "Lifestyle",
    "World",
    "Explained",
    "Legal News",
    "Trending",
    "Political Pulse",
    "Opinion",
    "Education",
    "Business",
    "Technology"
]

CHANNELS = ["Google Search", "Google Discover", "Google News"]

# Section-specific baseline click volumes and ranking profiles
SECTION_PROFILES = {
    "India": {"search_base": 18500, "discover_base": 32000, "news_base": 16000, "avg_pos": 4.1, "ctr_boost": 1.05},
    "Entertainment": {"search_base": 14000, "discover_base": 42000, "news_base": 9500, "avg_pos": 4.8, "ctr_boost": 1.15},
    "Political Pulse": {"search_base": 12500, "discover_base": 24000, "news_base": 13500, "avg_pos": 3.9, "ctr_boost": 1.10},
    "Sports": {"search_base": 13000, "discover_base": 22000, "news_base": 11000, "avg_pos": 4.5, "ctr_boost": 1.08},
    "Technology": {"search_base": 9500, "discover_base": 15000, "news_base": 5500, "avg_pos": 5.2, "ctr_boost": 0.98},
    "Explained": {"search_base": 11000, "discover_base": 18500, "news_base": 6500, "avg_pos": 3.6, "ctr_boost": 1.12},
    "Cities": {"search_base": 8500, "discover_base": 9500, "news_base": 5000, "avg_pos": 5.0, "ctr_boost": 0.95},
    "World": {"search_base": 7500, "discover_base": 8500, "news_base": 6800, "avg_pos": 5.4, "ctr_boost": 0.96},
    "Business": {"search_base": 8000, "discover_base": 7800, "news_base": 5800, "avg_pos": 4.9, "ctr_boost": 1.02},
    "Trending": {"search_base": 6200, "discover_base": 21000, "news_base": 4200, "avg_pos": 5.8, "ctr_boost": 1.22},
    "Lifestyle": {"search_base": 7000, "discover_base": 13500, "news_base": 2800, "avg_pos": 5.5, "ctr_boost": 1.04},
    "Education": {"search_base": 7200, "discover_base": 6200, "news_base": 3200, "avg_pos": 4.4, "ctr_boost": 1.00},
    "Legal News": {"search_base": 5200, "discover_base": 5800, "news_base": 4500, "avg_pos": 4.0, "ctr_boost": 1.03},
    "Opinion": {"search_base": 3800, "discover_base": 5200, "news_base": 2600, "avg_pos": 4.7, "ctr_boost": 0.94}
}

SAMPLE_TOPICS = {
    "India": ["delhi air pollution news", "cyclone warning coast", "cabinet decisions today", "railway safety audit", "parliament winter session"],
    "Entertainment": ["box office collection weekend", "celebrity wedding photos", "ott release schedule", "cannes film award", "trailer review live"],
    "Political Pulse": ["state election results analysis", "opposition rally speech", "party chief statement", "exit poll tracker", "manifesto key points"],
    "Sports": ["india vs australia live score", "ipl auction retained players", "test match day 3 highlights", "world cup qualifiers standings", "badminton open finals"],
    "Technology": ["ai smartphone review 2026", "cybersecurity advisory india", "quantum processor breakthrough", "best laptop buying guide", "whatsapp new update features"],
    "Explained": ["why rupee is stabilizing", "how lithium mining will impact economy", "understanding uniform civil code", "space mission roadmap explained", "climate summit carbon tax"],
    "Cities": ["mumbai coastal road traffic", "bengaluru metro pink line launch", "chennai monsoon forecast", "hyderabad it corridor expansion", "kolkata tram heritage update"],
    "World": ["un security council resolution", "global crude oil price drop", "us trade tariff policy", "middle east diplomatic summit", "europe heatwave report"],
    "Business": ["rbi monetary policy repo rate", "sensex nifty today rally", "gdp growth forecast q3", "startup ipo filings update", "gst collection monthly record"],
    "Trending": ["viral optical illusion video", "supermoon tonight photo gallery", "trending memes week", "word of the year announcement", "record breaking marathon runner"],
    "Lifestyle": ["healthy high protein indian diet", "weekend road trips from delhi", "skin care routine winter", "yoga for back pain relief", "sustainable fashion guide"],
    "Education": ["jee main registration deadline", "cbse board exam date sheet", "neet pg counselling schedule", "top universities ranking india", "upsc mains result declared"],
    "Legal News": ["supreme court bail verdict", "high court ruling privacy", "new criminal laws implementation", "arbitration act amendment", "consumer court compensation ruling"],
    "Opinion": ["editorial the future of news", "guest column reforming farm policies", "opinion energy transition challenges", "counterpoint fiscal deficit target", "essay democracy and technology"]
}


def generate_sample_gsc_data(days: int = 485, end_date: datetime = None) -> pd.DataFrame:
    """
    Generate synthetic, realistic GSC performance data for news/editorial SEO.
    Default covers 485 days (~16 months), the complete historical data retention window of Google Search Console.
    """
    np.random.seed(42)
    random.seed(42)

    if end_date is None:
        end_date = datetime(2026, 11, 29)  # Sunday, Nov 29, 2026
    
    start_date = end_date - timedelta(days=days - 1)
    dates = [start_date + timedelta(days=i) for i in range(days)]

    rows = []

    for dt in dates:
        dt_str = dt.strftime("%Y-%m-%d")
        weekday = dt.weekday()  # 0=Mon, 6=Sun
        is_weekend = weekday >= 5

        # Organic search has slight weekday bias; Discover & Sports have weekend surge
        search_day_factor = 1.08 if not is_weekend else 0.88
        discover_day_factor = 0.92 if not is_weekend else 1.25
        news_day_factor = 1.05 if not is_weekend else 0.90

        # Inject realistic event spikes (e.g. Breaking news, election, viral event)
        # Nov 15: Big election/breaking news day across India & Politics
        # Nov 08: Sports cricket tournament finals
        # Oct 24: Festive surge (Diwali season)
        news_event_spike = 1.0
        sports_event_spike = 1.0
        festive_spike = 1.0

        if dt_str in ["2026-11-15", "2026-11-16"]:
            news_event_spike = 1.65
        if dt_str in ["2026-11-08", "2026-11-09"]:
            sports_event_spike = 1.85
        if dt_str in ["2026-10-24", "2026-10-25", "2026-10-26"]:
            festive_spike = 1.45

        # Also add a slight organic growth trend over the 90-day period (+12% over 3 months)
        day_index = (dt - start_date).days
        trend_factor = 1.0 + (day_index / days) * 0.12

        for section in SECTIONS:
            profile = SECTION_PROFILES[section]
            topics = SAMPLE_TOPICS.get(section, ["breaking news update"])

            # 1. Google Search
            sec_mult = 1.0
            if section in ["India", "Political Pulse"]:
                sec_mult *= news_event_spike
            elif section == "Sports":
                sec_mult *= sports_event_spike
            elif section in ["Entertainment", "Lifestyle", "Trending"]:
                sec_mult *= festive_spike

            # Natural noise
            noise = np.random.normal(1.0, 0.06)
            search_clicks = int(profile["search_base"] * search_day_factor * trend_factor * sec_mult * noise)
            search_clicks = max(150, search_clicks)
            
            # Search CTR ~ 4.5% to 7.2%
            base_ctr = np.random.uniform(0.046, 0.068) * profile["ctr_boost"]
            search_impressions = int(search_clicks / base_ctr)
            search_ctr = round((search_clicks / search_impressions) * 100, 2)
            
            # Search Average Position (realistic, inverse to section authority)
            pos_noise = np.random.normal(0, 0.25)
            search_pos = round(max(1.8, min(14.5, profile["avg_pos"] + pos_noise)), 1)

            sample_topic = random.choice(topics)
            slug = sample_topic.replace(" ", "-")

            rows.append({
                "Date": dt_str,
                "Channel": "Google Search",
                "Section": section,
                "Clicks": search_clicks,
                "Impressions": search_impressions,
                "CTR": search_ctr,
                "Average Position": search_pos,
                "Page": f"https://indianexpress.com/article/{section.lower().replace(' ', '-')}/{slug}/",
                "Query": sample_topic
            })

            # 2. Google Discover (High CTR, zero/null position in GSC)
            disc_noise = np.random.normal(1.0, 0.14)  # Discover is more volatile
            disc_clicks = int(profile["discover_base"] * discover_day_factor * trend_factor * sec_mult * disc_noise)
            disc_clicks = max(100, disc_clicks)
            
            # Discover CTR ~ 8.5% to 14.5%
            disc_ctr_rate = np.random.uniform(0.088, 0.138) * profile["ctr_boost"]
            disc_impressions = int(disc_clicks / disc_ctr_rate)
            disc_ctr = round((disc_clicks / disc_impressions) * 100, 2)

            rows.append({
                "Date": dt_str,
                "Channel": "Google Discover",
                "Section": section,
                "Clicks": disc_clicks,
                "Impressions": disc_impressions,
                "CTR": disc_ctr,
                "Average Position": np.nan,  # Discover doesn't report position in GSC
                "Page": f"https://indianexpress.com/article/{section.lower().replace(' ', '-')}/{slug}/",
                "Query": ""  # Discover has no queries in GSC
            })

            # 3. Google News (High burstiness, no position)
            news_noise = np.random.normal(1.0, 0.11)
            news_clicks = int(profile["news_base"] * news_day_factor * trend_factor * sec_mult * news_noise)
            news_clicks = max(80, news_clicks)

            # News CTR ~ 5.5% to 9.5%
            news_ctr_rate = np.random.uniform(0.055, 0.088) * profile["ctr_boost"]
            news_impressions = int(news_clicks / news_ctr_rate)
            news_ctr = round((news_clicks / news_impressions) * 100, 2)

            rows.append({
                "Date": dt_str,
                "Channel": "Google News",
                "Section": section,
                "Clicks": news_clicks,
                "Impressions": news_impressions,
                "CTR": news_ctr,
                "Average Position": np.nan,  # News doesn't report position in GSC
                "Page": f"https://indianexpress.com/article/{section.lower().replace(' ', '-')}/{slug}/",
                "Query": sample_topic
            })

    df = pd.DataFrame(rows)
    df["Date"] = pd.to_datetime(df["Date"])
    return df


def save_sample_data_files(df: pd.DataFrame, output_dir: str):
    """
    Export sample dataset to Excel (.xlsx) with multi-sheets and CSV (.csv).
    """
    os.makedirs(output_dir, exist_ok=True)
    csv_path = os.path.join(output_dir, "sample_gsc_data.csv")
    excel_path = os.path.join(output_dir, "sample_gsc_data.xlsx")

    # CSV Export
    df_export = df.copy()
    df_export["Date"] = df_export["Date"].dt.strftime("%Y-%m-%d")
    df_export.to_csv(csv_path, index=False)

    # Multi-tab Excel Export
    with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
        # Sheet 1: Master Raw Data
        df_export.to_excel(writer, sheet_name="All Channels Raw Data", index=False)
        
        # Sheet 2: Google Search
        search_df = df_export[df_export["Channel"] == "Google Search"]
        search_df.to_excel(writer, sheet_name="Google Search", index=False)
        
        # Sheet 3: Google Discover
        disc_df = df_export[df_export["Channel"] == "Google Discover"]
        disc_df.to_excel(writer, sheet_name="Google Discover", index=False)
        
        # Sheet 4: Google News
        news_df = df_export[df_export["Channel"] == "Google News"]
        news_df.to_excel(writer, sheet_name="Google News", index=False)

        # Sheet 5: Section Aggregated Summary
        sec_agg = df.groupby("Section").agg(
            Total_Clicks=("Clicks", "sum"),
            Total_Impressions=("Impressions", "sum")
        ).reset_index()
        sec_agg["CTR (%)"] = round((sec_agg["Total_Clicks"] / sec_agg["Total_Impressions"]) * 100, 2)
        
        # Weighted average position for Search
        search_sec = df[df["Channel"] == "Google Search"].groupby("Section").apply(
            lambda g: round((g["Average Position"] * g["Impressions"]).sum() / g["Impressions"].sum(), 2)
            if g["Impressions"].sum() > 0 else np.nan,
            include_groups=False
        ).reset_index(name="Avg Search Position")
        
        sec_summary = pd.merge(sec_agg, search_sec, on="Section", how="left")
        sec_summary.sort_values(by="Total_Clicks", ascending=False).to_excel(
            writer, sheet_name="Section Performance Summary", index=False
        )

    print(f"Generated sample datasets successfully:\n - {csv_path}\n - {excel_path}")


if __name__ == "__main__":
    current_dir = os.path.dirname(os.path.abspath(__file__))
    data_dir = os.path.abspath(os.path.join(current_dir, "..", "data"))
    df = generate_sample_gsc_data(days=485)
    save_sample_data_files(df, data_dir)
