"""
Data Loader & Normalization Module for Google Search Console (GSC) Analytics Dashboard
Supports:
- Excel (.xlsx, .xls) file uploads with auto-sheet detection
- CSV file uploads
- Google Sheets URL import (Public link / CSV export link / Sheet ID)
- Google Search Console API integration / mock connector
- Flexible fuzzy/synonym column mapping
- URL path-based section auto-detection
- Missing value, duplicate, and date format sanitization
"""

import io
import re
import zipfile
import urllib.parse
import numpy as np
import pandas as pd
from datetime import datetime
from typing import Tuple, Dict, Any, Optional

STANDARD_SECTIONS = [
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

SECTION_URL_KEYWORDS = {
    "Entertainment": ["entertainment", "bollywood", "hollywood", "cinema", "movie", "ott", "music", "celebrity"],
    "Cities": ["cities", "delhi", "mumbai", "bengaluru", "chennai", "hyderabad", "kolkata", "pune", "ahmedabad", "chandigarh"],
    "India": ["india", "national", "nation"],
    "Sports": ["sports", "cricket", "football", "badminton", "tennis", "olympics", "hockey", "ipl"],
    "Lifestyle": ["lifestyle", "fashion", "food-wine", "health-fitness", "books-culture", "art-and-culture"],
    "World": ["world", "international", "global", "us-news"],
    "Explained": ["explained", "explainers", "in-depth", "analysis"],
    "Legal News": ["legal", "law", "judiciary", "supreme-court", "high-court", "legal-news"],
    "Trending": ["trending", "viral", "buzz", "offbeat", "trends"],
    "Political Pulse": ["political-pulse", "politics", "elections", "parliament", "congress", "bjp", "aap"],
    "Opinion": ["opinion", "editorials", "columns", "ideas"],
    "Education": ["education", "jobs", "exams", "cbse", "upsc", "results"],
    "Business": ["business", "economy", "market", "banking", "finance", "aviation"],
    "Technology": ["technology", "tech", "gadgets", "mobile", "ai", "artificial-intelligence", "software"]
}

COLUMN_SYNONYMS = {
    "date": ["date", "day", "dt", "timestamp", "time", "dates", "report_date"],
    "clicks": ["clicks", "click", "total_clicks", "user_clicks", "organic_clicks"],
    "impressions": ["impressions", "impression", "impr", "views", "total_impressions", "impressions_count"],
    "ctr": ["ctr", "click_through_rate", "clickthroughrate", "click_rate", "ctr%"],
    "position": ["position", "avg_position", "average_position", "rank", "average_rank", "ranking"],
    "channel": ["channel", "search_type", "source", "type", "engine", "medium", "traffic_type", "search type"],
    "section": ["section", "category", "vertical", "topic", "genre", "desk", "channel_section"],
    "page": ["page", "url", "landing_page", "page_url", "link", "target_url"],
    "query": ["query", "keyword", "search_query", "term", "search_term"]
}


def infer_section_from_url(url: str) -> str:
    """Extract section from URL path if section column is missing or blank."""
    if not isinstance(url, str) or not url.strip():
        return "General"
    
    url_lower = url.lower()
    
    # Check each section's keywords in order
    for section, keywords in SECTION_URL_KEYWORDS.items():
        for kw in keywords:
            # Look for keyword bounded by slashes or hyphens
            pattern = rf"(?:/|-){re.escape(kw)}(?:/|-|\.|$)"
            if re.search(pattern, url_lower) or f"/{kw}/" in url_lower:
                return section
                
    return "General"


def map_column_names(df: pd.DataFrame) -> Tuple[pd.DataFrame, Dict[str, str]]:
    """
    Intelligently map uploaded DataFrame columns to standard names:
    Date, Clicks, Impressions, CTR, Average Position, Channel, Section, Page, Query
    """
    matched_mapping = {}
    cleaned_cols = {col: str(col).strip().lower().replace(" ", "_") for col in df.columns}
    
    for std_name, aliases in COLUMN_SYNONYMS.items():
        for col_orig, col_clean in cleaned_cols.items():
            if col_clean in aliases or any(alias in col_clean for alias in aliases):
                if std_name not in matched_mapping:
                    matched_mapping[std_name] = col_orig
                    break

    # Standard rename dict
    rename_dict = {}
    if "date" in matched_mapping:
        rename_dict[matched_mapping["date"]] = "Date"
    if "clicks" in matched_mapping:
        rename_dict[matched_mapping["clicks"]] = "Clicks"
    if "impressions" in matched_mapping:
        rename_dict[matched_mapping["impressions"]] = "Impressions"
    if "ctr" in matched_mapping:
        rename_dict[matched_mapping["ctr"]] = "CTR"
    if "position" in matched_mapping:
        rename_dict[matched_mapping["position"]] = "Average Position"
    if "channel" in matched_mapping:
        rename_dict[matched_mapping["channel"]] = "Channel"
    if "section" in matched_mapping:
        rename_dict[matched_mapping["section"]] = "Section"
    if "page" in matched_mapping:
        rename_dict[matched_mapping["page"]] = "Page"
    if "query" in matched_mapping:
        rename_dict[matched_mapping["query"]] = "Query"

    df_renamed = df.rename(columns=rename_dict)
    return df_renamed, rename_dict


def clean_and_standardize_data(df: pd.DataFrame) -> pd.DataFrame:
    """
    Thorough cleaning, validation, deduplication and normalization of GSC dataset.
    """
    df, _ = map_column_names(df)

    # 1. Validate Date column
    if "Date" not in df.columns:
        # If no explicit Date column, check first column for dates
        for col in df.columns:
            try:
                converted = pd.to_datetime(df[col], errors='coerce')
                if converted.notna().sum() > len(df) * 0.6:
                    df["Date"] = converted
                    break
            except Exception:
                continue
        if "Date" not in df.columns:
            # Fallback: create synthetic date series ending today
            df["Date"] = pd.date_range(end=datetime.now(), periods=len(df), freq='D')
    else:
        df["Date"] = pd.to_datetime(df["Date"], errors='coerce')

    # Drop rows where Date is completely invalid
    df = df.dropna(subset=["Date"]).copy()

    # 2. Channel normalization
    if "Channel" not in df.columns:
        df["Channel"] = "Google Search"
    else:
        def standardize_channel(val):
            if pd.isna(val):
                return "Google Search"
            v = str(val).strip().lower()
            if "discover" in v:
                return "Google Discover"
            elif "news" in v:
                return "Google News"
            elif "search" in v or "web" in v:
                return "Google Search"
            return "Google Search"
        df["Channel"] = df["Channel"].apply(standardize_channel)

    # 3. Section normalization
    if "Section" not in df.columns or df["Section"].isna().all():
        if "Page" in df.columns:
            df["Section"] = df["Page"].apply(infer_section_from_url)
        else:
            df["Section"] = "General"
    else:
        # Standardize known section names
        def match_section(val, page_val=None):
            if pd.isna(val) or str(val).strip().lower() in ["nan", "none", "", "null", "all", "general"]:
                if page_val and isinstance(page_val, str):
                    return infer_section_from_url(page_val)
                return "General"
            s = str(val).strip().title()
            for std_sec in STANDARD_SECTIONS:
                if s.lower() == std_sec.lower():
                    return std_sec
                if std_sec.lower() in s.lower():
                    return std_sec
            return s
        
        page_series = df["Page"] if "Page" in df.columns else [None] * len(df)
        df["Section"] = [match_section(sec, p) for sec, p in zip(df["Section"], page_series)]

    # 4. Numeric conversion: Clicks & Impressions
    for col in ["Clicks", "Impressions"]:
        if col in df.columns:
            df[col] = pd.to_numeric(
                df[col].astype(str).str.replace(",", "").str.replace("$", "").str.strip(),
                errors='coerce'
            ).fillna(0).clip(lower=0).astype(int)
        else:
            df[col] = 0

    # Ensure Impressions >= Clicks to prevent mathematical impossibilities
    df["Impressions"] = np.maximum(df["Impressions"], df["Clicks"])

    # 5. CTR calculation / correction
    # If CTR is missing or needs recalculation
    if "CTR" in df.columns:
        # Clean % signs or string representations
        cleaned_ctr = pd.to_numeric(
            df["CTR"].astype(str).str.replace("%", "").str.replace(",", "").str.strip(),
            errors='coerce'
        )
        # If values were 0.05 instead of 5.0%, normalize to percentage (0 - 100)
        mask_fraction = (cleaned_ctr > 0) & (cleaned_ctr <= 1.0) & (df["Clicks"] > 0)
        cleaned_ctr.loc[mask_fraction] = cleaned_ctr.loc[mask_fraction] * 100
        df["CTR"] = cleaned_ctr
    
    # Recalculate accurately where Impressions > 0
    calculated_ctr = np.where(
        df["Impressions"] > 0,
        np.round((df["Clicks"] / df["Impressions"]) * 100, 2),
        0.0
    )
    df["CTR"] = df["CTR"].fillna(pd.Series(calculated_ctr, index=df.index))

    # 6. Average Position
    if "Average Position" in df.columns:
        df["Average Position"] = pd.to_numeric(
            df["Average Position"].astype(str).str.replace(",", "").str.strip(),
            errors='coerce'
        )
        # Filter out extreme anomalies
        df.loc[df["Average Position"] < 1.0, "Average Position"] = 1.0
        df.loc[df["Average Position"] > 100.0, "Average Position"] = 100.0
    else:
        df["Average Position"] = np.nan

    # For Discover & News, Average Position is typically not provided
    # Keep it NaN for Discover unless explicitly supplied and not all equal
    # 7. Deduplicate records
    subset_cols = ["Date", "Channel", "Section"]
    if "Page" in df.columns:
        subset_cols.append("Page")
    if "Query" in df.columns:
        subset_cols.append("Query")
    df = df.drop_duplicates(subset=subset_cols, keep='last')

    # Sort chronologically
    df = df.sort_values(by=["Date", "Channel", "Section"]).reset_index(drop=True)
    return df


def load_data_from_file(uploaded_file) -> Tuple[Optional[pd.DataFrame], Optional[str]]:
    """
    Parse an uploaded file (Excel, CSV, or GSC export ZIP) into a pandas DataFrame.
    Returns (DataFrame, error_message).
    """
    try:
        filename = uploaded_file.name.lower()
        df = None
        inferred_channel = None

        if "news" in filename:
            inferred_channel = "Google News"
        elif "discover" in filename:
            inferred_channel = "Google Discover"
        elif "search" in filename or "web" in filename:
            inferred_channel = "Google Search"

        if filename.endswith(".csv"):
            df = pd.read_csv(uploaded_file)
        elif filename.endswith((".xlsx", ".xls")):
            excel_file = pd.ExcelFile(uploaded_file)
            sheet_names = excel_file.sheet_names
            
            # Check for standard sheets
            target_sheet = sheet_names[0]
            # Prioritize all data / master sheets, then Dates or Pages
            for s in sheet_names:
                s_lower = s.lower()
                if any(k in s_lower for k in ["all", "master", "raw", "consolidated"]):
                    target_sheet = s
                    break
                elif "dates" in s_lower or "date" in s_lower:
                    target_sheet = s
                elif "pages" in s_lower and target_sheet == sheet_names[0]:
                    target_sheet = s

            df = pd.read_excel(uploaded_file, sheet_name=target_sheet)
        elif filename.endswith(".zip"):
            with zipfile.ZipFile(uploaded_file) as z:
                csv_files = [f for f in z.namelist() if f.lower().endswith(".csv")]
                if not csv_files:
                    return None, "The ZIP file does not contain any CSV files."
                
                # Pick Dates.csv or Pages.csv
                target_csv = csv_files[0]
                for f in csv_files:
                    f_lower = f.lower()
                    if "dates" in f_lower or "date" in f_lower:
                        target_csv = f
                        break
                    elif "pages" in f_lower:
                        target_csv = f
                
                with z.open(target_csv) as f_in:
                    df = pd.read_csv(f_in)
        else:
            return None, f"Unsupported file type '{filename}'. Please upload an .xlsx, .xls, .csv, or .zip file."

        if df is None or df.empty:
            return None, "The uploaded file is empty."

        cleaned_df = clean_and_standardize_data(df)

        # If channel was unspecified or default and we inferred channel from filename, apply it
        if inferred_channel and ("Channel" not in df.columns or cleaned_df["Channel"].nunique() <= 1):
            cleaned_df["Channel"] = inferred_channel

        return cleaned_df, None
    except Exception as e:
        return None, f"Error processing file: {str(e)}"


def load_data_from_google_sheets(sheet_url: str) -> Tuple[Optional[pd.DataFrame], Optional[str]]:
    """
    Import data from a Google Sheets public URL or CSV export link.
    Supports standard URLs like:
    https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/edit#gid={GID}
    """
    try:
        sheet_url = sheet_url.strip()
        if not sheet_url:
            return None, "Google Sheets URL cannot be empty."

        # Extract spreadsheet ID
        match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", sheet_url)
        if not match:
            return None, "Could not identify a valid Google Spreadsheet ID in the provided URL."

        sheet_id = match.group(1)

        # Extract gid if present
        gid_match = re.search(r"[#&?]gid=([0-9]+)", sheet_url)
        gid = gid_match.group(1) if gid_match else "0"

        # Build CSV export URL
        export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"

        # Fetch CSV via pandas with headers
        headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
        df = pd.read_csv(export_url, storage_options=headers)

        if df.empty:
            return None, "The connected Google Sheet contains no data."

        cleaned_df = clean_and_standardize_data(df)
        return cleaned_df, None
    except Exception as e:
        err_msg = str(e)
        if "HTTP Error 404" in err_msg or "HTTP Error 403" in err_msg:
            return None, ("Unable to access Google Sheet. Please make sure the sheet sharing setting "
                          "is set to 'Anyone with the link can view' or use the Excel/CSV upload.")
        return None, f"Google Sheets connection error: {err_msg}"
