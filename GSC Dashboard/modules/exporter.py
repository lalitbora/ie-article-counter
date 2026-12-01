"""
Data Export & Google Sheets Integration Module
Generates:
- Premium formatted multi-tab Excel workbooks (.xlsx) with styled headers, custom number formatting, and auto-fit columns.
- Standard CSV files for instant download or 1-click Google Sheets import.
- Individual reports for Search, Discover, News, Sections, and filtered slices.
- Direct Google Sheets integration (via gspread / service account authorization or Google Sheets Web URL creation).
"""

import io
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import numpy as np
from datetime import datetime
from typing import Dict, Any, Optional, Tuple


def style_excel_worksheet(ws, title: str):
    """
    Applies professional corporate typography, colors, borders, and column widths to an openpyxl worksheet.
    Highly optimized for fast export even with thousands of rows.
    """
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=10, color="1F2937")
    stripe_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    thin_border = Border(
        left=Side(style='thin', color='E2E8F0'),
        right=Side(style='thin', color='E2E8F0'),
        top=Side(style='thin', color='E2E8F0'),
        bottom=Side(style='thin', color='E2E8F0')
    )

    max_col = ws.max_column
    max_row = ws.max_row

    # Format header row
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[1].height = 28

    # If small summary table (e.g. Executive Summary, Section Leaderboard), format all rows
    if max_row <= 200:
        for row_idx in range(2, max_row + 1):
            ws.row_dimensions[row_idx].height = 20
            is_even = (row_idx % 2 == 0)
            row_fill = stripe_fill if is_even else white_fill

            for col_idx in range(1, max_col + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = data_font
                cell.fill = row_fill
                cell.border = thin_border

                header_val = str(ws.cell(row=1, column=col_idx).value or "").lower()
                val = cell.value

                if isinstance(val, (int, float, np.number)):
                    if "click" in header_val or "impr" in header_val:
                        cell.number_format = "#,##0"
                    elif "ctr" in header_val or "%" in header_val or "rate" in header_val or "growth" in header_val:
                        cell.number_format = "0.00"
                    elif "pos" in header_val or "rank" in header_val:
                        cell.number_format = "0.0"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
    else:
        # Fast path for large datasets: sample first 30 rows for widths and format header
        for row_idx in range(2, min(max_row + 1, 50)):
            ws.row_dimensions[row_idx].height = 19

    # Auto-adjust column widths (sample top 40 rows for blazing speed)
    sample_rows = min(max_row + 1, 40)
    for col_idx in range(1, max_col + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, sample_rows):
            val_str = str(ws.cell(row=row_idx, column=col_idx).value or "")
            if len(val_str) > max_len:
                max_len = len(val_str)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)



def generate_master_excel_workbook(
    raw_df: pd.DataFrame,
    filtered_df: pd.DataFrame,
    sec_summary_df: pd.DataFrame,
    exec_summary: Dict[str, Any]
) -> io.BytesIO:
    """
    Creates an enterprise multi-sheet Excel (.xlsx) workbook containing:
    1. Executive Summary
    2. Section Performance
    3. Google Search
    4. Google Discover
    5. Google News
    6. Filtered Dataset
    """
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # Sheet 1: Executive Summary
        exec_rows = []
        exec_rows.append({"Category": "Headline", "Details": exec_summary.get("headline", "SEO Executive Summary")})
        for idx, bullet in enumerate(exec_summary.get("bullets", []), 1):
            clean_bullet = re.sub(r"\*\*", "", bullet)
            exec_rows.append({"Category": f"Key Finding #{idx}", "Details": clean_bullet})
        for idx, rec in enumerate(exec_summary.get("recommendations", []), 1):
            clean_rec = re.sub(r"\*\*", "", rec)
            exec_rows.append({"Category": f"Strategic Action #{idx}", "Details": clean_rec})
        
        exec_df = pd.DataFrame(exec_rows)
        exec_df.to_excel(writer, sheet_name="Executive Summary", index=False)

        # Sheet 2: Section Performance Leaderboard
        if not sec_summary_df.empty:
            sec_export = sec_summary_df.copy()
            sec_export.to_excel(writer, sheet_name="Section Performance", index=False)

        # Sheet 3: Google Search
        search_df = raw_df[raw_df["Channel"] == "Google Search"].copy()
        if not search_df.empty:
            search_df["Date"] = pd.to_datetime(search_df["Date"]).dt.strftime("%Y-%m-%d")
            search_df.to_excel(writer, sheet_name="Google Search", index=False)

        # Sheet 4: Google Discover
        disc_df = raw_df[raw_df["Channel"] == "Google Discover"].copy()
        if not disc_df.empty:
            disc_df["Date"] = pd.to_datetime(disc_df["Date"]).dt.strftime("%Y-%m-%d")
            disc_df.to_excel(writer, sheet_name="Google Discover", index=False)

        # Sheet 5: Google News
        news_df = raw_df[raw_df["Channel"] == "Google News"].copy()
        if not news_df.empty:
            news_df["Date"] = pd.to_datetime(news_df["Date"]).dt.strftime("%Y-%m-%d")
            news_df.to_excel(writer, sheet_name="Google News", index=False)

        # Sheet 6: Filtered Active View
        if not filtered_df.empty:
            filt_export = filtered_df.copy()
            filt_export["Date"] = pd.to_datetime(filt_export["Date"]).dt.strftime("%Y-%m-%d")
            filt_export.to_excel(writer, sheet_name="Active Filtered Data", index=False)

    # Re-open in openpyxl to apply custom formatting
    output.seek(0)
    wb = openpyxl.load_workbook(output)

    for sheetname in wb.sheetnames:
        ws = wb[sheetname]
        style_excel_worksheet(ws, sheetname)

    styled_output = io.BytesIO()
    wb.save(styled_output)
    styled_output.seek(0)
    return styled_output


def generate_single_report_excel(df: pd.DataFrame, sheet_name: str = "Report") -> io.BytesIO:
    """Generate a single formatted Excel sheet in memory."""
    output = io.BytesIO()
    df_copy = df.copy()
    if "Date" in df_copy.columns:
        df_copy["Date"] = pd.to_datetime(df_copy["Date"]).dt.strftime("%Y-%m-%d")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_copy.to_excel(writer, sheet_name=sheet_name[:31], index=False)

    output.seek(0)
    wb = openpyxl.load_workbook(output)
    ws = wb.active
    style_excel_worksheet(ws, sheet_name)

    final_output = io.BytesIO()
    wb.save(final_output)
    final_output.seek(0)
    return final_output


def export_dataframe_to_csv(df: pd.DataFrame) -> str:
    """Format dataframe as standard UTF-8 CSV string."""
    df_copy = df.copy()
    if "Date" in df_copy.columns:
        df_copy["Date"] = pd.to_datetime(df_copy["Date"]).dt.strftime("%Y-%m-%d")
    return df_copy.to_csv(index=False)


def export_to_google_sheet_via_gspread(
    df: pd.DataFrame,
    sheet_title: str,
    credentials_dict_or_path: Any
) -> Tuple[bool, str]:
    """
    Directly creates or updates a Google Sheet in user's account using Google service account credentials.
    Returns (success, message_or_url).
    """
    try:
        import gspread
        from google.oauth2.service_account import Credentials

        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive"
        ]

        if isinstance(credentials_dict_or_path, str):
            creds = Credentials.from_service_account_file(credentials_dict_or_path, scopes=scopes)
        elif isinstance(credentials_dict_or_path, dict):
            creds = Credentials.from_service_account_info(credentials_dict_or_path, scopes=scopes)
        else:
            return False, "Invalid credentials format. Must be JSON dict or file path."

        client = gspread.authorize(creds)
        spreadsheet = client.create(sheet_title)
        
        # Prepare data
        df_copy = df.copy()
        if "Date" in df_copy.columns:
            df_copy["Date"] = pd.to_datetime(df_copy["Date"]).dt.strftime("%Y-%m-%d")
        
        # Convert NaN to empty string for Google Sheets compatibility
        df_copy = df_copy.fillna("")
        
        ws = spreadsheet.sheet1
        ws.update([df_copy.columns.values.tolist()] + df_copy.values.tolist())

        url = f"https://docs.google.com/spreadsheets/d/{spreadsheet.id}/edit"
        return True, url
    except Exception as e:
        return False, f"Google Sheets Export Failed: {str(e)}"
