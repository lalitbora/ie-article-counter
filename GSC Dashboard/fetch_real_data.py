import os
import sys
from datetime import datetime, timedelta

current_dir = os.path.dirname(os.path.abspath(__file__))
if current_dir not in sys.path:
    sys.path.insert(0, current_dir)

from modules.gsc_api import get_active_session, fetch_full_exact_gsc_dataset
from modules.data_loader import clean_and_standardize_data

csv_path = os.path.join(current_dir, "data", "sample_gsc_data.csv")
xlsx_path = os.path.join(current_dir, "data", "sample_gsc_data.xlsx")

token, profile, err = get_active_session()
if not token:
    print(f"ERROR: Active OAuth session not found or expired ({err}).")
    sys.exit(1)

end_dt = datetime.now() - timedelta(days=2)
start_dt = end_dt - timedelta(days=486)
start_str = start_dt.strftime("%Y-%m-%d")
end_str = end_dt.strftime("%Y-%m-%d")

print(f"Fetching exact 16-month live GSC data for {start_str} to {end_str} as {profile.get('email')}...")
raw_df, fetch_err = fetch_full_exact_gsc_dataset(
    site_url="https://indianexpress.com/",
    access_token=token,
    start_date=start_str,
    end_date=end_str,
    channels=["Google Search", "Google Discover", "Google News"],
    client_email=profile.get("email", "")
)

if fetch_err or raw_df is None or raw_df.empty:
    print(f"ERROR fetching dataset: {fetch_err}")
    sys.exit(1)

cleaned_df = clean_and_standardize_data(raw_df)
cleaned_df.to_csv(csv_path, index=False)
try:
    cleaned_df.to_excel(xlsx_path, index=False)
except Exception as ex:
    print(f"Warning: Excel export skipped ({ex})")

print("SUCCESS: Updated 16-month live GSC dataset!")
print(cleaned_df.groupby("Channel")["Date"].agg(["min", "max", "nunique", "count"]))
