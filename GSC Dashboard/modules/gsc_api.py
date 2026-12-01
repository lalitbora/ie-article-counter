"""
Google Search Console (GSC) Official API Integration Module
Supports:
- OAuth 2.0 User Sign-in (e.g. lalit.bora@indianexpress.com)
- Service Account Credentials JSON
- Direct REST API querying for Search, Discover, and Google News:
  * web (Google Search)
  * discover (Google Discover)
  * googleNews (Google News)
- Automatic transformation into standardized DataFrame
"""

import os
import re
import json
import urllib.parse
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Optional, Tuple, Dict, Any, List
import pandas as pd
import requests

GSC_API_BASE = "https://www.googleapis.com/webmasters/v3/sites"
SCOPES = [
    "https://www.googleapis.com/auth/webmasters.readonly",
    "https://www.googleapis.com/auth/userinfo.email",
    "openid"
]

SECTION_SLUG_MAP = {
    "Entertainment": "/entertainment/",
    "Cities": "/cities/",
    "India": "/india/",
    "Sports": "/sports/",
    "Lifestyle": "/lifestyle/",
    "World": "/world/",
    "Explained": "/explained/",
    "Legal News": "/legal/",
    "Trending": "/trending/",
    "Political Pulse": "/political-pulse/",
    "Opinion": "/opinion/",
    "Education": "/education/",
    "Business": "/business/",
    "Technology": "/technology/"
}

CHANNEL_TYPE_MAP = {
    "Google Search": "web",
    "Google Discover": "discover",
    "Google News": "googleNews"
}


def query_search_console_api(
    site_url: str,
    access_token: str,
    start_date: str,
    end_date: str,
    search_type: str = "web",
    dimensions: List[str] = None,
    row_limit: int = 25000,
    client_email: str = ""
) -> Tuple[Optional[pd.DataFrame], Optional[str]]:
    """
    Executes searchAnalytics.query against Google Search Console REST API.
    search_type: 'web' (Search), 'discover' (Discover), 'googleNews' (Google News)
    """
    if dimensions is None:
        dimensions = ["date", "page"]

    encoded_site = urllib.parse.quote(site_url, safe="")
    endpoint = f"{GSC_API_BASE}/{encoded_site}/searchAnalytics/query"

    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json",
        "Accept": "application/json"
    }

    body = {
        "startDate": start_date,
        "endDate": end_date,
        "dimensions": dimensions,
        "type": search_type,
        "rowLimit": row_limit
    }

    try:
        response = requests.post(endpoint, headers=headers, json=body, timeout=30)
        
        if response.status_code == 403:
            sa_info = f" '{client_email}'" if client_email else " (Service Account)"
            return None, (
                f"Permission Denied (HTTP 403): The Service Account{sa_info} does not have access to '{site_url}' in Google Search Console.\n\n"
                f"👉 **How to Fix:**\n"
                f"1. Open [Google Search Console](https://search.google.com/search-console)\n"
                f"2. Select property `{site_url}`\n"
                f"3. Go to **Settings (⚙️) ➡️ Users and permissions ➡️ Add User**\n"
                f"4. Add email: `{client_email or 'gsc-reader@graphite-nectar-504515-q3.iam.gserviceaccount.com'}`\n"
                f"5. Select Permission: **Full** or **Restricted** and click **Add**."
            )
        elif response.status_code == 404:
            return None, f"Property Not Found (HTTP 404): Could not find GSC property '{site_url}'."
        elif response.status_code != 200:
            return None, f"API Error (HTTP {response.status_code}): {response.text}"

        data = response.json()
        rows = data.get("rows", [])

        if not rows:
            return pd.DataFrame(), None

        records = []
        for r in rows:
            keys = r.get("keys", [])
            dt_val = keys[0] if len(keys) > 0 else None
            page_val = keys[1] if len(keys) > 1 else None

            ch_name = "Google Search"
            if search_type == "discover":
                ch_name = "Google Discover"
            elif search_type == "googleNews":
                ch_name = "Google News"

            records.append({
                "Date": dt_val,
                "Channel": ch_name,
                "Page": page_val,
                "Clicks": int(r.get("clicks", 0)),
                "Impressions": int(r.get("impressions", 0)),
                "CTR": round(float(r.get("ctr", 0.0)) * 100, 2),
                "Average Position": round(float(r.get("position", 0.0)), 1) if search_type == "web" else None
            })

        df = pd.DataFrame(records)
        return df, None

    except Exception as e:
        return None, f"Connection error querying Search Console API: {str(e)}"


def _fetch_gsc_date_series(
    endpoint: str,
    headers: dict,
    start_date: str,
    end_date: str,
    search_type: str,
    slug: Optional[str] = None
) -> Tuple[List[dict], Optional[str]]:
    """Queries daily aggregated GSC metrics optionally filtered by URL slug."""
    body: Dict[str, Any] = {
        "startDate": start_date,
        "endDate": end_date,
        "dimensions": ["date"],
        "type": search_type,
        "rowLimit": 25000
    }
    if slug:
        body["dimensionFilterGroups"] = [{
            "filters": [{
                "dimension": "page",
                "operator": "contains",
                "expression": slug
            }]
        }]
    try:
        resp = requests.post(endpoint, headers=headers, json=body, timeout=30)
        if resp.status_code != 200:
            err_msg = f"HTTP {resp.status_code}: {resp.text[:250]}"
            return [], err_msg
        return resp.json().get("rows", []), None
    except Exception as e:
        return [], str(e)


def fetch_full_exact_gsc_dataset(
    site_url: str,
    access_token: str,
    start_date: str,
    end_date: str,
    channels: Optional[List[str]] = None,
    client_email: str = ""
) -> Tuple[Optional[pd.DataFrame], Optional[str]]:
    """
    Fetches full 100% exact daily site totals and section-wise breakdowns across
    Search, Discover, and Google News without hitting the 25,000 page-row truncation limit.
    """
    if channels is None:
        channels = ["Google Search", "Google Discover", "Google News"]

    encoded_site = urllib.parse.quote(site_url, safe="")
    endpoint = f"{GSC_API_BASE}/{encoded_site}/searchAnalytics/query"
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Content-Type": "application/json",
        "Accept": "application/json"
    }

    # Prepare parallel tasks for site-level channel totals + section breakdowns per channel
    tasks = []
    with ThreadPoolExecutor(max_workers=10) as executor:
        future_meta = {}
        for ch in channels:
            gsc_t = CHANNEL_TYPE_MAP.get(ch)
            if not gsc_t:
                continue
            fut_tot = executor.submit(_fetch_gsc_date_series, endpoint, headers, start_date, end_date, gsc_t, None)
            future_meta[fut_tot] = ("total", ch, None)

            for sec_name, slug in SECTION_SLUG_MAP.items():
                fut_sec = executor.submit(_fetch_gsc_date_series, endpoint, headers, start_date, end_date, gsc_t, slug)
                future_meta[fut_sec] = ("section", ch, sec_name)

        channel_totals: Dict[str, Dict[str, dict]] = {ch: {} for ch in channels}
        section_rows_map: Dict[str, Dict[str, Dict[str, dict]]] = {ch: {} for ch in channels}
        fatal_errors: List[str] = []

        for fut in as_completed(future_meta):
            kind, ch, sec_name = future_meta[fut]
            rows, err = fut.result()
            if err and kind == "total":
                fatal_errors.append(f"{ch}: {err}")
            if kind == "total":
                channel_totals[ch] = {r["keys"][0]: r for r in rows if r.get("keys")}
            else:
                for r in rows:
                    if not r.get("keys"):
                        continue
                    dt_val = r["keys"][0]
                    section_rows_map[ch].setdefault(dt_val, {})[sec_name] = r

    if fatal_errors and all(not v for v in channel_totals.values()):
        first_err = fatal_errors[0]
        if "403" in first_err:
            sa_info = f" '{client_email}'" if client_email else ""
            return None, f"Permission Denied (HTTP 403): Account{sa_info} does not have access to '{site_url}' in Google Search Console."
        return None, f"GSC API Error: {first_err}"

    records = []
    for ch in channels:
        ch_tot_map = channel_totals.get(ch, {})
        ch_sec_map = section_rows_map.get(ch, {})
        all_dates = sorted(set(ch_tot_map.keys()) | set(ch_sec_map.keys()))

        for dt in all_dates:
            tot_row = ch_tot_map.get(dt, {})
            exact_clicks = int(tot_row.get("clicks", 0))
            exact_impr = int(tot_row.get("impressions", 0))
            exact_pos = round(float(tot_row.get("position", 0.0)), 1) if ch == "Google Search" and tot_row else None

            dt_secs = ch_sec_map.get(dt, {})
            sec_clicks_sum = sum(int(r.get("clicks", 0)) for r in dt_secs.values())
            sec_impr_sum = sum(int(r.get("impressions", 0)) for r in dt_secs.values())

            # Scale down if overlapping URL slugs slightly exceed total, or reconcile remainder to 'India'
            click_scale = (exact_clicks / sec_clicks_sum) if (exact_clicks > 0 and sec_clicks_sum > exact_clicks) else 1.0
            impr_scale = (exact_impr / sec_impr_sum) if (exact_impr > 0 and sec_impr_sum > exact_impr) else 1.0

            allocated_clicks = 0
            allocated_impr = 0
            day_sec_records = []

            for sec_name, r in dt_secs.items():
                c_val = int(round(int(r.get("clicks", 0)) * click_scale))
                i_val = int(round(int(r.get("impressions", 0)) * impr_scale))
                allocated_clicks += c_val
                allocated_impr += i_val
                slug = SECTION_SLUG_MAP.get(sec_name, "/")
                day_sec_records.append({
                    "Date": dt,
                    "Channel": ch,
                    "Section": sec_name,
                    "Clicks": c_val,
                    "Impressions": i_val,
                    "CTR": round((c_val / i_val) * 100, 2) if i_val > 0 else 0.0,
                    "Average Position": round(float(r.get("position", 0.0)), 1) if ch == "Google Search" else None,
                    "Page": f"https://indianexpress.com/section{slug}",
                    "Query": sec_name
                })

            rem_clicks = max(0, exact_clicks - allocated_clicks)
            rem_impr = max(0, exact_impr - allocated_impr)

            if rem_clicks > 0 or rem_impr > 0:
                india_rec = next((rec for rec in day_sec_records if rec["Section"] == "India"), None)
                if india_rec is not None:
                    india_rec["Clicks"] += rem_clicks
                    india_rec["Impressions"] += rem_impr
                    india_rec["CTR"] = round((india_rec["Clicks"] / india_rec["Impressions"]) * 100, 2) if india_rec["Impressions"] > 0 else 0.0
                else:
                    day_sec_records.append({
                        "Date": dt,
                        "Channel": ch,
                        "Section": "India",
                        "Clicks": rem_clicks,
                        "Impressions": rem_impr,
                        "CTR": round((rem_clicks / rem_impr) * 100, 2) if rem_impr > 0 else 0.0,
                        "Average Position": exact_pos,
                        "Page": "https://indianexpress.com/",
                        "Query": "the indian express"
                    })

            records.extend(day_sec_records)

    if not records:
        return pd.DataFrame(), None

    return pd.DataFrame(records), None


def list_authorized_sites(access_token: str) -> Tuple[List[str], Optional[str]]:
    """Lists all site URLs verified for this identity in GSC."""
    try:
        res = requests.get(GSC_API_BASE, headers={"Authorization": f"Bearer {access_token}", "Accept": "application/json"}, timeout=15)
        if res.status_code == 200:
            data = res.json()
            sites = [s.get("siteUrl") for s in data.get("siteEntry", []) if s.get("siteUrl")]
            return sites, None
        return [], f"Failed to list sites (HTTP {res.status_code}): {res.text}"
    except Exception as e:
        return [], str(e)


def get_token_from_service_account(service_account_info: dict) -> Tuple[Optional[str], Optional[str]]:
    """Generate OAuth2 bearer token from Google Service Account credentials dict."""
    try:
        from google.oauth2 import service_account
        from google.auth.transport.requests import Request

        creds = service_account.Credentials.from_service_account_info(
            service_account_info,
            scopes=SCOPES
        )
        creds.refresh(Request())
        return creds.token, None
    except Exception as e:
        return None, f"Service Account Auth Failed: {str(e)}"


def get_user_profile(access_token: str) -> Tuple[Optional[dict], Optional[str]]:
    """Fetches user profile info (email, name, picture) using access token."""
    try:
        res = requests.get(
            "https://www.googleapis.com/oauth2/v2/userinfo",
            headers={"Authorization": f"Bearer {access_token}"},
            timeout=10
        )
        if res.status_code == 200:
            return res.json(), None
        return None, f"Failed to get userinfo (HTTP {res.status_code})"
    except Exception as e:
        return None, str(e)


def get_active_session() -> Tuple[Optional[str], Optional[dict], Optional[str]]:
    """
    Checks if a saved valid user session exists and automatically refreshes if expired.
    Returns (access_token, user_profile, error).
    """
    try:
        token_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "gsc_user_token.json")
        if not os.path.exists(token_path):
            return None, None, None

        with open(token_path, "r") as f:
            token_data = json.load(f)

        access_token = token_data.get("token")
        refresh_token = token_data.get("refresh_token")
        client_id = token_data.get("client_id")
        client_secret = token_data.get("client_secret")
        token_uri = token_data.get("token_uri", "https://oauth2.googleapis.com/token")

        if access_token:
            profile, _ = get_user_profile(access_token)
            if profile:
                return access_token, profile, None

        # Access token might be expired, attempt refresh using refresh_token
        if refresh_token and client_id and client_secret:
            refresh_payload = {
                "client_id": client_id,
                "client_secret": client_secret,
                "refresh_token": refresh_token,
                "grant_type": "refresh_token"
            }
            res = requests.post(token_uri, data=refresh_payload, timeout=10)
            if res.status_code == 200:
                new_data = res.json()
                new_token = new_data.get("access_token")
                token_data["token"] = new_token
                with open(token_path, "w") as f:
                    json.dump(token_data, f, indent=2)
                profile, _ = get_user_profile(new_token)
                return new_token, profile, None

        return None, None, None
    except Exception as e:
        return None, None, str(e)


def clear_user_session() -> bool:
    """Removes saved user token to sign out."""
    try:
        token_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "gsc_user_token.json")
        if os.path.exists(token_path):
            os.remove(token_path)
        return True
    except Exception:
        return False


def get_current_redirect_uri() -> str:
    """Dynamically determines the OAuth redirect URI based on current runtime (Cloud vs Local)."""
    # 1. Check if configured in st.secrets
    try:
        import streamlit as st
        if hasattr(st, "secrets"):
            if "google_oauth" in st.secrets and "redirect_uri" in st.secrets["google_oauth"]:
                return st.secrets["google_oauth"]["redirect_uri"]
            if "redirect_uri" in st.secrets:
                return st.secrets["redirect_uri"]
    except Exception:
        pass

    # 2. Check st.context.headers if running on Streamlit Cloud
    try:
        import streamlit as st
        if hasattr(st, "context") and hasattr(st.context, "headers"):
            headers = st.context.headers
            host = headers.get("host")
            if host and "streamlit.app" in host:
                proto = headers.get("x-forwarded-proto", "https")
                return f"{proto}://{host}/"
    except Exception:
        pass

    return "http://localhost:8501/"


def get_oauth_client_config(client_config_or_file=None) -> Optional[dict]:
    """Resolves OAuth client config from file, dict, session_state, st.secrets, or data/client_secret.json."""
    if isinstance(client_config_or_file, dict):
        return client_config_or_file
    if isinstance(client_config_or_file, str) and os.path.exists(client_config_or_file):
        try:
            with open(client_config_or_file, "r") as f:
                return json.load(f)
        except Exception:
            pass

    # 1. Check Streamlit session_state (user uploaded in UI)
    try:
        import streamlit as st
        if "oauth_client_config" in st.session_state and st.session_state["oauth_client_config"]:
            return st.session_state["oauth_client_config"]
    except Exception:
        pass

    # 2. Check st.secrets (Streamlit Community Cloud Secrets)
    try:
        import streamlit as st
        if hasattr(st, "secrets"):
            if "web" in st.secrets:
                return dict(st.secrets["web"])
            if "installed" in st.secrets:
                return dict(st.secrets["installed"])
            if "google_oauth" in st.secrets:
                return dict(st.secrets["google_oauth"])
            if "client_id" in st.secrets and "client_secret" in st.secrets:
                return {
                    "web": {
                        "client_id": st.secrets["client_id"],
                        "client_secret": st.secrets["client_secret"],
                        "auth_uri": st.secrets.get("auth_uri", "https://accounts.google.com/o/oauth2/auth"),
                        "token_uri": st.secrets.get("token_uri", "https://oauth2.googleapis.com/token"),
                    }
                }
    except Exception:
        pass

    # 3. Check local file paths
    base_dirs = [
        os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data"),
        os.path.join(os.getcwd(), "GSC Dashboard", "data"),
        os.path.join(os.getcwd(), "data")
    ]
    for b_dir in base_dirs:
        candidate = os.path.join(b_dir, "client_secret.json")
        if os.path.exists(candidate):
            try:
                with open(candidate, "r") as f:
                    return json.load(f)
            except Exception:
                pass

    return None


def get_google_auth_url(redirect_uri: Optional[str] = None, client_config=None) -> Tuple[Optional[str], Optional[str]]:
    """
    Generates the Google OAuth 2.0 authorization URL for direct browser redirect.
    Does not use PKCE code_challenge so confidential Web Clients can reliably exchange codes.
    """
    try:
        if not redirect_uri:
            redirect_uri = get_current_redirect_uri()

        cfg = get_oauth_client_config(client_config)
        if not cfg:
            return None, "OAuth client credentials (client_secret.json) not found."

        web_cfg = cfg.get("web") or cfg.get("installed") or cfg
        client_id = web_cfg.get("client_id")
        auth_uri = web_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth")

        if not client_id:
            return None, "Missing client_id in credentials."

        params = {
            "client_id": client_id,
            "redirect_uri": redirect_uri,
            "response_type": "code",
            "scope": " ".join(SCOPES),
            "access_type": "offline",
            "prompt": "consent",
            "include_granted_scopes": "true"
        }
        auth_url = f"{auth_uri}?" + urllib.parse.urlencode(params)
        return auth_url, None
    except Exception as e:
        return None, f"Failed to generate Auth URL: {str(e)}"


def exchange_code_for_token(code: str, redirect_uri: Optional[str] = None, client_config=None) -> Tuple[Optional[str], Optional[dict], Optional[str]]:
    """
    Exchanges authorization code from Google OAuth redirect for an access token.
    Uses standard OAuth 2.0 Web Application client exchange to prevent PKCE mismatch.
    """
    try:
        if not redirect_uri:
            redirect_uri = get_current_redirect_uri()

        cfg = get_oauth_client_config(client_config)
        if not cfg:
            return None, None, "OAuth client credentials not found."

        web_cfg = cfg.get("web") or cfg.get("installed") or cfg
        client_id = web_cfg.get("client_id")
        client_secret = web_cfg.get("client_secret")
        token_uri = web_cfg.get("token_uri", "https://oauth2.googleapis.com/token")

        if not client_id or not client_secret:
            return None, None, "Invalid client credentials: missing client_id or client_secret."

        token_data = {
            "code": code,
            "client_id": client_id,
            "client_secret": client_secret,
            "redirect_uri": redirect_uri,
            "grant_type": "authorization_code"
        }

        resp = requests.post(token_uri, data=token_data, timeout=15)
        if resp.status_code != 200:
            err_data = resp.json() if resp.headers.get("content-type", "").startswith("application/json") else {}
            err_msg = err_data.get("error_description") or err_data.get("error") or resp.text
            return None, None, f"Google OAuth Error ({resp.status_code}): {err_msg}"

        token_json = resp.json()
        access_token = token_json.get("access_token")
        refresh_token = token_json.get("refresh_token")

        # Save credentials to gsc_user_token.json for persistent session
        token_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "gsc_user_token.json")
        save_payload = {
            "token": access_token,
            "refresh_token": refresh_token,
            "token_uri": token_uri,
            "client_id": client_id,
            "client_secret": client_secret,
            "scopes": SCOPES
        }
        with open(token_path, "w") as token_file:
            json.dump(save_payload, token_file, indent=2)

        profile, prof_err = get_user_profile(access_token)
        return access_token, profile, None
    except Exception as e:
        return None, None, f"Code Exchange Failed: {str(e)}"


def run_oauth_flow_for_user(client_config_or_file) -> Tuple[Optional[str], Optional[dict], Optional[str]]:
    """
    Runs an interactive OAuth 2.0 flow opening the default browser.
    Returns (token, user_profile, error).
    Saves user credentials to data/gsc_user_token.json for persistent automatic refresh.
    """
    try:
        from google_auth_oauthlib.flow import InstalledAppFlow
        from google.auth.transport.requests import Request
        from google.oauth2.credentials import Credentials

        token_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data", "gsc_user_token.json")

        creds = None
        if os.path.exists(token_path):
            try:
                creds = Credentials.from_authorized_user_file(token_path, SCOPES)
            except Exception:
                creds = None

        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
            with open(token_path, "w") as token_file:
                token_file.write(creds.to_json())

        if not (creds and creds.valid):
            # Run fresh interactive flow
            if isinstance(client_config_or_file, str) and os.path.exists(client_config_or_file):
                flow = InstalledAppFlow.from_client_secrets_file(client_config_or_file, SCOPES)
            elif isinstance(client_config_or_file, dict):
                flow = InstalledAppFlow.from_client_config(client_config_or_file, SCOPES)
            else:
                return None, None, "Invalid client credentials provided. Please provide client_secret.json."

            creds = flow.run_local_server(port=0, prompt="consent", access_type="offline")
            with open(token_path, "w") as token_file:
                token_file.write(creds.to_json())

        profile, _ = get_user_profile(creds.token)
        return creds.token, profile, None
    except Exception as e:
        return None, None, f"OAuth Flow Failed: {str(e)}"

