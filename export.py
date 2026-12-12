"""
export.py
---------
Pulls fully-calculated data from the Pacific Debt Dashboard API.
Upserts into Google Sheets or emails CSVs directly to partners.

AUTH: sends a dedicated read-only key (EXPORT_API_KEY) as a Bearer token.
The old username/password login no longer exists on the dashboard.

USAGE:
  python export.py                       # Default: Master sheet + all vendor sheets + daily partner emails
  python export.py --mode bf_signatures  # Daily 5 PM Dubai: Bearing Fruit previous-day signatures CSV to Bryon
  python export.py --mode ndr_weekly     # Weekly: NDR & NDR2 full leads CSV to National Debt Relief
"""

import os
import sys
import time
import json
import argparse
import logging
import requests
import smtplib
import pandas as pd
import gspread
from email.message import EmailMessage
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from google.oauth2 import service_account

# ═══════════════════════════════════════════════════════════════════════
# CONFIG (Populated securely via GitHub Secrets)
# ═══════════════════════════════════════════════════════════════════════

API_URL = os.environ.get("API_URL", "").strip("[]\"' \t\n\r").rstrip("/")
if API_URL and not API_URL.startswith(("http://", "https://")):
    API_URL = f"https://{API_URL}"

EXPORT_API_KEY = os.environ.get("EXPORT_API_KEY", "").strip()
GOOGLE_CREDS   = os.environ.get("GOOGLE_CREDS_JSON")

SMTP_SERVER   = os.environ.get("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT     = int(os.environ.get("SMTP_PORT", 465))
SMTP_USER     = os.environ.get("SMTP_USER")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD")

SPREADSHEET_ID = "1wWmKrRkGS9fTSYYBpZjODeVo4TBh-Gfrhf2p2Zg9QPU"
SHEET_TAB_NAME = "Export"

DUBAI_TZ = ZoneInfo("Asia/Dubai")

BEARING_FRUIT_CAMPAIGNS = [
    "Bearing Fruit", "Bearing Fruit - SNA", "Bearing Fruit - Red States",
    "Bearing Fruit 2", "Bearing Fruit 4", "Bearing Fruit Aged",
    "Bearing Fruit SpinWheel", "Bearing Fruit Taboola", "BF3", "BF5", "BF6"
]

# ═══════════════════════════════════════════════════════════════════════
# VENDOR DESTINATIONS (DEFAULT RUN)
# ═══════════════════════════════════════════════════════════════════════

VENDOR_CONFIGS = [
    {
        "spreadsheet_id": "19bXpsndQ4SABd1OZpO5lRnSYO3fIcAcSZNx1IGDYusQ",
        "tab_name":       "Export",
        "campaigns":      ["SMI Media", "SMI Media 2"]
    },
    {
        "spreadsheet_id": "1RoE78ouXLmNUmfoKEhGafrYwivv53qZQCXOA1sBKAaU",
        "tab_name":       "Export",
        "campaigns":      ["Scale Up Media", "Scale Up Media 2", "Scale Up Media RS"]
    },
    {
        "spreadsheet_id": "16sleNpG_CCVlwSPianDtl83IJTD2d6xQYXRX010MDgw",
        "tab_name":       "Export",
        "campaigns":      ["BorrowBetter"]
    },
    {
        "spreadsheet_id": "1KocCHX1RCdG6qI_ePKIuzmSRjEy2juWpCsla5rVA3wI",
        "tab_name":       "Export",
        "campaigns":      BEARING_FRUIT_CAMPAIGNS
    },
    {
        # EMAIL DELIVERY CONFIG
        "emails":          "data@ingest.borrowbetter.com",
        "cc_emails":       "mikenittoli@pacificdebt.com, liezlalmin@pacificdebt.com",
        "campaigns":       ["BorrowBetter"],
        "email_subject":   "BorrowBetter Daily Report",
        "email_filename":  "BorrowBetter Summary Report - {date}.csv"
    },
    {
        # EMAIL DELIVERY CONFIG
        "emails":          "reporting@bearingfruitco.com",
        "cc_emails":       "mikenittoli@pacificdebt.com, liezlalmin@pacificdebt.com",
        "campaigns":       BEARING_FRUIT_CAMPAIGNS,
        "email_subject":   "BearingFruit Daily Report",
        "email_filename":  "BearingFruit Summary Report - {date}.csv",
        "extra_columns":   ["Email", "Phone"]  # Correctly capitalized to match the API
    }
]

# ═══════════════════════════════════════════════════════════════════════
# SCHEDULED STANDALONE EMAIL CONFIGS
# ═══════════════════════════════════════════════════════════════════════

BF_PREV_DAY_SIGNATURES_CONFIG = {
    # NOTE: Verify spelling — 'bearingfuitco.com' vs 'bearingfruitco.com'
    "emails":                   "bryon@bearingfruitco.com",
    "campaigns":                BEARING_FRUIT_CAMPAIGNS,
    "email_subject":            "BearingFruit Previous Day Signatures Report ({target_date})",
    "email_filename":           "BearingFruit Signatures Report - {target_date}.csv",
    "email_body":               "Hello,\n\nAttached is your automated CSV report containing Bearing Fruit signatures for {target_date}.\n\nBest regards,\nPacific Debt",
    "extra_columns":            ["Email", "Phone"],
    "filter_date_column":       "Signature Date",
    "filter_days_ago":          1,
    "timezone":                 DUBAI_TZ,
}

NDR_WEEKLY_CONFIG = {
    "emails":          "Diossley.Rodriguez@nationaldebtrelief.com, Tyson.Wigfall@nationaldebtrelief.com",
    "cc_emails":       "mikenittoli@pacificdebt.com, liezlalmin@pacificdebt.com",
    "campaigns":       ["NDR", "NDR2"],
    "email_subject":   "National Debt Relief Weekly Report",
    "email_filename":  "NDR Summary Report - {date}.csv",
    "email_body":      "Hello,\n\nAttached is your automated weekly CSV data feed.\n\nBest regards,\nPacific Debt",
    "extra_columns":   ["Credit Pull Date"],
}

MASTER_COLUMNS = [
    "Created Date", "Campaign", "Contact ID", "Stated Debt", "Credit Pull Debt",
    "EnrolledDebt", "City", "State", "Zip", "Status", "Contacted", "Signature Date",
    "Enrolled Date", "FPCD", "Dropped Date", "ClickId", "EFID", "LeadSourceId",
    "UTM_AdGroup", "UTM_Campaign", "UTM_Content", "UTM_Medium", "UTM_Network",
    "UTM_Source", "Enrolled By", "Payout", "Servicing Company"
]

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(message)s")
log = logging.getLogger(__name__)

# ═══════════════════════════════════════════════════════════════════════
# API FETCH LOGIC
# ═══════════════════════════════════════════════════════════════════════

PAGE_SIZE      = 5000
PAGE_RETRIES   = 4
PAGE_TIMEOUT_S = 180


def fetch_page(page, headers):
    """Fetch one page of leads. Retries on timeouts / 5xx; stops immediately on 401/403/404."""
    url = f"{API_URL}/api/leads/search"
    params = {"pageSize": PAGE_SIZE, "page": page, "sort": "ContactId", "dir": "asc"}

    for attempt in range(1, PAGE_RETRIES + 1):
        try:
            resp = requests.get(url, params=params, headers=headers, timeout=PAGE_TIMEOUT_S)
        except requests.exceptions.RequestException as e:
            err = f"request error: {e}"
        else:
            if resp.status_code in (401, 403):
                log.error(f"API rejected the export key (HTTP {resp.status_code}). "
                          "Check the EXPORT_API_KEY GitHub secret matches the Worker secret.")
                sys.exit(1)
            if resp.status_code == 404:
                log.error(f"HTTP 404 from {url}. Check the API_URL secret points at the live Worker host.")
                sys.exit(1)
            if resp.ok:
                try:
                    return resp.json()
                except ValueError:
                    err = f"response was not JSON: {resp.text[:200]!r}"
            else:
                err = f"HTTP {resp.status_code}: {resp.text[:200]!r}"

        log.warning(f"  Page {page} attempt {attempt}/{PAGE_RETRIES} failed: {err}")
        if attempt < PAGE_RETRIES:
            time.sleep(5 * attempt)

    log.error(f"Page {page} failed after {PAGE_RETRIES} attempts. Aborting so partial data is never published.")
    sys.exit(1)


def get_api_data():
    if not API_URL or not EXPORT_API_KEY:
        log.error("API_URL or EXPORT_API_KEY missing from environment.")
        sys.exit(1)

    headers = {"Authorization": f"Bearer {EXPORT_API_KEY}"}

    log.info(f"Fetching leads from {API_URL} ...")
    all_rows = []
    page = 1
    total_pages = 1
    expected_total = None

    while page <= total_pages:
        data = fetch_page(page, headers)
        all_rows.extend(data.get("rows", []))
        total_pages = data.get("pages", 1)
        if expected_total is None:
            expected_total = data.get("total")

        log.info(f"  -> Fetched page {page}/{total_pages} ({len(all_rows)} rows total)")
        page += 1

    df = pd.DataFrame(all_rows)

    if "ContactId" in df.columns:
        before = len(df)
        df = df.drop_duplicates(subset="ContactId", keep="first")
        if len(df) != before:
            log.info(f"  Removed {before - len(df)} duplicate rows.")

    if expected_total is not None and len(df) < expected_total:
        log.warning(f"  Expected {expected_total} rows but got {len(df)} "
                    "(data changed mid-export). Re-run if this gap is large.")

    return df

# ═══════════════════════════════════════════════════════════════════════
# FORMATTING
# ═══════════════════════════════════════════════════════════════════════

def fmt_currency(val):
    try:
        if val is None or pd.isna(val) or str(val).strip() == "": return ""
        return f"{float(val):.2f}"
    except Exception:
        return ""

def fmt_date(val):
    try:
        if val is None or pd.isna(val) or str(val).strip() == "": return ""
        return pd.to_datetime(val).strftime("%Y-%m-%d")
    except Exception:
        return ""

def fmt_datetime(val):
    try:
        if val is None or pd.isna(val) or str(val).strip() == "": return ""
        return str(val).replace("T", " ")
    except Exception:
        return ""

def fmt_contacted(val):
    try:
        if pd.isna(val) or str(val).strip() == "": return ""
        return 1 if int(float(val)) == 1 else 0
    except Exception:
        return ""

def build_output(df):
    log.info("Formatting output DataFrame...")
    out = pd.DataFrame()

    if "CreatedDateTime" in df.columns:
        out["Created Date"] = df["CreatedDateTime"].apply(fmt_datetime)
        out["Created Date"] = out["Created Date"].replace("", pd.NA).fillna(df.get("CreatedDate", "").apply(fmt_date))
    else:
        out["Created Date"] = df.get("CreatedDate", "").apply(fmt_date)

    out["Campaign"]          = df["Campaign"].fillna("")
    out["Contact ID"]        = df["ContactId"].astype(str)
    out["Stated Debt"]       = df["StatedDebt"].apply(fmt_currency)
    out["Credit Pull Debt"]  = df["CreditPullDebt"].apply(fmt_currency)
    out["Credit Pull Date"]  = df.get("CreditPullDate", pd.Series("", index=df.index)).apply(fmt_date)
    out["EnrolledDebt"]      = df["EnrolledDebt"].apply(fmt_currency)
    out["City"]              = df["City"].fillna("")
    out["State"]             = df["State"].fillna("")
    out["Zip"]               = df["Zip"].fillna("").astype(str)
    out["Status"]            = df["Status"].fillna("")
    out["Contacted"]         = df["Contacted"].apply(fmt_contacted)
    out["Signature Date"]    = df["SignatureDate"].apply(fmt_date)
    out["Enrolled Date"]     = df["EnrolledDate"].apply(fmt_date)
    out["FPCD"]              = df["FPCD"].apply(fmt_date)
    out["Dropped Date"]      = df["DroppedDate"].apply(fmt_date)

    out["Email"]             = df.get("Email", pd.Series("", index=df.index)).fillna("")
    out["Phone"]             = df.get("Phone", pd.Series("", index=df.index)).fillna("")

    out["ClickId"]           = df.get("ClickId", pd.Series("", index=df.index)).fillna("")
    out["EFID"]              = df.get("EfId", pd.Series("", index=df.index)).fillna("")
    out["LeadSourceId"]      = df.get("LeadSourceId", pd.Series("", index=df.index)).fillna("")
    out["UTM_AdGroup"]       = df.get("UtmAdGroup", pd.Series("", index=df.index)).fillna("")
    out["UTM_Campaign"]      = df.get("UtmCampaign", pd.Series("", index=df.index)).fillna("")
    out["UTM_Content"]       = df.get("UtmContent", pd.Series("", index=df.index)).fillna("")
    out["UTM_Medium"]        = df.get("UtmMedium", pd.Series("", index=df.index)).fillna("")
    out["UTM_Network"]       = df.get("UtmNetwork", pd.Series("", index=df.index)).fillna("")
    out["UTM_Source"]        = df.get("UtmSource", pd.Series("", index=df.index)).fillna("")
    out["Enrolled By"]       = df["EnrolledBy"].fillna("")

    out["Payout"]            = df.get("payout", pd.Series("", index=df.index)).apply(fmt_currency)
    out["Servicing Company"] = df.get("ServicingCompany", pd.Series("PDR", index=df.index)).fillna("PDR")

    out.sort_values(by="Created Date", ascending=False, inplace=True)
    out.fillna("", inplace=True)
    return out

# ═══════════════════════════════════════════════════════════════════════
# EXPORT DESTINATIONS (GSHEETS OR EMAIL)
# ═══════════════════════════════════════════════════════════════════════

def get_gspread_client():
    scopes = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
    if not GOOGLE_CREDS:
        raise ValueError("GOOGLE_CREDS_JSON environment variable is missing!")
    creds_info = json.loads(GOOGLE_CREDS)
    creds = service_account.Credentials.from_service_account_info(creds_info, scopes=scopes)
    return gspread.authorize(creds)

def upsert_to_sheet(client, df, spreadsheet_id, tab_name, columns, campaign_filter=None):
    if campaign_filter:
        df = df[df["Campaign"].isin(campaign_filter)].copy()
        if len(df) == 0:
            log.info(f"  No rows match campaigns {campaign_filter} — skipping.")
            return

    spreadsheet = client.open_by_key(spreadsheet_id)
    sheet       = spreadsheet.worksheet(tab_name)

    all_rows = df[columns].astype(str).values.tolist()
    data_to_upload = [columns] + all_rows

    log.info(f"  Clearing and resizing '{tab_name}' to prevent limits...")
    sheet.clear()
    try:
        sheet.resize(rows=len(data_to_upload), cols=len(columns))
    except Exception:
        pass

    log.info(f"  Uploading {len(data_to_upload)} rows to '{tab_name}' in chunks...")
    CHUNK_SIZE = 25000
    for i in range(0, len(data_to_upload), CHUNK_SIZE):
        chunk = data_to_upload[i:i + CHUNK_SIZE]
        start_row = i + 1

        for attempt in range(3):
            try:
                sheet.update(range_name=f"A{start_row}", values=chunk, value_input_option="USER_ENTERED")
                time.sleep(2)
                break
            except Exception as e:
                if attempt == 2:
                    raise e
                time.sleep(5)
    log.info(f"  Done writing to '{tab_name}'.")

def email_export(df, config, columns):
    if not SMTP_USER or not SMTP_PASSWORD:
        log.error("SMTP_USER or SMTP_PASSWORD not set. Cannot send email.")
        return

    df = df.copy()
    tz = config.get("timezone")
    now = datetime.now(tz) if tz else datetime.now()

    campaign_filter = config.get("campaigns")
    if campaign_filter:
        df = df[df["Campaign"].isin(campaign_filter)]

    # Optional relative date filter (e.g., Signature Date == yesterday in Dubai time)
    target_date_str = ""
    date_col = config.get("filter_date_column")
    if date_col:
        days_ago = config.get("filter_days_ago", 1)
        target_date_str = (now.date() - timedelta(days=days_ago)).strftime("%Y-%m-%d")
        log.info(f"  Filtering '{date_col}' == {target_date_str}...")
        df = df[df[date_col] == target_date_str]

    if len(df) == 0:
        log.info(f"  No rows match filters (campaigns={campaign_filter}, {date_col}={target_date_str}) — skipping email.")
        return

    recipients = config["emails"]
    log.info(f"  Emailing CSV ({len(df)} rows) to {recipients}...")
    df = df[columns]

    date_str = f"{now.strftime('%B')} {now.day}"
    fmt_vars = {"date": date_str, "target_date": target_date_str or date_str}

    subject_line = config.get("email_subject", f"Pacific Debt - Daily Data Feed ({date_str})").format(**fmt_vars)
    filename_template = config.get("email_filename", "partner_data_{date}.csv")
    csv_filename = filename_template.format(**fmt_vars)
    body_text = config.get(
        "email_body",
        "Hello,\n\nAttached is your automated daily CSV data feed.\n\nBest regards,\nPacific Debt"
    ).format(**fmt_vars)

    msg = EmailMessage()
    msg['Subject'] = subject_line
    msg['From'] = SMTP_USER
    msg['To'] = recipients

    cc_recipients = config.get("cc_emails")
    if cc_recipients:
        msg['Cc'] = cc_recipients
        log.info(f"  CC'ing: {cc_recipients}")

    msg.set_content(body_text)

    csv_data = df.to_csv(index=False)
    msg.add_attachment(csv_data.encode('utf-8'), maintype='text', subtype='csv', filename=csv_filename)

    try:
        if SMTP_PORT == 465:
            with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as server:
                server.login(SMTP_USER, SMTP_PASSWORD)
                server.send_message(msg)
        else:
            with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
                server.starttls()
                server.login(SMTP_USER, SMTP_PASSWORD)
                server.send_message(msg)
        log.info(f"  Email sent successfully with attachment: {csv_filename}")
    except Exception as e:
        log.error(f"  Failed to send email: {e}")

# ═══════════════════════════════════════════════════════════════════════
# MAIN RUNNER
# ═══════════════════════════════════════════════════════════════════════

def get_columns_for_config(config):
    cols = MASTER_COLUMNS.copy()
    if "extra_columns" in config:
        cols.extend(config["extra_columns"])
    return cols

def main():
    parser = argparse.ArgumentParser(description="Pacific Debt Dashboard Exporter")
    parser.add_argument(
        "--mode",
        choices=["default", "bf_signatures", "ndr_weekly"],
        default="default",
        help="Which export job to run."
    )
    args = parser.parse_args()

    log.info("=" * 60)
    log.info(f"Export started (mode={args.mode}): {datetime.now()}")
    try:
        raw_df = get_api_data()
        if len(raw_df) == 0:
            log.info("No rows returned from API — nothing to update.")
            return

        output_df = build_output(raw_df)

        if args.mode == "bf_signatures":
            log.info("Running Bearing Fruit previous-day signatures email export...")
            email_export(output_df, BF_PREV_DAY_SIGNATURES_CONFIG, get_columns_for_config(BF_PREV_DAY_SIGNATURES_CONFIG))

        elif args.mode == "ndr_weekly":
            log.info("Running NDR weekly email export...")
            email_export(output_df, NDR_WEEKLY_CONFIG, get_columns_for_config(NDR_WEEKLY_CONFIG))

        else:
            client = get_gspread_client()

            log.info("Writing to MASTER sheet...")
            upsert_to_sheet(client, output_df, SPREADSHEET_ID, SHEET_TAB_NAME, MASTER_COLUMNS)

            for config in VENDOR_CONFIGS:
                export_columns = get_columns_for_config(config)

                if "spreadsheet_id" in config:
                    log.info(f"Writing to vendor sheet for {config['campaigns']}...")
                    upsert_to_sheet(client, output_df, config["spreadsheet_id"], config["tab_name"], export_columns, config["campaigns"])

                if "emails" in config:
                    log.info(f"Sending email export for {config['campaigns']}...")
                    email_export(output_df, config, export_columns)

        log.info(f"Export completed (mode={args.mode}): {datetime.now()}")

    except Exception as e:
        log.error(f"Export FAILED: {e}", exc_info=True)
        sys.exit(1)

if __name__ == "__main__":
    main()
