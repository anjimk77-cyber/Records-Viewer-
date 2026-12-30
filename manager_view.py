import re

import pandas as pd
import streamlit as st
from datetime import date, timedelta

import gspread
import streamlit.components.v1 as components
from google.oauth2.service_account import Credentials

# =========================================================================
# CONFIG
#
# This is a SEPARATE app meant for the manager. It shares the same Google
# Sheet and the same "Customer List.xlsx" as the data-entry app (app.py).
# It has no Pond Details editor and no Harvest Details form. The only
# writes it performs are the recycle-bin row-delete actions below: in
# Sales Details that writes Settle = 'Yes' (Sales Details sheet); in All
# Harvest Details that writes Harvest Status = 'H' (main WaterQualityData
# sheet). Everything else here is read-only:
#   1) "📋 Enter Water Quality Data" — Customer / Farm selection (used only
#      to choose which farm's records to view)
#   2) "📊 All Saved Records" — a live, read-only view of that farm's data
#      straight from the Google Sheet.
# Deploy this file as its own Streamlit app (its own URL/link) so the
# manager gets a separate link from the data-entry app.
# =========================================================================
st.set_page_config(page_title="Shrimp FarmFlow - KMN ", layout="wide", page_icon="📊")

CUSTOMER_FILE = "Customer List.xlsx"
SCOPES = ["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]

# Second Google Sheet — Sales Details. Separate spreadsheet from the
# water-quality WaterQualityData sheet above; the same service account
# must also be shared (as Viewer or Editor) on this sheet.
SALES_SHEET_ID = "1S3csAE-E_hN8vstuHR0KkeAN7yCVQTFe4AkEVlw4vQw"

# Must match app.py's COLUMN_ORDER exactly, since both apps read/write the
# same Google Sheet. Includes the second Harvest slot (Harvest Date 2 /
# Harvest Type 2 / Harvest KG 2 / Harvest ABW 2), and the "Expect Harvest
# (KG)" / "Survival QTY" auto-calculated columns, both added to app.py.
COLUMN_ORDER = [
    "Timestamp", "Customer", "Farm Name with Code", "Zone", "Area",
    "Pond Number", "Date", "Species Culture", "Cycle Type",
    "DOC", "Density", "Feed Per Day", "ABW",
    "Expect Harvest (KG)", "Survival QTY",
    "Issues", "Water Color", "Grade", "Remark", "Technician",
    "Harvest Date", "Harvest Type", "Harvest KG", "Harvest ABW",
    "Harvest Date 2", "Harvest Type 2", "Harvest KG 2", "Harvest ABW 2",
    "Deleted",
]

# Expected columns in the Sales Details Google Sheet. "Settle" holds the
# persisted checkbox state from the "Financial Status" tick below (blank
# or "Yes") — it's created automatically in the sheet the first time a row
# is ticked if it doesn't already exist there.
SALES_COLUMN_ORDER = [
    "Date", "Item No.", "Item Description", "Customer Code",
    "Customer Name", "Quantity", "Sales Amt", "Settle",
]

# =========================================================================
# STYLE (kept visually consistent with the data-entry app)
# =========================================================================
st.markdown("""
<style>
ul[role="listbox"], div[role="listbox"] {
    width: max-content !important;
    min-width: 220px !important;
    max-width: 92vw !important;
}
[role="option"] {
    width: auto !important;
    white-space: normal !important;
    overflow: visible !important;
    text-overflow: unset !important;
    word-break: break-word !important;
}
[role="option"] * {
    white-space: normal !important;
    overflow: visible !important;
    text-overflow: unset !important;
}

@media (max-width: 700px) {
    div[data-testid="stHorizontalBlock"] {
        flex-direction: column !important;
    }
    div[data-testid="stHorizontalBlock"] > div[data-testid="column"] {
        width: 100% !important;
        min-width: 100% !important;
    }
}
</style>
""", unsafe_allow_html=True)

# =========================================================================
# KMN AQUA "EXECUTIVE GREEN" THEME
# Visual styling only (colors, fonts, spacing, cards, buttons, inputs,
# tables) — the same design system used by the KMN IT System web app
# (mint & emerald palette, Plus Jakarta Sans, rounded cards, soft shadows).
# No data logic, calculation or table content is touched by this block.
# =========================================================================
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@400;500;600&display=swap');

:root {
    --kmn-bg: #F4FAF6;
    --kmn-surface: #FFFFFF;
    --kmn-surface-2: #ECF7F0;
    --kmn-border: #D6EBDD;
    --kmn-border-strong: #BEE3CA;
    --kmn-primary: #16A34A;
    --kmn-primary-hover: #15803D;
    --kmn-primary-soft: #DCFCE7;
    --kmn-accent: #10B981;
    --kmn-text: #0F2A1C;
    --kmn-text-2: #2C533D;
    --kmn-muted: #5B7A69;
    --kmn-gradient: linear-gradient(135deg, #16A34A 0%, #10B981 100%);
    --kmn-glow: rgba(22, 163, 74, 0.22);
    --kmn-shadow-sm: 0 1px 3px 0 rgba(15, 42, 28, 0.05), 0 1px 2px -1px rgba(15, 42, 28, 0.03);
    --kmn-shadow-md: 0 4px 8px -2px rgba(15, 42, 28, 0.07), 0 2px 4px -2px rgba(15, 42, 28, 0.05);
    --kmn-radius-sm: 6px;
    --kmn-radius-md: 10px;
    --kmn-radius-lg: 16px;
}

/* ---- Base ------------------------------------------------------------ */
html, body, [class*="css"], .stApp, .stMarkdown, button, input, select, textarea {
    font-family: 'Plus Jakarta Sans', 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
}
.stApp {
    background-color: var(--kmn-bg);
    color: var(--kmn-text);
}
[data-testid="stHeader"] {
    background: transparent !important;
    backdrop-filter: none !important;
    -webkit-backdrop-filter: none !important;
    border-bottom: none !important;
    box-shadow: none !important;
}
.block-container {
    padding-top: 1.6rem !important;
    padding-bottom: 3rem !important;
    max-width: 1600px !important;
}

/* ---- Headings -------------------------------------------------------- */
h1, h2, h3, h4, h5 {
    color: var(--kmn-text) !important;
    letter-spacing: -0.02em;
    font-weight: 800 !important;
}
h4 {
    font-size: 1.15rem !important;
    padding: 0.15rem 0 0.15rem 0.75rem;
    border-left: 4px solid var(--kmn-primary);
    border-radius: 2px;
    margin-top: 0.4rem !important;
}
h3 { font-size: 1.1rem !important; }
p, label, span, li { color: inherit; }
[data-testid="stCaptionContainer"], .stCaption {
    color: var(--kmn-muted) !important;
}
hr {
    border: none !important;
    border-top: 1px solid var(--kmn-border) !important;
    margin: 1.2rem 0 !important;
}

/* ---- Top brand header (replaces the plain centred title) ---------------- */
.kmn-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 1rem;
    background: var(--kmn-surface);
    border: 1px solid var(--kmn-border);
    border-radius: var(--kmn-radius-lg);
    padding: 0.9rem 1.3rem;
    box-shadow: var(--kmn-shadow-sm);
    position: relative;
    overflow: hidden;
}
.kmn-header::before {
    content: '';
    position: absolute;
    left: 0; top: 0; bottom: 0;
    width: 5px;
    background: var(--kmn-gradient);
}
.kmn-header-left { display: flex; align-items: center; gap: 0.9rem; }
.kmn-header-badge {
    width: 44px; height: 44px;
    border-radius: var(--kmn-radius-md);
    background: var(--kmn-gradient);
    display: flex; align-items: center; justify-content: center;
    font-size: 1.35rem;
    box-shadow: 0 4px 12px var(--kmn-glow);
    flex-shrink: 0;
}
.kmn-header-title {
    font-size: 1.35rem; font-weight: 800; letter-spacing: -0.02em;
    color: var(--kmn-text); line-height: 1.2; margin: 0;
}
.kmn-header-sub {
    font-size: 0.72rem; font-weight: 600; color: var(--kmn-muted);
    text-transform: uppercase; letter-spacing: 0.06em; margin-top: 2px;
}
.kmn-header-pill {
    display: inline-flex; align-items: center; gap: 0.5rem;
    padding: 0.4rem 0.9rem;
    border-radius: 9999px;
    background: var(--kmn-primary-soft);
    border: 1px solid var(--kmn-border-strong);
    color: var(--kmn-primary-hover);
    font-size: 0.78rem; font-weight: 700; white-space: nowrap;
}
.kmn-pulse {
    width: 8px; height: 8px; border-radius: 50%;
    background: var(--kmn-primary);
    box-shadow: 0 0 8px var(--kmn-glow);
    display: inline-block;
}

/* ---- Buttons --------------------------------------------------------- */
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button {
    border-radius: var(--kmn-radius-md);
    font-weight: 600;
    font-family: inherit;
    border: 1px solid var(--kmn-border-strong);
    background: var(--kmn-surface);
    color: var(--kmn-text);
    transition: all 0.2s ease;
    box-shadow: var(--kmn-shadow-sm);
}
div.stButton > button:hover, div.stDownloadButton > button:hover, div.stFormSubmitButton > button:hover {
    border-color: var(--kmn-primary);
    color: var(--kmn-primary);
    background: var(--kmn-surface-2);
    transform: translateY(-1px);
}
div.stDownloadButton > button {
    background: var(--kmn-gradient);
    color: #ffffff;
    border-color: transparent;
    box-shadow: 0 2px 8px var(--kmn-glow);
}
div.stDownloadButton > button:hover {
    color: #ffffff;
    background: var(--kmn-gradient);
    filter: brightness(1.05);
    box-shadow: 0 4px 14px var(--kmn-glow);
}
div.stDownloadButton > button p { color: #ffffff; }

/* ---- Inputs / selects / multiselect ---------------------------------- */
[data-baseweb="select"] > div,
[data-baseweb="input"] > div,
[data-baseweb="base-input"],
div[data-testid="stDateInput"] > div > div {
    border-radius: var(--kmn-radius-md) !important;
    border-color: var(--kmn-border-strong) !important;
    background-color: var(--kmn-surface) !important;
}
[data-baseweb="select"] > div:focus-within,
[data-baseweb="input"] > div:focus-within {
    border-color: var(--kmn-primary) !important;
    box-shadow: 0 0 0 3px var(--kmn-glow) !important;
}
[data-baseweb="tag"] {
    background-color: var(--kmn-primary-soft) !important;
    border-radius: 9999px !important;
}
[data-baseweb="tag"] span { color: var(--kmn-primary-hover) !important; font-weight: 600; }
[data-baseweb="tag"] svg { fill: var(--kmn-primary-hover) !important; }
div[data-testid="stWidgetLabel"] p, label[data-testid="stWidgetLabel"] p {
    font-weight: 600;
    font-size: 0.85rem;
    color: var(--kmn-text-2);
}
div[data-testid="stCheckbox"] [data-baseweb="checkbox"] > div:first-child {
    border-radius: 5px !important;
}

/* ---- Tables (st.dataframe / st.data_editor) --------------------------- */
/* NOTE: st.data_editor is rendered with data-testid="stDataFrame" (the same
   as st.dataframe), so this rule also styles every editable table. It must
   NOT use overflow:hidden — that clips the hover toolbar sitting above the
   table, which holds the recycle-bin (delete selected rows) icon. */
div[data-testid="stDataFrame"], div[data-testid="stDataEditor"] {
    border: 1px solid var(--kmn-border);
    border-radius: var(--kmn-radius-lg);
    overflow: visible !important;
    box-shadow: var(--kmn-shadow-sm);
    background: var(--kmn-surface);
}
div[data-testid="stElementToolbar"] { z-index: 1000 !important; }
div[data-testid="stElementContainer"]:has(div[data-testid="stDataFrame"]) { overflow: visible !important; }

/* ---- Plain HTML tables rendered via st.markdown (report tables) --------- */
.stMarkdown table {
    border-radius: var(--kmn-radius-md);
}
.stMarkdown table thead th {
    text-transform: uppercase;
    letter-spacing: 0.04em;
    font-size: 0.72rem;
}

/* ---- Metric cards ---------------------------------------------------- */
div[data-testid="stMetric"] {
    background: var(--kmn-surface);
    border: 1px solid var(--kmn-border);
    border-radius: var(--kmn-radius-lg);
    padding: 1rem 1.2rem;
    box-shadow: var(--kmn-shadow-sm);
    position: relative;
    overflow: hidden;
    transition: all 0.2s ease;
}
div[data-testid="stMetric"]::after {
    content: '';
    position: absolute; left: 0; top: 0; bottom: 0; width: 4px;
    background: var(--kmn-primary);
}
div[data-testid="stMetric"]:hover {
    transform: translateY(-2px);
    box-shadow: var(--kmn-shadow-md);
    border-color: var(--kmn-border-strong);
}
div[data-testid="stMetricLabel"] p {
    font-size: 0.75rem !important;
    text-transform: uppercase;
    font-weight: 700 !important;
    letter-spacing: 0.05em;
    color: var(--kmn-muted) !important;
}
div[data-testid="stMetricValue"] {
    font-weight: 800 !important;
    color: var(--kmn-text) !important;
}

/* ---- Alerts (st.info / warning / error) --------------------------------- */
div[data-testid="stAlert"] {
    border-radius: var(--kmn-radius-md);
    border: 1px solid var(--kmn-border);
}

/* ---- Spinner / misc ---------------------------------------------------- */
div[data-testid="stSpinner"] { color: var(--kmn-primary); }
::-webkit-scrollbar { height: 8px; width: 8px; }
::-webkit-scrollbar-thumb { background: var(--kmn-border-strong); border-radius: 8px; }
::-webkit-scrollbar-thumb:hover { background: var(--kmn-muted); }
</style>
""", unsafe_allow_html=True)

st.markdown("---")

# =========================================================================
# GOOGLE SHEETS BACKEND. Read-only except for the two recycle-bin delete
# flags: get_or_create_column() finds/creates the 'Settle' header (Sales
# Details sheet) or 'Harvest Status' header (main sheet), and the write
# calls that use it sit next to the Sales Details / All Harvest Details
# tables further down.
# =========================================================================
def _gsheet_configured():
    return "gcp_service_account" in st.secrets and "gsheet" in st.secrets and "sheet_id" in st.secrets["gsheet"]

@st.cache_resource(show_spinner=False)
def get_worksheet():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sheet_id = st.secrets["gsheet"]["sheet_id"]
    worksheet_name = st.secrets["gsheet"].get("worksheet_name", "WaterQualityData")
    sh = client.open_by_key(sheet_id)
    return sh.worksheet(worksheet_name)

@st.cache_resource(show_spinner=False)
def get_sales_worksheet():
    """Separate spreadsheet (Sales Details) — same service account creds,
    different spreadsheet key. Worksheet/tab name can be overridden via
    st.secrets["gsheet"]["sales_worksheet_name"] (defaults to the first
    sheet/tab in the spreadsheet if not set)."""
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    client = gspread.authorize(creds)
    sh = client.open_by_key(SALES_SHEET_ID)
    worksheet_name = st.secrets.get("gsheet", {}).get("sales_worksheet_name", "")
    if worksheet_name:
        return sh.worksheet(worksheet_name)
    return sh.sheet1

def get_or_create_column(ws, header_name):
    """Returns the 1-based column number of the given header in ws,
    creating that header (in the first empty column) if it isn't there
    yet. Used for 'Settle' (Sales Details sheet) and 'Harvest Status'
    (main WaterQualityData sheet). Expands the sheet's column count first if
    the new header would land past the sheet's current grid width —
    writing past the grid is what raises gspread's APIError, since the
    underlying Sheets API rejects it."""
    headers = ws.row_values(1)
    if header_name in headers:
        return headers.index(header_name) + 1
    new_col_idx = len(headers) + 1
    if new_col_idx > ws.col_count:
        ws.add_cols(new_col_idx - ws.col_count)
    ws.update_cell(1, new_col_idx, header_name)
    return new_col_idx

def load_data(include_deleted=False):
    """Always reads fresh from the Google Sheet (no caching), so the
    manager always sees the latest saved records — including anything
    just added by the data-entry app or edited directly in the Sheet.
    Soft-deleted rows (Deleted = Yes) are filtered out, same as the
    data-entry app — UNLESS include_deleted=True, which is used only by
    the Pond Timeline, and by the Customer/Farm "All Saved Records" and
    "Pond Layout" sections, so deleted records don't disappear from them.

    NOTE: rows flagged via the recycle-bin on the "All Harvest Details"
    table (Harvest Status = 'H') are intentionally NOT filtered out here
    any more — that flag is only meant to hide a row from the All Harvest
    Details / Zone Wise tables, not from every other view built on this
    data (All Saved Records, Pond Layout, Running List, Species Summary,
    Feed Usage). The "Harvest Status" column itself is still read here so
    those tables can apply that filter locally."""
    ws = get_worksheet()
    records = ws.get_all_records()
    df = pd.DataFrame(records)
    for c in COLUMN_ORDER:
        if c not in df.columns:
            df[c] = ""
    if "Harvest Status" not in df.columns:
        df["Harvest Status"] = ""
    # "Harvest Status 2" mirrors "Harvest Status" above but flags the 2nd
    # harvest slot (Harvest Date 2 / Harvest Type 2) independently — needed
    # because All Harvest Details now shows the 1st and 2nd harvest slots
    # of the same saved record as two separate rows, and each needs its
    # own recycle-bin flag so removing one slot never touches the other.
    if "Harvest Status 2" not in df.columns:
        df["Harvest Status 2"] = ""
    # "Harvest Submitted Date" already exists as its own column in the
    # Sheet (outside COLUMN_ORDER, same as "Harvest Status") — kept here
    # so the All Harvest Details table below can offer it as a Sort by
    # option instead of it getting dropped like any other unlisted column.
    if "Harvest Submitted Date" not in df.columns:
        df["Harvest Submitted Date"] = ""
    # "WQ Special Cases" already exists as its own column in the Sheet
    # (outside COLUMN_ORDER, same pattern as "Harvest Status" /
    # "Harvest Submitted Date" above) — kept here so the Pond Layout
    # section below can show a sad-face icon on a pond whose latest
    # record has text in this column.
    if "WQ Special Cases" not in df.columns:
        df["WQ Special Cases"] = ""
    # "Notes" already exists as the LAST column in the Sheet (outside
    # COLUMN_ORDER, same pattern as "WQ Special Cases" above) — kept here
    # so the Pond Layout section below can show each pond's latest Notes
    # above its box.
    if "Notes" not in df.columns:
        df["Notes"] = ""
    if len(df) > 0:
        df = df[COLUMN_ORDER + ["Harvest Status", "Harvest Status 2", "Harvest Submitted Date", "WQ Special Cases", "Notes"]]
    df = df.astype(str).replace("nan", "")
    if "Deleted" in df.columns and not include_deleted:
        is_deleted = df["Deleted"].astype(str).str.strip().str.lower().isin(["yes", "true", "1"])
        df = df[~is_deleted].reset_index(drop=True)
    return df

def load_sales_data():
    """Always reads fresh from the Sales Details Google Sheet (no caching),
    same pattern as load_data() above. Also attaches each row's real sheet
    row number (_RowNumber) so a tick in the UI can be written back to the
    correct cell in the 'Settle' column."""
    ws = get_sales_worksheet()
    records = ws.get_all_records()
    df = pd.DataFrame(records)
    for c in SALES_COLUMN_ORDER:
        if c not in df.columns:
            df[c] = ""
    df["_RowNumber"] = range(2, len(df) + 2)
    if len(df) > 0:
        df = df[["_RowNumber"] + SALES_COLUMN_ORDER]
    return df

if not _gsheet_configured():
    st.error("❌ Google Sheets is not configured yet. This app needs the same "
             "`.streamlit/secrets.toml` (the `[gcp_service_account]` and `[gsheet]` sections) "
             "used by the data-entry app.")
    st.stop()

try:
    get_worksheet()
except Exception as e:
    st.error(f"❌ Could not connect to the Google Sheet. Check your secrets and sharing settings.\n\n{e}")
    st.stop()

# =========================================================================
# LOAD CUSTOMER LIST (for the Customer / Farm selectors)
# =========================================================================
@st.cache_data
def load_customer_data():
    return pd.read_excel(CUSTOMER_FILE)

try:
    customer_df = load_customer_data()
except Exception as e:
    st.error(f"❌ Could not load '{CUSTOMER_FILE}'. Make sure it's in the app folder. ({e})")
    st.stop()

REQUIRED_COLS = ["Customer Name", "Farm Name with Code", "Zone", "Area"]
missing_cols = [c for c in REQUIRED_COLS if c not in customer_df.columns]
if missing_cols:
    st.error(f"❌ 'Customer List.xlsx' is missing required column(s): {', '.join(missing_cols)}")
    st.stop()

for _col in REQUIRED_COLS:
    customer_df[_col] = customer_df[_col].apply(
        lambda v: "" if pd.isna(v) else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v))
    )

all_customers = sorted(customer_df["Customer Name"].replace("", pd.NA).dropna().unique().tolist())

# =========================================================================
# SIDEBAR SECTIONS — the report sections below (Running List, Species-wise
# Pond Summary, Feed Usage vs Density Limit, Last Visit Date Report, Risk
# Assessment, Feed Limit Report, Last Feed Purchased Report, Feed Imports
# Forecast, Harvest List, Running Farms Period Wise, Selected DOC Range) are
# picked from the sidebar and shown on their own. "Main
# Dashboard" shows everything else on this page, exactly as before.
# Small helpers they share with the main page are defined here so they are
# available no matter which view is selected.
# =========================================================================
_CUSTOMER_CODE_COLUMN_CANDIDATES = [
    "Customer Code", "Customer ID", "Customer Code with Code", "Code", "Cust Code",
]

def _report_safe_filename(s):
    return "".join(c if c.isalnum() else "_" for c in str(s)).strip("_") or "farm"

# ---- Current-season helpers -------------------------------------------------
# A pond can be re-stocked after a Full H (new season) while its old rows stay
# in the Sheet. Full H is detected on the pond's LATEST row only, but Partial H
# used to be detected across ALL rows ever saved — so after a new season started
# the old season's Partial H made the pond show as Partial H again.
# These helpers cut a pond's history at its LAST Full H: only rows saved AFTER
# it belong to the current season. Rows are ordered by Timestamp (not Date) so a
# new-season row entered on the same day as the Full H still sorts after it.
def _current_season_rows(group):
    """Rows of one pond AFTER its last Full H (i.e. the current season)."""
    g = group.sort_values("Timestamp", kind="mergesort").reset_index(drop=True)
    full_flag = (
        g["Harvest Type"].astype(str).str.lower().str.contains("full")
        | g["Harvest Type 2"].astype(str).str.lower().str.contains("full")
    )
    full_positions = [i for i, f in enumerate(full_flag.tolist()) if f]
    if full_positions:
        g = g.iloc[full_positions[-1] + 1:]
    return g

def _has_partial_current_season(group):
    """True if the pond recorded a Partial H in its current season."""
    g = _current_season_rows(group)
    return bool((
        g["Harvest Type"].astype(str).str.lower().str.contains("partial")
        | g["Harvest Type 2"].astype(str).str.lower().str.contains("partial")
    ).any())

_FEED_SPECIES_CONFIG = {
    "vannamei": {
        "brand": "NANAMI",
        "feed_order": ["NANAMI 1", "NANAMI 1S", "NANAMI 2S", "NANAMI 3S", "NANAMI 3M", "NANAMI 3L", "NANAMI 4"],
        "limit_factors": {
            "NANAMI 1": 50 / 100000,
            "NANAMI 1S": 150 / 100000,
            "NANAMI 2S": 150 / 100000,
            "NANAMI 3S": 150 / 100000,
            "NANAMI 3M": 750 / 100000,
            "NANAMI 3L": 1000 / 100000,
        },
    },
    "monodon": {
        "brand": "EGO",
        "feed_order": ["EGO - 01", "EGO - 01S", "EGO - 02S", "EGO - 03S", "EGO - 03M", "EGO - 03L", "EGO - 04L"],
        "limit_factors": {
            "EGO - 01": 50 / 100000,
            "EGO - 01S": 150 / 100000,
            "EGO - 02S": 150 / 100000,
            "EGO - 03S": 200 / 100000,
            "EGO - 03M": 500 / 100000,
            "EGO - 03L": 750 / 100000,
            "EGO - 04L": 1000 / 100000,
        },
    },
}

# ---- Sidebar navigation -----------------------------------------------------
# The page identifiers below are the exact strings the `if _nav == ...`
# blocks further down compare against (unchanged). Only how they are shown
# in the sidebar changed: a branded header, grouped menu sections with clean
# labels, and a highlighted active page (one click to switch).
_NAV_MAIN = "🏠 Main Page"
_NAV_SECTIONS = [
    '🏃 Running List — Zone Wise',
    '🗺️ Running Map',
    '🦐 Species-wise Pond Summary — Zone Wise',
    '📊 Feed Usage vs Density Limit — Zone & Species Wise',
    '🗓️ Last Visit Date Report',
    '⚠️ Risk Assessment of Running Farms',
    '📑 Feed Limit Report — Zone & Species Wise',
    '🧾 Last Feed Purchased Report — Running List',
    '📦 Feed Imports Forecast',
    '🌾 Harvest List',
    '📅 Running Farms — Period Wise',
    '🎯 Selected DOC Range — Running Farms',
]
_NAV_LABELS = {
    _NAV_MAIN: "Main Dashboard",
    '🏃 Running List — Zone Wise': "Running List",
    '🗺️ Running Map': "Running Map",
    '🦐 Species-wise Pond Summary — Zone Wise': "Species-wise Pond Summary",
    '📊 Feed Usage vs Density Limit — Zone & Species Wise': "Feed Usage vs Density Limit",
    '🗓️ Last Visit Date Report': "Last Visit Date Report",
    '⚠️ Risk Assessment of Running Farms': "Risk Assessment",
    '📑 Feed Limit Report — Zone & Species Wise': "Feed Limit Report",
    '🧾 Last Feed Purchased Report — Running List': "Last Feed Purchased Report",
    '📦 Feed Imports Forecast': "Feed Imports Forecast",
    '🌾 Harvest List': "Harvest List",
    '📅 Running Farms — Period Wise': "Running Farms (Period)",
    '🎯 Selected DOC Range — Running Farms': "Selected DOC Range",
    '📆 Event Calendar': "Event Calendar",
}
_NAV_GROUPS = [
    ("Overview", [_NAV_MAIN]),
    ("Farm Reports", [
        '🏃 Running List — Zone Wise',
        '🗺️ Running Map',
        '🦐 Species-wise Pond Summary — Zone Wise',
        '🗓️ Last Visit Date Report',
        '⚠️ Risk Assessment of Running Farms',
        '🌾 Harvest List',
        '📅 Running Farms — Period Wise',
        '🎯 Selected DOC Range — Running Farms',
        '📆 Event Calendar',
    ]),
    ("Feed Management", [
        '📊 Feed Usage vs Density Limit — Zone & Species Wise',
        '📑 Feed Limit Report — Zone & Species Wise',
        '🧾 Last Feed Purchased Report — Running List',
        '📦 Feed Imports Forecast',
    ]),
]

# Sidebar look: mint "Executive Green" sidebar (same as the KMN IT System
# web app) — light green panel, uppercase section titles, white active card
# with a green indicator bar on its left edge.
st.markdown("""
<style>
[data-testid="stSidebar"] {
    background: var(--kmn-surface-2, #ECF7F0);
    border-right: 1px solid var(--kmn-border, #D6EBDD);
}
[data-testid="stSidebar"] > div:first-child { padding-top: 1.2rem; }
[data-testid="stSidebar"] .nav-logo {
    display: flex; justify-content: center; align-items: center;
    padding: 2px 0 10px 0;
}
[data-testid="stSidebar"] .nav-logo img {
    max-width: 70%; max-height: 90px; height: auto; object-fit: contain;
}
[data-testid="stSidebar"] .nav-brand {
    display: flex; align-items: center; gap: 0.65rem;
    padding: 4px 6px 14px 6px;
    margin-bottom: 6px;
    border-bottom: 1px solid #D6EBDD;
}
[data-testid="stSidebar"] .nav-brand-icon {
    width: 36px; height: 36px; border-radius: 10px;
    background: #DCFCE7; color: #16A34A;
    display: flex; align-items: center; justify-content: center;
    font-size: 1.1rem; flex-shrink: 0;
}
[data-testid="stSidebar"] .nav-brand-title {
    color: #0F2A1C; font-size: 0.95rem; font-weight: 800; letter-spacing: -0.01em; line-height: 1.2;
}
[data-testid="stSidebar"] .nav-brand-sub {
    color: #16A34A; font-size: 0.65rem; font-weight: 700; margin-top: 2px;
    letter-spacing: .05em; text-transform: uppercase;
}
[data-testid="stSidebar"] .nav-group {
    color: #5B7A69; font-size: 0.65rem; font-weight: 800; letter-spacing: 0.08em;
    text-transform: uppercase; margin: 16px 0 6px 10px;
}
[data-testid="stSidebar"] .stButton { margin-bottom: -6px; }
[data-testid="stSidebar"] .stButton > button {
    width: 100%;
    justify-content: flex-start;
    text-align: left;
    background: transparent;
    border: 1px solid transparent;
    border-radius: 10px;
    min-height: 42px;
    padding: 0.5rem 0.85rem;
    color: #2C533D;
    font-weight: 500;
    box-shadow: none;
    position: relative;
    transition: all 0.18s cubic-bezier(0.4, 0, 0.2, 1);
}
[data-testid="stSidebar"] .stButton > button p,
[data-testid="stSidebar"] .stButton > button div {
    color: #2C533D; text-align: left; font-size: 0.875rem;
}
[data-testid="stSidebar"] .stButton > button {
    justify-content: flex-start !important;
    text-align: left !important;
}
[data-testid="stSidebar"] .stButton > button > div,
[data-testid="stSidebar"] .stButton > button [data-testid="stMarkdownContainer"] {
    display: flex !important;
    justify-content: flex-start !important;
    align-items: center;
    width: 100% !important;
    text-align: left !important;
}
[data-testid="stSidebar"] .stButton > button p {
    width: 100%;
    margin: 0;
    text-align: left !important;
}
[data-testid="stSidebar"] .stButton > button:hover {
    background: rgba(22, 163, 74, 0.12);
    border: 1px solid transparent;
    color: #16A34A;
    transform: translateX(2px);
}
[data-testid="stSidebar"] .stButton > button:hover p,
[data-testid="stSidebar"] .stButton > button:hover div {
    color: #16A34A;
}
[data-testid="stSidebar"] .stButton > button[kind="primary"] {
    background: #FFFFFF;
    border: 1px solid #D6EBDD;
    color: #16A34A;
    font-weight: 700;
    box-shadow: 0 2px 8px rgba(15, 42, 28, 0.08);
}
[data-testid="stSidebar"] .stButton > button[kind="primary"]::before {
    content: '';
    position: absolute;
    left: 0; top: 50%;
    transform: translateY(-50%);
    width: 4px; height: 22px;
    background: #16A34A;
    border-radius: 0 4px 4px 0;
    box-shadow: 0 0 8px rgba(22, 163, 74, 0.22);
}
[data-testid="stSidebar"] .stButton > button[kind="primary"] p,
[data-testid="stSidebar"] .stButton > button[kind="primary"] div {
    color: #16A34A; font-weight: 700;
}
[data-testid="stSidebar"] .nav-footer {
    margin-top: 22px; padding: 0.55rem 0.75rem;
    background: #FFFFFF; border: 1px solid #D6EBDD; border-radius: 10px;
    box-shadow: 0 1px 3px rgba(15, 42, 28, 0.04);
    color: #5B7A69; font-size: 0.72rem; line-height: 1.5;
}
[data-testid="stSidebar"] .nav-footer b { color: #0F2A1C; font-weight: 700; font-size: 0.75rem; }
[data-testid="stSidebar"] .nav-footer .kmn-pulse { margin-right: 6px; }
</style>
""", unsafe_allow_html=True)

if "_nav_page" not in st.session_state:
    st.session_state["_nav_page"] = _NAV_MAIN

# ---- Fresh start on every section switch ------------------------------------
# Streamlit remembers the value of every widget (the Customer / Farm selectors,
# Zone filters, Species selectors, tick boxes, tables, the generated Farm
# Overview Report ...) in st.session_state, even while that section is not on
# screen — so coming back to a section showed the old selections. Clicking a
# different section in the sidebar now clears all of that remembered state
# first (only the current page name is kept), so every section opens fresh.
# This runs as a button callback, i.e. BEFORE the page is redrawn, which is
# the only moment Streamlit allows widget state to be cleared. Nothing is
# written to or removed from any Google Sheet.
def _switch_page(_target_page):
    if st.session_state.get("_nav_page") != _target_page:
        for _state_key in list(st.session_state.keys()):
            if _state_key == "_nav_page" or str(_state_key).startswith("nav_btn_"):
                continue
            del st.session_state[_state_key]
    st.session_state["_nav_page"] = _target_page

# Logo at the top centre of the sidebar. The file must sit in the same folder
# as this app (e.g. the GitHub repo root). If it is missing, nothing is shown
# and the rest of the sidebar is unaffected.
SIDEBAR_LOGO_FILE = "KMN-Aqua-logo.png"


def _sidebar_logo_html():
    import base64
    import os
    try:
        base = os.path.dirname(os.path.abspath(__file__))
        path = os.path.join(base, SIDEBAR_LOGO_FILE)
        if os.path.isfile(path) and os.path.getsize(path) <= 5 * 1024 * 1024:
            with open(path, "rb") as fh:
                b64 = base64.b64encode(fh.read()).decode("ascii")
            return (
                "<div class='nav-logo'>"
                f"<img src='data:image/png;base64,{b64}' alt='KMN Aqua'></div>"
            )
    except OSError:
        pass
    return ""


st.sidebar.markdown(
    f"{_sidebar_logo_html()}"
    "<div class='nav-brand'>"
    "<div class='nav-brand-icon'>🦐</div>"
    "<div>"
    "<div class='nav-brand-title'>Shrimp FarmFlow</div>"
    "<div class='nav-brand-sub'>KMN Aqua &middot; View Console</div>"
    "</div>"
    "</div>",
    unsafe_allow_html=True,
)
for _group_name, _group_pages in _NAV_GROUPS:
    st.sidebar.markdown(f"<div class='nav-group'>{_group_name}</div>", unsafe_allow_html=True)
    for _page in _group_pages:
        _is_active = st.session_state["_nav_page"] == _page
        st.sidebar.button(
            _NAV_LABELS[_page],
            key=f"nav_btn_{_NAV_LABELS[_page]}",
            use_container_width=True,
            type="primary" if _is_active else "secondary",
            on_click=_switch_page,
            args=(_page,),
        )
st.sidebar.markdown(
    "<div class='nav-footer'>"
    "<span class='kmn-pulse'></span><b>Google Sheet · Live</b><br>"
    f"Data as of {date.today().strftime('%d %b %Y')}<br>View &middot; read-only"
    "</div>",
    unsafe_allow_html=True,
)
_nav = st.session_state["_nav_page"]

if _nav == '🏃 Running List — Zone Wise':
    # =========================================================================
    # RUNNING LIST — ZONE WISE. "Running" = every Customer/Farm that does NOT
    # yet have all of its ponds Full H (i.e. still has at least one pond that
    # is Running or Partial H). Grouped by Zone. For each running farm shows:
    #   Customer Name | Farm Name with Code | No of Ponds |
    #   Full Harvested Ponds | Partial H Ponds |
    #   Latest Harvest Date | Harvest Quantity |
    #   Last Feed Purchase Date | Due date last Purchase | Last Order
    #
    # The pond counts come from the same WaterQualityData sheet used above
    # (load_data() + the same "latest record per pond" / "Partial H sticks if
    # it ever happened" rules used by the Pond Layout section). Latest Harvest
    # Date / Harvest Quantity are rolled up ONLY from that farm's ponds
    # currently sitting at Full H or Partial H (2nd harvest slot wins over the
    # 1st when both are filled in, same as the Full H box label in Pond
    # Layout). The last three columns are mapped from the Sales Details
    # Google Sheet via Customer Code (from Customer List.xlsx), using the same
    # FEED-item logic as the "Last Feed Purchase Date Report" app: Item No.
    # starts with "FEED", Quantity > 0, latest Date per Customer Code wins,
    # Last Order = every item bought on that latest date combined into one
    # string. Entirely read-only — this section never writes anything back to
    # either Google Sheet.
    #
    # SPEED-UP (this section only):
    #   * the two Google Sheet reads are cached for 2 minutes (a "Refresh data"
    #     button clears the cache on demand) — the sheet round-trips were the
    #     main cause of the slow load;
    #   * the per-pond season / Partial H lookups are vectorised instead of
    #     looping group by group (same rules, same results);
    #   * the Last Feed Purchase lookup no longer re-filters the whole sales
    #     table once per customer code;
    #   * Customer Code lookup uses a pre-built dictionary instead of filtering
    #     the customer list for every row.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 🏃 Running List — Zone Wise")

    RUNNING_FEED_PREFIX = "FEED"

    # Cached sheet reads (2 minutes). Used only by this section.
    @st.cache_data(ttl=120, show_spinner=False)
    def _running_cached_data():
        return load_data()

    @st.cache_data(ttl=120, show_spinner=False)
    def _running_cached_sales():
        return load_sales_data()

    if st.button("🔄 Refresh data", key="running_refresh_btn"):
        _running_cached_data.clear()
        _running_cached_sales.clear()

    # Customer Code lookup built once: (Customer Name, Farm Name with Code) ->
    # code from the FIRST matching row of Customer List.xlsx, using the first
    # candidate column that has a non-blank value (same rule as before).
    _running_code_cols = [c for c in _CUSTOMER_CODE_COLUMN_CANDIDATES if c in customer_df.columns]
    _running_code_map = {}
    for _crow in customer_df[["Customer Name", "Farm Name with Code"] + _running_code_cols].itertuples(
        index=False, name=None
    ):
        _ckey = (_crow[0], _crow[1])
        if _ckey in _running_code_map:
            continue
        _ccode = ""
        for _cval in _crow[2:]:
            _cval = str(_cval).strip()
            if _cval and _cval.lower() != "nan":
                _ccode = _cval
                break
        _running_code_map[_ckey] = _ccode

    def _running_customer_code(cust_name, farm_name):
        return _running_code_map.get((cust_name, farm_name), "")

    with st.spinner("Loading running list..."):
        df_all_for_running = _running_cached_data()
    _running_required = {"Customer", "Farm Name with Code", "Pond Number", "Date",
                          "Harvest Type", "Harvest Type 2"}
    if len(df_all_for_running) > 0 and _running_required.issubset(df_all_for_running.columns):
        df_all_for_running = df_all_for_running.copy()
        df_all_for_running["_ParsedDate"] = pd.to_datetime(df_all_for_running["Date"], errors="coerce")

        # Latest saved record per Customer+Farm+Pond — same "latest per pond"
        # rule used by the Pond Layout section above.
        _latest_per_pond_all = (
            df_all_for_running.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
            .last()
        )

        # ---- Current-season lookups (vectorised) ---------------------------
        # Same rules as _current_season_rows / _has_partial_current_season:
        # rows of a pond are ordered by Timestamp, cut at the pond's LAST Full H,
        # and only rows AFTER it belong to the current season. Done for all
        # ponds at once instead of looping pond by pond.
        _pond_keys_run = ["Customer", "Farm Name with Code", "Pond Number"]
        _season_df = df_all_for_running.sort_values("Timestamp", kind="mergesort")
        _s_t1 = _season_df["Harvest Type"].astype(str).str.lower()
        _s_t2 = _season_df["Harvest Type 2"].astype(str).str.lower()
        _season_df = _season_df.assign(
            _IsFull=_s_t1.str.contains("full") | _s_t2.str.contains("full"),
            _IsPartial=_s_t1.str.contains("partial") | _s_t2.str.contains("partial"),
        )
        _season_grp = _season_df.groupby(_pond_keys_run, sort=False)
        _season_df["_InCurrent"] = (
            (_season_grp["_IsFull"].cumsum() == _season_grp["_IsFull"].transform("sum"))
            & (~_season_df["_IsFull"])
        )

        # A pond keeps counting as Partial H if it had a Partial harvest in
        # its CURRENT SEASON (rows after its last Full H) — an old season's
        # Partial H no longer carries over once the pond is re-stocked.
        _partial_hist_all = (
            (_season_df["_InCurrent"] & _season_df["_IsPartial"])
            .groupby([_season_df[_k] for _k in _pond_keys_run])
            .any()
            .to_dict()
        )

        def _pond_status_all(prow):
            _h_type = (str(prow.get("Harvest Type 2", "")).strip()
                       or str(prow.get("Harvest Type", "")).strip()).lower()
            _key = (prow.get("Customer", ""), prow.get("Farm Name with Code", ""), prow.get("Pond Number", ""))
            _has_partial = bool(_partial_hist_all.get(_key, False))
            if "full" in _h_type:
                return "Full H"
            elif "partial" in _h_type or _has_partial:
                return "Partial H"
            else:
                return "Running"

        _latest_per_pond_all["_PondStatus"] = _latest_per_pond_all.apply(_pond_status_all, axis=1)

        # --- FIX: Partial H date/KG lookback (Running List tables only) -----
        # A pond's "_PondStatus" can be Partial H even when its overall LATEST
        # saved row has both harvest slots blank (e.g. Partial H happened on
        # day X, then day X+1 got a routine new row with no harvest fields
        # filled in — the pond still reads as Partial H thanks to the history
        # check above, but that latest row itself carries no harvest date/KG).
        # For Full H this isn't an issue, since Full H status is only ever set
        # from a pond's true latest row in the first place. So: for Partial H
        # ponds only, look back through that pond's own history to the most
        # recent row (current season) where a harvest slot's Type actually says
        # "partial", and source the date/KG from THAT row instead of the pond's
        # overall latest row. This affects only the Running List's "Latest
        # Harvest Date" / "Harvest Quantity" rollups below.
        _partial_cand = _season_df[
            _season_df["_InCurrent"] & _season_df["_IsPartial"] & _season_df["_ParsedDate"].notna()
        ]
        _partial_cand = (
            _partial_cand.sort_values("_ParsedDate", kind="mergesort")
            .drop_duplicates(_pond_keys_run, keep="last")
        )
        _partial_source_by_pond = _partial_cand.set_index(_pond_keys_run).to_dict("index")

        # Per-pond harvest date/quantity — prefer the 2nd harvest slot (Harvest
        # Date 2 / Harvest KG 2) when it's filled in, else fall back to the 1st
        # slot (Harvest Date / Harvest KG). Same "2nd slot wins" rule already
        # used for the Full H box label in the Pond Layout section above. For
        # Partial H ponds, these fields are sourced from the pond's actual last
        # "partial" row (found above) rather than the overall latest row.
        def _pond_harvest_date_str(prow):
            _source = prow
            if prow.get("_PondStatus") == "Partial H":
                _key = (prow.get("Customer", ""), prow.get("Farm Name with Code", ""), prow.get("Pond Number", ""))
                _src = _partial_source_by_pond.get(_key)
                if _src is not None:
                    _source = _src
            return str(_source.get("Harvest Date 2", "")).strip() or str(_source.get("Harvest Date", "")).strip()

        _latest_per_pond_all["_PondHarvestDateStr"] = _latest_per_pond_all.apply(_pond_harvest_date_str, axis=1)
        _latest_per_pond_all["_PondHarvestDateParsed"] = pd.to_datetime(
            _latest_per_pond_all["_PondHarvestDateStr"], errors="coerce"
        )

        # Harvest Quantity per pond: for a Full H pond, use whichever slot's
        # Harvest Type actually says "Full" (checking the more recent 2nd slot
        # first, then the 1st slot) — that's the true full-harvest weight, not
        # just "whichever KG field happens to be filled in". For a pond that
        # hasn't reached Full H yet (still Partial H), the same check now runs
        # against that pond's actual last "partial" row (found above) instead
        # of the overall latest row. If neither slot's Type text matches (e.g.
        # a blank Type but a KG value was still entered), fall back to the 2nd
        # slot's KG, else the 1st — same safety fallback as before.
        def _pond_harvest_kg(prow):
            _wanted = "full" if prow.get("_PondStatus") == "Full H" else "partial"
            _source = prow
            if prow.get("_PondStatus") == "Partial H":
                _key = (prow.get("Customer", ""), prow.get("Farm Name with Code", ""), prow.get("Pond Number", ""))
                _src = _partial_source_by_pond.get(_key)
                if _src is not None:
                    _source = _src
            _t1 = str(_source.get("Harvest Type", "")).strip().lower()
            _t2 = str(_source.get("Harvest Type 2", "")).strip().lower()
            _kg1 = pd.to_numeric(_source.get("Harvest KG", ""), errors="coerce")
            _kg2 = pd.to_numeric(_source.get("Harvest KG 2", ""), errors="coerce")
            if _wanted in _t2:
                return _kg2
            elif _wanted in _t1:
                return _kg1
            else:
                return _kg2 if pd.notna(_kg2) else _kg1

        _latest_per_pond_all["_PondHarvestKG"] = _latest_per_pond_all.apply(_pond_harvest_kg, axis=1)
        # --- end fix ---------------------------------------------------------

        # DOC Today per pond — same formula as the Pond Layout section's
        # "DOC Today" (saved DOC + days elapsed since that row's Date; stays 0
        # for a pond whose Cycle Type is "Soon to be"). Used only to build the
        # "DOC Today Values" rollup column below.
        def _pond_doc_today_running(prow):
            if str(prow.get("Cycle Type") or "").strip() == "Soon to be":
                return "0"
            _parsed = pd.to_datetime(prow.get("Date"), errors="coerce")
            if pd.isna(_parsed):
                return ""
            try:
                _doc_num = int(float(prow.get("DOC")))
            except (TypeError, ValueError):
                return ""
            _days_passed = (pd.Timestamp(date.today()) - _parsed).days
            return str(_doc_num + _days_passed)

        _latest_per_pond_all["_PondDocToday"] = _latest_per_pond_all.apply(_pond_doc_today_running, axis=1)

        # Groups a farm's per-pond values into "count-(value), count-(value)"
        # form, e.g. 3 ponds at DOC Today 39 and 1 pond at 23 -> "3-(39), 1-(23)".
        # Blank/empty pond values are skipped; used for DOC Today Values,
        # Issues, and Grade below. Sorted by count (most ponds first).
        def _grouped_value_counts(series):
            _clean = series.astype(str).str.strip()
            _clean = _clean[_clean != ""]
            if len(_clean) == 0:
                return "-"
            _counts = _clean.value_counts()
            return ", ".join(f"{_cnt}-({_val})" for _val, _cnt in _counts.items())

        # Roll pond statuses up to one row per Customer+Farm.
        _farm_pond_summary = (
            _latest_per_pond_all.groupby(["Customer", "Farm Name with Code"])
            .agg(
                **{
                    "No of Ponds": ("Pond Number", "nunique"),
                    "Full Harvested Ponds": ("_PondStatus", lambda s: (s == "Full H").sum()),
                    "Partial H Ponds": ("_PondStatus", lambda s: (s == "Partial H").sum()),
                }
            )
            .reset_index()
        )

        # Latest Harvest Date / Harvest Quantity — rolled up ONLY from that
        # farm's ponds currently sitting at Full H or Partial H (a "Running"
        # pond has no harvest yet, so it's excluded from both).
        _harvested_ponds_all = _latest_per_pond_all[
            _latest_per_pond_all["_PondStatus"].isin(["Full H", "Partial H"])
        ]
        _farm_harvest_rollup = (
            _harvested_ponds_all.groupby(["Customer", "Farm Name with Code"])
            .agg(
                **{
                    "_LatestHarvestDateParsed": ("_PondHarvestDateParsed", "max"),
                    "Harvest Quantity": ("_PondHarvestKG", "sum"),
                }
            )
            .reset_index()
        )
        _farm_harvest_rollup["Latest Harvest Date"] = _farm_harvest_rollup["_LatestHarvestDateParsed"].dt.strftime(
            "%Y-%m-%d"
        ).fillna("")
        _farm_harvest_rollup = _farm_harvest_rollup.drop(columns=["_LatestHarvestDateParsed"])

        _farm_pond_summary = _farm_pond_summary.merge(
            _farm_harvest_rollup, on=["Customer", "Farm Name with Code"], how="left"
        )
        _farm_pond_summary["Latest Harvest Date"] = _farm_pond_summary["Latest Harvest Date"].fillna("")
        _farm_pond_summary["Harvest Quantity"] = _farm_pond_summary["Harvest Quantity"].fillna(0)

        # DOC Today Values / Issues / Grade — each farm's ponds grouped into
        # "count-(value)" form (see _grouped_value_counts above), across ALL
        # of that farm's ponds regardless of harvest status.
        _farm_pond_detail_rollup = (
            _latest_per_pond_all.groupby(["Customer", "Farm Name with Code"])
            .agg(
                **{
                    "DOC Today Values": ("_PondDocToday", _grouped_value_counts),
                    "Issues": ("Issues", _grouped_value_counts),
                    "Grade": ("Grade", _grouped_value_counts),
                }
            )
            .reset_index()
        )
        _farm_pond_summary = _farm_pond_summary.merge(
            _farm_pond_detail_rollup, on=["Customer", "Farm Name with Code"], how="left"
        )

        # Running = farms where NOT every pond is Full H yet.
        _farm_pond_summary = _farm_pond_summary[
            _farm_pond_summary["Full Harvested Ponds"] < _farm_pond_summary["No of Ponds"]
        ].reset_index(drop=True)

        if len(_farm_pond_summary) == 0:
            st.info("No running farms — every farm's ponds are fully harvested.")
        else:
            # Attach Zone (from Customer List.xlsx) for grouping. The lookup's
            # "Customer Name" column is renamed to "Customer" BEFORE the merge
            # so the merge key names line up exactly (on=...) — merging with
            # mismatched left_on/right_on names would keep both "Customer" and
            # "Customer Name" as separate columns, and the later rename below
            # would then collide with that leftover "Customer Name" column,
            # producing a dataframe with two columns of the same name (which
            # Streamlit's table renderer cannot display).
            _zone_lookup = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                subset=["Customer Name", "Farm Name with Code"]
            ).rename(columns={"Customer Name": "Customer"})
            _farm_pond_summary = _farm_pond_summary.merge(
                _zone_lookup,
                on=["Customer", "Farm Name with Code"],
                how="left",
            )

            # =================================================================
            # Running List — summary cards + Zone > Area > Farms tree, shown at
            # the TOP of the page. Uses every running farm (not affected by the
            # zone filter below). All counts are FARM counts.
            # Read-only; nothing is written to any Google Sheet.
            # =================================================================
            _area_lookup_running = customer_df[["Customer Name", "Farm Name with Code", "Area"]].drop_duplicates(
                subset=["Customer Name", "Farm Name with Code"]
            )
            # NEW: "_RunningPonds" = running tanks (ponds not yet Full H) per farm,
            # carried along so the Tanks cards below can total them per zone.
            _tree_df = _farm_pond_summary[["Customer", "Farm Name with Code", "Zone"]].assign(
                _RunningPonds=(
                    _farm_pond_summary["No of Ponds"] - _farm_pond_summary["Full Harvested Ponds"]
                )
            ).rename(
                columns={"Customer": "Customer Name"}
            ).merge(_area_lookup_running, on=["Customer Name", "Farm Name with Code"], how="left")
            for _tc in ["Zone", "Area"]:
                _tree_df[_tc] = _tree_df[_tc].fillna("").astype(str).str.strip()
                _tree_df.loc[_tree_df[_tc].str.lower() == "nan", _tc] = ""
            _tree_df["Area"] = _tree_df["Area"].replace("", "No Area")

            _tree_zones = ["Chilaw", "Middle Zone", "Puttalam", "Batticaloa"]

            def _tree_zone_mask(_zname):
                _zl = _tree_df["Zone"].str.lower()
                if _zname.lower() == "batticaloa":
                    return _zl.str.contains("batticaloa", na=False)
                return _zl == _zname.lower()

            # ---- Cards (farm counts) ----
            _card_cols = st.columns(len(_tree_zones) + 1)
            _card_cols[0].metric("Total Running Farms", len(_tree_df))
            for _ci, _zname in enumerate(_tree_zones):
                _card_cols[_ci + 1].metric(_zname, int(_tree_zone_mask(_zname).sum()))

            # ---- NEW: Cards (running tank / pond counts) ----
            # Running tanks = every pond of a running farm that is not yet
            # Full H (i.e. Running or Partial H), totalled overall and per zone.
            _tank_cols = st.columns(len(_tree_zones) + 1)
            _tank_cols[0].metric("Total Running Tanks", int(_tree_df["_RunningPonds"].sum()))
            for _ci, _zname in enumerate(_tree_zones):
                _tank_cols[_ci + 1].metric(
                    _zname, int(_tree_df.loc[_tree_zone_mask(_zname), "_RunningPonds"].sum())
                )

            # ---- Area wise count: one sheet-style table per zone ----
            # Yellow zone header, area names, running-farm count per area, and
            # under each area its "Customer Name - Farm Name" list.
            def _rl_esc(_v):
                return (
                    str(_v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                    .replace("$", "&#36;")
                )

            def _rl_cell(_text, _style, _tag="td", _span=1):
                return f"<{_tag} colspan='{_span}' style='{_style}'>{_text}</{_tag}>"

            def _rl_zone_html(_zname, _z_df):
                _areas = sorted(_z_df["Area"].unique().tolist())
                _farms = []
                for _a in _areas:
                    _a_df = _z_df[_z_df["Area"] == _a].sort_values(
                        by=["Customer Name", "Farm Name with Code"]
                    )
                    _farms.append([
                        f"{_c} - {_f}"
                        for _c, _f in zip(_a_df["Customer Name"], _a_df["Farm Name with Code"])
                    ])

                _box = "border:1px solid #000;color:#000;padding:4px 8px;"
                _grid = "border:1px solid #ddd;color:#000;padding:4px 8px;"
                _head = _rl_cell(
                    _rl_esc(_zname.upper()),
                    _box + "background:#ffff00;font-weight:700;text-align:center;",
                    "th", len(_areas),
                )
                _names = "".join(
                    _rl_cell(_rl_esc(_a), _box + "text-align:center;") for _a in _areas
                )
                _counts = "".join(
                    _rl_cell(len(_l), _box + "text-align:center;font-size:2rem;height:110px;color:#44546a;")
                    for _l in _farms
                )
                _gap = "".join(_rl_cell("&nbsp;", _grid) for _ in _areas)
                _list_rows = ""
                for _i in range(max(len(_l) for _l in _farms)):
                    _list_rows += "<tr>" + "".join(
                        _rl_cell(_rl_esc(_l[_i]), _box + "text-align:left;vertical-align:top;")
                        if _i < len(_l) else _rl_cell("", _grid)
                        for _l in _farms
                    ) + "</tr>"
                return (
                    "<div style='overflow-x:auto;margin-bottom:1.2rem;'>"
                    "<table style='border-collapse:collapse;table-layout:fixed;background:#fff;"
                    f"font-size:0.85rem;width:100%;min-width:{len(_areas) * 150}px;margin:0;'>"
                    "<tr>" + _head + "</tr><tr>" + _names + "</tr><tr>" + _counts + "</tr>"
                    "<tr>" + _gap + "</tr>" + _list_rows + "</table></div>"
                )

            st.markdown("**📍 Area wise running farm count**")
            for _zname in _tree_zones:
                _z_df = _tree_df[_tree_zone_mask(_zname)]
                if len(_z_df) == 0:
                    st.markdown(f"**🌍 {_zname}** (0 farm(s))")
                    st.caption("No running farms.")
                    continue
                st.markdown(_rl_zone_html(_zname, _z_df), unsafe_allow_html=True)

            # ---- Farms of one area (customer names + farm names with code) ----
            _rl_pick_map = {}
            for _zname in _tree_zones:
                _z_df = _tree_df[_tree_zone_mask(_zname)]
                for _a in sorted(_z_df["Area"].unique().tolist()):
                    _rl_pick_map[f"{_zname} › {_a}"] = (_zname, _a)
            if _rl_pick_map:
                _rl_placeholder = "— Select an area to see its farms —"
                _rl_pick = st.selectbox(
                    "View farms in an area", [_rl_placeholder] + list(_rl_pick_map.keys()),
                    key="running_area_pick",
                )
                if _rl_pick != _rl_placeholder:
                    _sel_zone, _sel_area = _rl_pick_map[_rl_pick]
                    _sel_df = _tree_df[
                        _tree_zone_mask(_sel_zone) & (_tree_df["Area"] == _sel_area)
                    ].sort_values(by=["Customer Name", "Farm Name with Code"])
                    st.markdown(f"**{_sel_zone} › {_sel_area}** — {len(_sel_df)} farm(s)")
                    st.dataframe(
                        _sel_df[["Customer Name", "Farm Name with Code"]],
                        use_container_width=True, hide_index=True,
                    )
            st.markdown("---")

            # Pull Last Feed Purchase Date / Due date last Purchase / Last Order
            # per Customer Code from the Sales Details sheet (same FEED-item
            # logic as the Last Feed Purchase Date Report app / "2nd code").
            _running_feed_info = {}
            try:
                with st.spinner("Loading feed purchases..."):
                    df_sales_running = _running_cached_sales()
            except Exception:
                df_sales_running = None

            # "Last Order" label per feed item — just the words "NANAMI" and
            # "EGO" swapped for a single letter (N / E) within the description,
            # e.g. "NANAMI 3M" -> "N 3M", "EGO - 01S" -> "E - 01S". Everything
            # else in the description (sizes, dashes, spacing) stays exactly
            # as-is — this only shortens the column width, same as before.
            def _running_order_item_label(desc):
                _label = str(desc)
                _label = re.sub(r"(?i)\bnanami\b", "N", _label)
                _label = re.sub(r"(?i)\bego\b", "E", _label)
                return _label

            if df_sales_running is not None and len(df_sales_running) > 0:
                _sales_r = df_sales_running.copy()
                _sales_r["Quantity"] = pd.to_numeric(_sales_r["Quantity"], errors="coerce").fillna(0)
                _sales_r["_ParsedDate"] = pd.to_datetime(_sales_r["Date"], errors="coerce")
                _feed_r = _sales_r[
                    _sales_r["Item No."].astype(str).str.strip().str.upper().str.startswith(RUNNING_FEED_PREFIX)
                    & (_sales_r["Quantity"] > 0)
                ]
                _feed_dated_r = _feed_r.dropna(subset=["_ParsedDate"])
                _today_r = pd.Timestamp(date.today())
                if len(_feed_dated_r) > 0:
                    # Rows of each customer's latest purchase date, found in one
                    # pass (instead of re-filtering the whole sales table per code).
                    _max_date_r = _feed_dated_r.groupby("Customer Code")["_ParsedDate"].transform("max")
                    _latest_feed_rows_r = _feed_dated_r[_feed_dated_r["_ParsedDate"] == _max_date_r]
                    for _code, _same_day in _latest_feed_rows_r.groupby("Customer Code", sort=False):
                        _last_date = _same_day["_ParsedDate"].iloc[0]
                        _order_parts = [
                            f"{_running_order_item_label(d)} ({q:g})"
                            for d, q in zip(_same_day["Item Description"], _same_day["Quantity"])
                        ]
                        _running_feed_info[_code] = {
                            "Last Feed Purchase Date": _last_date.strftime("%Y-%m-%d"),
                            "Due date last Purchase": (_today_r - _last_date).days,
                            "Last Order": ", ".join(_order_parts),
                        }

            def _running_feed_field(row, field, default=""):
                _code = _running_customer_code(row["Customer"], row["Farm Name with Code"])
                return _running_feed_info.get(_code, {}).get(field, default)

            _farm_pond_summary["Last Feed Purchase Date"] = _farm_pond_summary.apply(
                lambda r: _running_feed_field(r, "Last Feed Purchase Date"), axis=1
            )
            _farm_pond_summary["Due date last Purchase"] = _farm_pond_summary.apply(
                lambda r: _running_feed_field(r, "Due date last Purchase"), axis=1
            )
            _farm_pond_summary["Last Order"] = _farm_pond_summary.apply(
                lambda r: _running_feed_field(r, "Last Order"), axis=1
            )

            _farm_pond_summary = _farm_pond_summary.rename(columns={"Customer": "Customer Name"})
            _running_display_cols = [
                "Customer Name", "Farm Name with Code", "No of Ponds", "Full Harvested Ponds",
                "Partial H Ponds", "Latest Harvest Date", "Harvest Quantity",
                "DOC Today Values", "Issues", "Grade",
                "Last Feed Purchase Date", "Due date last Purchase", "Last Order",
            ]

            _zones_running = sorted(
                {str(z).strip() for z in _farm_pond_summary["Zone"].tolist() if str(z).strip() and str(z).strip().lower() != "nan"}
            )
            if _zones_running:
                _selected_zones_running = st.multiselect(
                    "Select Zone(s)  ", options=_zones_running, default=_zones_running, key="running_zone_filter"
                )
                if not _selected_zones_running:
                    st.info("Select at least one zone above to display the running list.")
                else:
                    for _zone_r in _selected_zones_running:
                        _zone_running_df = _farm_pond_summary[
                            _farm_pond_summary["Zone"].astype(str).str.strip() == _zone_r
                        ]
                        st.markdown(f"**{_zone_r}** ({len(_zone_running_df)} farm(s) running)")
                        st.dataframe(
                            _zone_running_df[_running_display_cols], use_container_width=True, hide_index=True
                        )
            else:
                st.dataframe(_farm_pond_summary[_running_display_cols], use_container_width=True, hide_index=True)
                st.caption("No Zone information found on the customer list — showing unfiltered.")

    else:
        st.info("No records available yet to build the running list.")


if _nav == '🦐 Species-wise Pond Summary — Zone Wise':
    # =========================================================================
    # SPECIES-WISE POND SUMMARY — ZONE WISE. Species Culture selector, followed
    # by zone-wise tables showing, for every Customer+Farm that has at least
    # one RUNNING pond of the selected species (running today = the pond's
    # latest record is not Full H):
    #   Customer Name | Code with Farm Name | His Total Ponds |
    #   Number of Selected Species Ponds | DOC of these selected ponds
    #
    # "His Total Ponds" is that farm's pond count across ALL species (every
    # pond it has ever had a saved record for). "Number of Selected Species
    # Ponds" and "DOC of these selected ponds" count only the farm's running
    # ponds of the selected species, using the same "count-(value)" grouping
    # as the Running List's DOC Today Values column. Entirely read-only.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 🦐 Species-wise Pond Summary — Zone Wise")

    df_all_for_species = load_data()
    _species_required = {"Customer", "Farm Name with Code", "Pond Number", "Date", "Species Culture",
                         "Harvest Type", "Harvest Type 2"}
    if len(df_all_for_species) > 0 and _species_required.issubset(df_all_for_species.columns):
        df_all_for_species = df_all_for_species.copy()
        df_all_for_species["_ParsedDate"] = pd.to_datetime(df_all_for_species["Date"], errors="coerce")

        # Latest saved record per Customer+Farm+Pond, same rule used elsewhere
        # in this file.
        _latest_per_pond_species = (
            df_all_for_species.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
            .last()
        )

        # A pond is Full H when its latest record's harvest type says "Full"
        # (2nd harvest slot first, then the 1st) - same rule as the Running List.
        _latest_per_pond_species["_IsFullH"] = _latest_per_pond_species.apply(
            lambda p: "full" in (str(p.get("Harvest Type 2", "")).strip()
                                 or str(p.get("Harvest Type", "")).strip()).lower(),
            axis=1,
        )

        # DOC Today per pond — same formula as the Pond Layout / Running List
        # sections above.
        def _pond_doc_today_species(prow):
            if str(prow.get("Cycle Type") or "").strip() == "Soon to be":
                return "0"
            _parsed = pd.to_datetime(prow.get("Date"), errors="coerce")
            if pd.isna(_parsed):
                return ""
            try:
                _doc_num = int(float(prow.get("DOC")))
            except (TypeError, ValueError):
                return ""
            _days_passed = (pd.Timestamp(date.today()) - _parsed).days
            return str(_doc_num + _days_passed)

        _latest_per_pond_species["_PondDocToday"] = _latest_per_pond_species.apply(_pond_doc_today_species, axis=1)

        # Groups a farm's per-pond values into "count-(value), count-(value)"
        # form (self-contained copy of the same helper used by the Running
        # List section above, kept local so this section works on its own).
        def _grouped_value_counts_species(series):
            _clean = series.astype(str).str.strip()
            _clean = _clean[_clean != ""]
            if len(_clean) == 0:
                return "-"
            _counts = _clean.value_counts()
            return ", ".join(f"{_cnt}-({_val})" for _val, _cnt in _counts.items())

        _species_options = sorted(
            [s for s in _latest_per_pond_species["Species Culture"].astype(str).str.strip().unique()
             if s and s.lower() != "nan"]
        )
        if not _species_options:
            st.info("No Species Culture values found on any saved record.")
        else:
            _selected_species = st.selectbox(
                "Species Culture", options=_species_options, key="species_summary_select"
            )

            # His Total Ponds — every pond that farm has ever had a saved
            # record for, any species.
            _farm_total_ponds = (
                _latest_per_pond_species.groupby(["Customer", "Farm Name with Code"])["Pond Number"]
                .nunique()
                .reset_index(name="His Total Ponds")
            )

            # Ponds matching the selected species that are still running today
            # (not Full H). Farms with none of these drop out of the table.
            _species_ponds = _latest_per_pond_species[
                (_latest_per_pond_species["Species Culture"].astype(str).str.strip() == _selected_species)
                & (~_latest_per_pond_species["_IsFullH"])
            ]
            _farm_species_summary = (
                _species_ponds.groupby(["Customer", "Farm Name with Code"])
                .agg(
                    **{
                        "Number of Selected Species Ponds": ("Pond Number", "nunique"),
                        "DOC of these selected ponds": ("_PondDocToday", _grouped_value_counts_species),
                    }
                )
                .reset_index()
            )

            _farm_species_table = _farm_total_ponds.merge(
                _farm_species_summary, on=["Customer", "Farm Name with Code"], how="left"
            )
            _farm_species_table["Number of Selected Species Ponds"] = (
                _farm_species_table["Number of Selected Species Ponds"].fillna(0).astype(int)
            )
            _farm_species_table["DOC of these selected ponds"] = (
                _farm_species_table["DOC of these selected ponds"].fillna("-")
            )

            # Only farms that have at least one running pond of the selected
            # species show up in the table.
            _farm_species_table = _farm_species_table[
                _farm_species_table["Number of Selected Species Ponds"] > 0
            ].reset_index(drop=True)

            if len(_farm_species_table) == 0:
                st.info(f"No farms currently have any running ponds of '{_selected_species}'.")
            else:
                _zone_lookup_species = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                    subset=["Customer Name", "Farm Name with Code"]
                ).rename(columns={"Customer Name": "Customer"})
                _farm_species_table = _farm_species_table.merge(
                    _zone_lookup_species, on=["Customer", "Farm Name with Code"], how="left"
                )
                _farm_species_table = _farm_species_table.rename(
                    columns={"Customer": "Customer Name", "Farm Name with Code": "Code with Farm Name"}
                )
                _species_display_cols = [
                    "Customer Name", "Code with Farm Name", "His Total Ponds",
                    "Number of Selected Species Ponds", "DOC of these selected ponds",
                ]

                _zones_species = sorted(
                    {str(z).strip() for z in _farm_species_table["Zone"].tolist() if str(z).strip() and str(z).strip().lower() != "nan"}
                )
                if _zones_species:
                    _selected_zones_species = st.multiselect(
                        "Select Zone(s)   ", options=_zones_species, default=_zones_species,
                        key="species_zone_filter"
                    )
                    if not _selected_zones_species:
                        st.info("Select at least one zone above to display the species summary.")
                    else:
                        for _zone_s in _selected_zones_species:
                            _zone_species_df = _farm_species_table[
                                _farm_species_table["Zone"].astype(str).str.strip() == _zone_s
                            ]
                            st.markdown(f"**{_zone_s}** ({len(_zone_species_df)} farm(s))")
                            st.dataframe(
                                _zone_species_df[_species_display_cols], use_container_width=True, hide_index=True
                            )
                else:
                    st.dataframe(_farm_species_table[_species_display_cols], use_container_width=True, hide_index=True)
                    st.caption("No Zone information found on the customer list — showing unfiltered.")
    else:
        st.info("No records available yet to build the species summary.")


if _nav == '📊 Feed Usage vs Density Limit — Zone & Species Wise':
    # =========================================================================
    # FEED USAGE VS DENSITY LIMIT — ZONE & SPECIES WISE. Bottom-of-page Zone
    # and Species Culture selectors, followed by a table showing, for every
    # Customer+Farm with ponds of the selected species:
    #   Customer Name | Farm Name with Code | <Species> Total Density |
    #   then one column per feed size belonging to that species' brand
    #   (NANAMI sizes for Vannamei, EGO sizes for Monodon) — each cell is that
    #   farm's total purchased Quantity for that size (Sales Details sheet,
    #   FEED items only, same lookup basis as the Feed Order Status boxes in
    #   the Sales Details section above, but rolled up across ALL farms
    #   instead of just the Customer/Farm chosen at the top of the page). A
    #   cell is highlighted red when its total exceeds that size's "Do not
    #   exceed" limit (factor * this farm's Total Density for the selected
    #   species), and the overage is shown in brackets as a percentage:
    #   (total - limit) / limit * 100. Entirely read-only — self-contained
    #   (its own local copies of the NANAMI/EGO tables and Customer Code
    #   lookup) so it still works even if the Sales Details section above
    #   found nothing to show.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 📊 Feed Usage vs Density Limit — Zone & Species Wise")


    df_all_for_feed_summary = load_data()
    _feed_summary_required = {"Customer", "Farm Name with Code", "Pond Number", "Date",
                               "Density", "Species Culture", "Harvest Type", "Harvest Type 2"}
    if len(df_all_for_feed_summary) > 0 and _feed_summary_required.issubset(df_all_for_feed_summary.columns):
        df_all_for_feed_summary = df_all_for_feed_summary.copy()
        df_all_for_feed_summary["_ParsedDate"] = pd.to_datetime(df_all_for_feed_summary["Date"], errors="coerce")

        # Latest saved record per Customer+Farm+Pond, same rule used elsewhere
        # in this file.
        _latest_per_pond_feed_summary = (
            df_all_for_feed_summary.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
            .last()
        )

        # Farms where EVERY pond is already at Full Harvest are excluded from
        # this table entirely (a customer with nothing left running has no
        # feed limit to track here) — same per-pond Full Harvest check
        # (Harvest Type 2 first, then Harvest Type) used throughout this file.
        def _is_full_harvest_pond_feed_summary(prow):
            _t = str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()
            return "full" in _t.lower()

        _latest_per_pond_feed_summary["_IsFullH"] = _latest_per_pond_feed_summary.apply(
            _is_full_harvest_pond_feed_summary, axis=1
        )
        _farm_full_h_status_feed = (
            _latest_per_pond_feed_summary.groupby(["Customer", "Farm Name with Code"])
            .agg(_TotalPonds=("Pond Number", "nunique"), _FullHPonds=("_IsFullH", "sum"))
            .reset_index()
        )
        _farms_not_all_full_feed = _farm_full_h_status_feed[
            _farm_full_h_status_feed["_FullHPonds"] < _farm_full_h_status_feed["_TotalPonds"]
        ][["Customer", "Farm Name with Code"]]

        # Total Density per Customer+Farm+Species for THIS table = sum of
        # EVERY pond's density, including ponds already at Full Harvest
        # (unlike the "All Saved Records" section's per-farm Total Density
        # above, which excludes Full Harvest ponds — that exclusion is
        # intentionally NOT applied here, only for this table). A pond's
        # overall latest saved row (used for _latest_per_pond_feed_summary
        # above) is very often the harvest entry itself, which frequently
        # leaves Density blank — summing straight from that row silently
        # drops harvested ponds out of the total. So density is sourced from
        # each pond's own most recent row where Density was actually filled
        # in, walking back through that pond's history if needed (same
        # "look back to the last row that actually has the value" pattern
        # used for Harvest Date/KG in the Running List section above).
        def _latest_density_row_feed_summary(group):
            _g = group.dropna(subset=["_ParsedDate"]).sort_values("_ParsedDate", ascending=False)
            for _, _r in _g.iterrows():
                if pd.notna(pd.to_numeric(_r.get("Density", ""), errors="coerce")):
                    return _r
            return None

        _density_rows_feed_summary = []
        for _pond_key, _pond_grp in df_all_for_feed_summary.groupby(
            ["Customer", "Farm Name with Code", "Pond Number"]
        ):
            _density_row = _latest_density_row_feed_summary(_pond_grp)
            if _density_row is not None:
                _density_rows_feed_summary.append({
                    "Customer": _pond_key[0],
                    "Farm Name with Code": _pond_key[1],
                    "Pond Number": _pond_key[2],
                    "Density": pd.to_numeric(_density_row.get("Density", ""), errors="coerce"),
                    "_SpeciesLabel": str(_density_row.get("Species Culture", "")).strip(),
                })
        _density_pool_feed_summary = pd.DataFrame(
            _density_rows_feed_summary, columns=["Customer", "Farm Name with Code", "Pond Number", "Density", "_SpeciesLabel"]
        )
        _density_pool_feed_summary = _density_pool_feed_summary.dropna(subset=["Density"])
        _density_pool_feed_summary = _density_pool_feed_summary[_density_pool_feed_summary["_SpeciesLabel"] != ""]

        _species_options_feed = sorted(_density_pool_feed_summary["_SpeciesLabel"].unique().tolist())

        if not _species_options_feed:
            st.info("No Species Culture values found on any saved record.")
        else:
            _selected_species_feed = st.selectbox(
                "Species Culture  ", options=_species_options_feed, key="feed_limit_species_select"
            )

            _farm_species_density_feed = (
                _density_pool_feed_summary[_density_pool_feed_summary["_SpeciesLabel"] == _selected_species_feed]
                .groupby(["Customer", "Farm Name with Code"])["Density"]
                .sum()
                .reset_index()
                .rename(columns={"Density": "_TotalDensity"})
            )
            _farm_species_density_feed = _farm_species_density_feed.merge(
                _farms_not_all_full_feed, on=["Customer", "Farm Name with Code"], how="inner"
            )

            _species_key_feed = _selected_species_feed.strip().lower()
            _feed_config = None
            for _cfg_key, _cfg_val in _FEED_SPECIES_CONFIG.items():
                if _cfg_key in _species_key_feed:
                    _feed_config = _cfg_val
                    break

            if len(_farm_species_density_feed) == 0:
                st.info(f"No farms currently have any ponds running '{_selected_species_feed}'.")
            else:
                # Feed purchase totals per Customer Code, FEED items only —
                # same lookup basis as the Feed Order Status boxes above, but
                # rolled up across the whole Sales Details sheet instead of
                # just the Customer/Farm selected at the top of the page.
                try:
                    df_sales_feed_summary = load_sales_data()
                except Exception:
                    df_sales_feed_summary = None

                _feed_qty_by_code = {}
                if df_sales_feed_summary is not None and len(df_sales_feed_summary) > 0:
                    _sales_fs = df_sales_feed_summary.copy()
                    _sales_fs["Quantity"] = pd.to_numeric(_sales_fs["Quantity"], errors="coerce").fillna(0)
                    # Rows removed via the recycle-bin in the Sales Details
                    # table above are written back to the Sheet as
                    # Settle = 'Yes' — exclude them here too, so a deletion
                    # made there also reduces the totals shown in this table.
                    _sales_fs["Settle"] = _sales_fs["Settle"].astype(str)
                    _sales_fs = _sales_fs[~_sales_fs["Settle"].str.strip().str.lower().eq("yes")]
                    _feed_mask_fs = _sales_fs["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")
                    _sales_fs = _sales_fs[_feed_mask_fs]
                    _sales_fs["_CodeKey"] = _sales_fs["Customer Code"].astype(str).str.strip().str.lower()
                    _sales_fs["_DescKey"] = _sales_fs["Item Description"].astype(str).str.strip().str.upper()
                    for _code_key, _grp in _sales_fs.groupby("_CodeKey"):
                        _feed_qty_by_code[_code_key] = _grp.groupby("_DescKey")["Quantity"].sum().to_dict()

                def _feed_summary_code(cust_name, farm_name):
                    _match = customer_df[
                        (customer_df["Customer Name"] == cust_name) & (customer_df["Farm Name with Code"] == farm_name)
                    ]
                    if len(_match) == 0:
                        return ""
                    for _cand in _CUSTOMER_CODE_COLUMN_CANDIDATES:
                        if _cand in customer_df.columns:
                            _val = str(_match.iloc[0].get(_cand, "")).strip()
                            if _val and _val.lower() != "nan":
                                return _val
                    return ""

                def _escape_html_feed_summary(v):
                    return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

                _feed_cols_used = _feed_config["feed_order"] if _feed_config else []
                _limit_factors_used = _feed_config["limit_factors"] if _feed_config else {}

                # Attach Zone (from Customer List.xlsx) for filtering.
                _zone_lookup_feed = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                    subset=["Customer Name", "Farm Name with Code"]
                ).rename(columns={"Customer Name": "Customer"})
                _farm_species_density_feed = _farm_species_density_feed.merge(
                    _zone_lookup_feed, on=["Customer", "Farm Name with Code"], how="left"
                )

                _zones_feed = sorted(
                    {str(z).strip() for z in _farm_species_density_feed["Zone"].tolist()
                     if str(z).strip() and str(z).strip().lower() != "nan"}
                )
                if _zones_feed:
                    _selected_zones_feed = st.multiselect(
                        "Select Zone(s)    ", options=_zones_feed, default=_zones_feed, key="feed_limit_zone_filter"
                    )
                else:
                    _selected_zones_feed = None
                    st.caption("No Zone information found on the customer list — showing unfiltered.")

                _farm_species_density_feed = _farm_species_density_feed.sort_values(
                    by=["Customer", "Farm Name with Code"]
                )

                if _selected_zones_feed is not None and not _selected_zones_feed:
                    st.info("Select at least one zone above to display this table.")
                else:
                    if _selected_zones_feed is not None:
                        _feed_table_rows = _farm_species_density_feed[
                            _farm_species_density_feed["Zone"].astype(str).str.strip().isin(_selected_zones_feed)
                        ]
                    else:
                        _feed_table_rows = _farm_species_density_feed

                    if len(_feed_table_rows) == 0:
                        st.info("No farms found for the selected zone(s).")
                    else:
                        if not _feed_config:
                            st.caption(
                                f"No NANAMI/EGO feed mapping is defined for '{_selected_species_feed}' — "
                                "showing Total Density only."
                            )

                        _header_cols = ["Customer Name", "Farm Name with Code", f"{_selected_species_feed} Total Density"]
                        _header_cols += _feed_cols_used

                        _header_html = "".join(
                            f"<th style='padding:6px 10px;border-bottom:2px solid #ccc;text-align:left;"
                            f"white-space:nowrap;'>{_escape_html_feed_summary(c)}</th>"
                            for c in _header_cols
                        )
                        _rows_html = ""
                        for _, _frow in _feed_table_rows.iterrows():
                            _cust_name_f = _frow["Customer"]
                            _farm_name_f = _frow["Farm Name with Code"]
                            _density_f = _frow["_TotalDensity"]
                            _code_f = _feed_summary_code(_cust_name_f, _farm_name_f).strip().lower()

                            _cells_html = (
                                f"<td style='padding:6px 10px;border-bottom:1px solid #eee;white-space:nowrap;'>"
                                f"{_escape_html_feed_summary(_cust_name_f)}</td>"
                                f"<td style='padding:6px 10px;border-bottom:1px solid #eee;white-space:nowrap;'>"
                                f"{_escape_html_feed_summary(_farm_name_f)}</td>"
                                f"<td style='padding:6px 10px;border-bottom:1px solid #eee;white-space:nowrap;'>"
                                f"{_density_f:,.2f}</td>"
                            )

                            for _feed_label in _feed_cols_used:
                                _qty_f = _feed_qty_by_code.get(_code_f, {}).get(_feed_label.upper(), 0)
                                _limit_f = _limit_factors_used.get(_feed_label)
                                _limit_val_f = _limit_f * _density_f if _limit_f is not None else None

                                _cell_style = "padding:6px 10px;border-bottom:1px solid #eee;white-space:nowrap;"
                                if _qty_f <= 0:
                                    _cell_text = "-"
                                elif _limit_val_f is not None and _qty_f > _limit_val_f and _limit_val_f > 0:
                                    _pct_over = (_qty_f - _limit_val_f) / _limit_val_f * 100
                                    _cell_style += "background:#ff4d4d;color:#fff;font-weight:bold;"
                                    _cell_text = f"{_qty_f:,.0f} (+{_pct_over:,.1f}%)"
                                else:
                                    _cell_style += "background:#d4edda;"
                                    _cell_text = f"{_qty_f:,.0f}"

                                _cells_html += f"<td style='{_cell_style}'>{_escape_html_feed_summary(_cell_text)}</td>"

                            _rows_html += f"<tr>{_cells_html}</tr>"

                        st.markdown(
                            "<div style='overflow-x:auto; width:100%;'>"
                            "<table style='width:100%; border-collapse:collapse; font-size:0.9rem;'>"
                            f"<thead><tr>{_header_html}</tr></thead>"
                            f"<tbody>{_rows_html}</tbody>"
                            "</table></div>",
                            unsafe_allow_html=True,
                        )
                        st.caption(
                            f"{len(_feed_table_rows)} farm(s) shown. Red cells exceed that size's "
                            "\"Do not exceed\" limit (factor × Total Density); the bracketed value shows how far "
                            "over the limit the total is, as a percentage: (total - limit) / limit * 100."
                        )
    else:
        st.info("No records available yet to build this table.")


if _nav == '🗓️ Last Visit Date Report':
    # =========================================================================
    # LAST VISIT DATE REPORT. For every Customer + Farm, shows:
    #   Customer Name | Farm Name with Code | Zone | Status |
    #   Data Entered Latest Date | Due Date
    #
    # Status = "FULL H" when every pond that farm has ever had a saved record
    # for is currently at Full Harvest (same per-pond Full Harvest check used
    # throughout this file: Harvest Type 2 first, then Harvest Type, on that
    # pond's own most recent saved record) — otherwise "Running".
    #
    # Data Entered Latest Date = the most recent Date across ALL of that
    # farm's saved records (any pond, any row) — i.e. the last time anything
    # was entered for this farm.
    #
    # Due Date = days elapsed between today and Data Entered Latest Date
    # (today's date minus that date, in days).
    #
    # Entirely read-only, self-contained (own local Zone lookup and Full
    # Harvest check), so it works on its own regardless of the sections above.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 🗓️ Last Visit Date Report")

    df_all_for_last_visit = load_data()
    _last_visit_required = {"Customer", "Farm Name with Code", "Pond Number", "Date",
                             "Harvest Type", "Harvest Type 2"}
    if len(df_all_for_last_visit) > 0 and _last_visit_required.issubset(df_all_for_last_visit.columns):
        df_all_for_last_visit = df_all_for_last_visit.copy()
        df_all_for_last_visit["_ParsedDate"] = pd.to_datetime(df_all_for_last_visit["Date"], errors="coerce")

        # Latest saved record per Customer+Farm+Pond, same rule used elsewhere
        # in this file — used only to determine each pond's Full Harvest
        # status for the farm-level "Status" column below.
        _latest_per_pond_last_visit = (
            df_all_for_last_visit.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
            .last()
        )

        def _is_full_harvest_pond_last_visit(prow):
            _t = str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()
            return "full" in _t.lower()

        _latest_per_pond_last_visit["_IsFullH"] = _latest_per_pond_last_visit.apply(
            _is_full_harvest_pond_last_visit, axis=1
        )
        _farm_full_h_status_last_visit = (
            _latest_per_pond_last_visit.groupby(["Customer", "Farm Name with Code"])
            .agg(_TotalPonds=("Pond Number", "nunique"), _FullHPonds=("_IsFullH", "sum"))
            .reset_index()
        )
        _farm_full_h_status_last_visit["Status"] = _farm_full_h_status_last_visit.apply(
            lambda r: "FULL H" if r["_FullHPonds"] >= r["_TotalPonds"] and r["_TotalPonds"] > 0 else "Running",
            axis=1,
        )

        # Data Entered Latest Date — the most recent Date across ALL saved
        # records for that farm (any pond, any row), not just the latest
        # record per pond.
        _farm_latest_date = (
            df_all_for_last_visit.dropna(subset=["_ParsedDate"])
            .groupby(["Customer", "Farm Name with Code"])["_ParsedDate"]
            .max()
            .reset_index()
            .rename(columns={"_ParsedDate": "_LatestDateParsed"})
        )

        _farm_last_visit = _farm_full_h_status_last_visit[
            ["Customer", "Farm Name with Code", "Status"]
        ].merge(_farm_latest_date, on=["Customer", "Farm Name with Code"], how="left")

        _today_last_visit = pd.Timestamp(date.today())
        _farm_last_visit["Data Entered Latest Date"] = _farm_last_visit["_LatestDateParsed"].dt.strftime(
            "%Y-%m-%d"
        ).fillna("-")
        _farm_last_visit["Due Date"] = _farm_last_visit["_LatestDateParsed"].apply(
            lambda d: str((_today_last_visit - d).days) if pd.notna(d) else "-"
        )
        _farm_last_visit = _farm_last_visit.drop(columns=["_LatestDateParsed"])

        # Attach Zone (from Customer List.xlsx), same lookup pattern used by
        # the Running List / Species Summary / Feed Usage sections above.
        _zone_lookup_last_visit = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
            subset=["Customer Name", "Farm Name with Code"]
        ).rename(columns={"Customer Name": "Customer"})
        _farm_last_visit = _farm_last_visit.merge(
            _zone_lookup_last_visit, on=["Customer", "Farm Name with Code"], how="left"
        )
        _farm_last_visit = _farm_last_visit.rename(columns={"Customer": "Customer Name"})

        _last_visit_display_cols = [
            "Customer Name", "Farm Name with Code", "Zone", "Status",
            "Data Entered Latest Date", "Due Date",
        ]

        _zones_last_visit = sorted(
            {str(z).strip() for z in _farm_last_visit["Zone"].tolist()
             if str(z).strip() and str(z).strip().lower() != "nan"}
        )
        if _zones_last_visit:
            _selected_zones_last_visit = st.multiselect(
                "Select Zone(s)     ", options=_zones_last_visit, default=_zones_last_visit,
                key="last_visit_zone_filter"
            )
            if not _selected_zones_last_visit:
                st.info("Select at least one zone above to display the last visit date report.")
            else:
                _filtered_last_visit = _farm_last_visit[
                    _farm_last_visit["Zone"].astype(str).str.strip().isin(_selected_zones_last_visit)
                ].sort_values(by=["Customer Name", "Farm Name with Code"])
                st.dataframe(
                    _filtered_last_visit[_last_visit_display_cols], use_container_width=True, hide_index=True
                )
                st.caption(f"{len(_filtered_last_visit)} farm(s) shown.")
        else:
            _farm_last_visit = _farm_last_visit.sort_values(by=["Customer Name", "Farm Name with Code"])
            st.dataframe(_farm_last_visit[_last_visit_display_cols], use_container_width=True, hide_index=True)
            st.caption("No Zone information found on the customer list — showing unfiltered.")
    else:
        st.info("No records available yet to build the last visit date report.")


if _nav == '⚠️ Risk Assessment of Running Farms':
    # =========================================================================
    # RISK ASSESSMENT OF RUNNING FARMS — ZONE WISE.
    #
    # One row per RUNNING farm (a farm that does NOT yet have every pond at
    # Full H — same definition as the Running List above), for the selected
    # Zone(s):
    #   Zone | Customer Name | Farm Name with Code | Last Farm Visit Date |
    #   Total Feed Quantity | Total Feed Sales Amount | Harvested Quantity |
    #   Estimated Biomass Quantity | Harvested Value | Expected Harvest Value |
    #   Harvest to Sale (%) | Risk
    #
    #   Last Farm Visit Date       = latest Date across all of the farm's saved records.
    #   Total Feed Quantity / Amt  = FEED items (Item No. starts with "FEED") in the
    #                                Sales Details sheet for the farm's Customer Code,
    #                                excluding rows already marked Settle = 'Yes'.
    #   Harvested Quantity         = every harvest event ever saved for the farm's ponds
    #                                (both harvest slots, de-duplicated; a combined
    #                                "2000 (2)" entry counts as that pond's share).
    #   Estimated Biomass Quantity = sum of each not-Full-H pond's latest
    #                                "Expect Harvest (KG)".
    #   Harvested Value            = sum of (harvest KG x price per KG) per harvest event.
    #   Expected Harvest Value     = sum of (pond's Expect Harvest KG x price per KG), using
    #                                that pond's latest ABW.
    #   Price per KG               = 1500 + 20 for every 1 g of ABW above 10 (same formula
    #                                as "Estimated Harvest Value" in All Harvest Details);
    #                                RISK_DEFAULT_PRICE_PER_KG is used when ABW is blank.
    #   Harvest to Sale (%)        = (Harvested Value + Expected Harvest Value) / Total Feed
    #                                Sales Amount  — how many times the crop covers the feed
    #                                bill still outstanding.
    #   Risk                       = High / Medium / Low from the thresholds below.
    #
    # Entirely read-only; self-contained (own parsers / lookups).
    # =========================================================================
    st.markdown("---")
    st.markdown("#### ⚠️ Risk Assessment of Running Farms")

    RISK_FEED_PREFIX = "FEED"
    RISK_BASE_PRICE_PER_KG = 1500        # price per KG at ABW = RISK_BASE_ABW
    RISK_PRICE_PER_ABW_GRAM = 20         # +/- per 1 g of ABW away from RISK_BASE_ABW
    RISK_BASE_ABW = 10
    RISK_DEFAULT_PRICE_PER_KG = 1580     # used when a pond / harvest has no usable ABW
    RISK_HIGH_BELOW = 1.0                # Harvest to Sale below 100%  -> High
    RISK_MEDIUM_BELOW = 2.0              # 100% up to (not incl.) 200% -> Medium, else Low


    def _risk_escape(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


    def _risk_parse_kg(raw_value):
        """Plain number, or a combined multi-pond figure like '2000 (2)' ->
        per-pond share (2000 / 2). Unparseable -> NaN."""
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _m = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", _s)
        if _m:
            _total = pd.to_numeric(_m.group(1).replace(",", ""), errors="coerce")
            _count = pd.to_numeric(_m.group(2), errors="coerce")
            if pd.notna(_total) and pd.notna(_count) and _count > 0:
                return _total / _count
            return float("nan")
        return pd.to_numeric(_s.replace(",", ""), errors="coerce")


    def _risk_parse_abw(raw_value):
        """Plain number, or a range like '9-11' -> midpoint. Unparseable -> NaN."""
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _m = re.match(r"^(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)$", _s)
        if _m:
            _lo = pd.to_numeric(_m.group(1), errors="coerce")
            _hi = pd.to_numeric(_m.group(2), errors="coerce")
            return (_lo + _hi) / 2 if pd.notna(_lo) and pd.notna(_hi) else float("nan")
        return pd.to_numeric(_s, errors="coerce")


    def _risk_price_per_kg(abw_raw):
        _abw = _risk_parse_abw(abw_raw)
        if pd.isna(_abw):
            return RISK_DEFAULT_PRICE_PER_KG
        return max(RISK_BASE_PRICE_PER_KG + RISK_PRICE_PER_ABW_GRAM * (_abw - RISK_BASE_ABW), 0)


    def _risk_customer_code(cust_name, farm_name):
        _match = customer_df[
            (customer_df["Customer Name"] == cust_name) & (customer_df["Farm Name with Code"] == farm_name)
        ]
        if len(_match) == 0:
            return ""
        for _cand in _CUSTOMER_CODE_COLUMN_CANDIDATES:
            if _cand in customer_df.columns:
                _val = str(_match.iloc[0].get(_cand, "")).strip()
                if _val and _val.lower() != "nan":
                    return _val
        return ""


    def _risk_label(ratio):
        if pd.isna(ratio):
            return "-"
        if ratio < RISK_HIGH_BELOW:
            return "High"
        if ratio < RISK_MEDIUM_BELOW:
            return "Medium"
        return "Low"


    df_risk_src = load_data()
    _risk_required = {"Customer", "Farm Name with Code", "Pond Number", "Date", "ABW",
                      "Expect Harvest (KG)", "Harvest Type", "Harvest Type 2"}
    if len(df_risk_src) > 0 and _risk_required.issubset(df_risk_src.columns):
        df_risk_src = df_risk_src.copy()
        df_risk_src["_ParsedDate"] = pd.to_datetime(df_risk_src["Date"], errors="coerce")
        _risk_keys = ["Customer", "Farm Name with Code"]
        _risk_pond_keys = _risk_keys + ["Pond Number"]

        # Latest saved record per pond, and Full H status (2nd harvest slot wins).
        _risk_latest = (
            df_risk_src.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby(_risk_pond_keys, as_index=False)
            .last()
        )
        _risk_latest["_IsFullH"] = _risk_latest.apply(
            lambda p: "full" in (str(p.get("Harvest Type 2", "")).strip()
                                 or str(p.get("Harvest Type", "")).strip()).lower(),
            axis=1,
        )

        # Running farms = not every pond is Full H.
        _risk_farm_status = (
            _risk_latest.groupby(_risk_keys)
            .agg(_TotalPonds=("Pond Number", "nunique"), _FullHPonds=("_IsFullH", "sum"))
            .reset_index()
        )
        _risk_farms = _risk_farm_status[
            _risk_farm_status["_FullHPonds"] < _risk_farm_status["_TotalPonds"]
        ][_risk_keys].copy()

        # Last Farm Visit Date — latest Date across ALL of the farm's records.
        _risk_last_visit = (
            df_risk_src.dropna(subset=["_ParsedDate"])
            .groupby(_risk_keys)["_ParsedDate"].max()
            .reset_index()
            .rename(columns={"_ParsedDate": "_LastVisit"})
        )

        # Estimated Biomass Quantity + Expected Harvest Value — ponds not at Full H.
        _risk_open = _risk_latest[~_risk_latest["_IsFullH"]].copy()
        _risk_open["_ExpectKG"] = pd.to_numeric(_risk_open["Expect Harvest (KG)"], errors="coerce")
        _risk_open["_ExpectValue"] = _risk_open["_ExpectKG"] * _risk_open["ABW"].apply(_risk_price_per_kg)
        _risk_open_roll = (
            _risk_open.groupby(_risk_keys)
            .agg(_Biomass=("_ExpectKG", "sum"), _ExpectedValue=("_ExpectValue", "sum"))
            .reset_index()
        )

        # Harvested Quantity + Harvested Value — every harvest event, both slots,
        # de-duplicated per pond (same idea as the Pond Timeline).
        _risk_events, _risk_seen = [], set()
        for _, _rw in df_risk_src.iterrows():
            for _sfx in ("", " 2"):
                _h_type = str(_rw.get(f"Harvest Type{_sfx}", "")).strip()
                if not _h_type:
                    continue
                _kg_raw = str(_rw.get(f"Harvest KG{_sfx}", "")).strip()
                _kg = _risk_parse_kg(_kg_raw)
                if pd.isna(_kg):
                    continue
                _abw_raw = str(_rw.get(f"Harvest ABW{_sfx}", "")).strip()
                _h_date = str(_rw.get(f"Harvest Date{_sfx}", "")).strip() or str(_rw.get("Date", "")).strip()
                _key = (_rw["Customer"], _rw["Farm Name with Code"], _rw["Pond Number"],
                        _h_date, _h_type.lower(), _kg_raw, _abw_raw)
                if _key in _risk_seen:
                    continue
                _risk_seen.add(_key)
                _risk_events.append({
                    "Customer": _rw["Customer"],
                    "Farm Name with Code": _rw["Farm Name with Code"],
                    "_HKG": _kg,
                    "_HValue": _kg * _risk_price_per_kg(_abw_raw),
                })
        if _risk_events:
            _risk_harvest_roll = (
                pd.DataFrame(_risk_events).groupby(_risk_keys)
                .agg(_HarvestedKG=("_HKG", "sum"), _HarvestedValue=("_HValue", "sum"))
                .reset_index()
            )
        else:
            _risk_harvest_roll = pd.DataFrame(columns=_risk_keys + ["_HarvestedKG", "_HarvestedValue"])

        # Feed totals per Customer Code (FEED items, not already settled).
        _risk_feed_by_code = {}
        try:
            _risk_sales = load_sales_data()
        except Exception:
            _risk_sales = None
        if _risk_sales is not None and len(_risk_sales) > 0:
            _rs = _risk_sales.copy()
            _rs["Quantity"] = pd.to_numeric(_rs["Quantity"], errors="coerce").fillna(0)
            _rs["Sales Amt"] = pd.to_numeric(_rs["Sales Amt"], errors="coerce").fillna(0)
            _rs = _rs[~_rs["Settle"].astype(str).str.strip().str.lower().eq("yes")]
            _rs = _rs[_rs["Item No."].astype(str).str.strip().str.upper().str.startswith(RISK_FEED_PREFIX)]
            _rs["_CodeKey"] = _rs["Customer Code"].astype(str).str.strip().str.lower()
            for _code_key, _g in _rs.groupby("_CodeKey"):
                _risk_feed_by_code[_code_key] = (_g["Quantity"].sum(), _g["Sales Amt"].sum())

        # Assemble one row per running farm.
        _risk_table = (
            _risk_farms.merge(_risk_last_visit, on=_risk_keys, how="left")
            .merge(_risk_open_roll, on=_risk_keys, how="left")
            .merge(_risk_harvest_roll, on=_risk_keys, how="left")
        )
        for _c in ["_Biomass", "_ExpectedValue", "_HarvestedKG", "_HarvestedValue"]:
            _risk_table[_c] = _risk_table[_c].fillna(0)

        _risk_zone_lookup = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
            subset=["Customer Name", "Farm Name with Code"]
        ).rename(columns={"Customer Name": "Customer"})
        _risk_table = _risk_table.merge(_risk_zone_lookup, on=_risk_keys, how="left")
        _risk_table["Zone"] = _risk_table["Zone"].fillna("").astype(str).str.strip()

        _risk_table["_Code"] = _risk_table.apply(
            lambda r: _risk_customer_code(r["Customer"], r["Farm Name with Code"]).strip().lower(), axis=1
        )
        _risk_table["_FeedQty"] = _risk_table["_Code"].map(lambda c: _risk_feed_by_code.get(c, (0, 0))[0])
        _risk_table["_FeedAmt"] = _risk_table["_Code"].map(lambda c: _risk_feed_by_code.get(c, (0, 0))[1])
        _risk_table["_Ratio"] = _risk_table.apply(
            lambda r: (r["_HarvestedValue"] + r["_ExpectedValue"]) / r["_FeedAmt"] if r["_FeedAmt"] > 0 else float("nan"),
            axis=1,
        )
        _risk_table["_Risk"] = _risk_table["_Ratio"].apply(_risk_label)

        if len(_risk_table) == 0:
            st.info("No running farms — every farm's ponds are fully harvested.")
        else:
            _risk_zones = sorted({z for z in _risk_table["Zone"].tolist() if z and z.lower() != "nan"})
            if _risk_zones:
                _risk_selected_zones = st.multiselect(
                    "Select Zone(s) for Risk Assessment", options=_risk_zones, default=_risk_zones,
                    key="risk_zone_filter",
                )
                _risk_rows = _risk_table[_risk_table["Zone"].isin(_risk_selected_zones)]
            else:
                _risk_selected_zones = None
                _risk_rows = _risk_table
                st.caption("No Zone information found on the customer list — showing unfiltered.")

            if _risk_selected_zones is not None and not _risk_selected_zones:
                st.info("Select at least one zone above to display the risk assessment.")
            elif len(_risk_rows) == 0:
                st.info("No running farms found for the selected zone(s).")
            else:
                _risk_rows = _risk_rows.sort_values(by=["Zone", "Customer", "Farm Name with Code"])
                _risk_headers = [
                    "Zone", "Customer Name", "Farm Name with Code", "Last Farm Visit Date",
                    "Total Feed Quantity", "Total Feed Sales Amount", "Harvested Quantity",
                    "Estimated Biomass Quantity", "Harvested Value", "Expected Harvest Value",
                    "Harvest to Sale (%)", "Risk",
                ]
                _risk_right_cols = set(_risk_headers[4:11])
                _risk_th = "".join(
                    f"<th style='padding:4px 5px;border-bottom:2px solid #ccc;white-space:normal;"
                    f"word-break:break-word;vertical-align:bottom;"
                    f"text-align:{'right' if h in _risk_right_cols else 'left'};'>{_risk_escape(h)}</th>"
                    for h in _risk_headers
                )
                _risk_risk_style = {
                    "High": "background:#ff4d4d;color:#fff;font-weight:bold;",
                    "Medium": "background:#fff3cd;font-weight:bold;",
                    "Low": "background:#d4edda;font-weight:bold;",
                }
                _risk_body = ""
                for _, _r in _risk_rows.iterrows():
                    _visit = _r["_LastVisit"].strftime("%Y-%m-%d") if pd.notna(_r["_LastVisit"]) else "-"
                    _ratio_txt = f"{_r['_Ratio'] * 100:,.2f}%" if pd.notna(_r["_Ratio"]) else "-"
                    _cells = [
                        _r["Zone"] or "-", _r["Customer"], _r["Farm Name with Code"], _visit,
                        f"{_r['_FeedQty']:,.0f}", f"{_r['_FeedAmt']:,.0f}", f"{_r['_HarvestedKG']:,.2f}",
                        f"{_r['_Biomass']:,.2f}", f"{_r['_HarvestedValue']:,.0f}", f"{_r['_ExpectedValue']:,.0f}",
                        _ratio_txt, _r["_Risk"],
                    ]
                    _tds = ""
                    for _h, _v in zip(_risk_headers, _cells):
                        _style = "padding:4px 5px;border-bottom:1px solid #eee;white-space:normal;word-break:break-word;"
                        if _h in _risk_right_cols:
                            _style += "text-align:right;"
                        if _h == "Risk":
                            _style += _risk_risk_style.get(_v, "")
                        _tds += f"<td style='{_style}'>{_risk_escape(_v)}</td>"
                    _risk_body += f"<tr>{_tds}</tr>"

                st.markdown(
                    f"**Risk Assessment of the Running Farms - {date.today().strftime('%Y/%m/%d')}**",
                )
                st.markdown(
                    "<div style='width:100%;'>"
                    "<table style='width:100%; table-layout:fixed; border-collapse:collapse; font-size:0.75rem;'>"
                    "<colgroup>"
                    "<col style='width:6%'><col style='width:11%'><col style='width:13%'><col style='width:8%'>"
                    "<col style='width:7%'><col style='width:9%'><col style='width:8%'><col style='width:8%'>"
                    "<col style='width:9%'><col style='width:9%'><col style='width:7%'><col style='width:5%'>"
                    "</colgroup>"
                    f"<thead><tr>{_risk_th}</tr></thead><tbody>{_risk_body}</tbody></table></div>",
                    unsafe_allow_html=True,
                )
                st.caption(
                    f"{len(_risk_rows)} running farm(s) shown. Harvest to Sale (%) = (Harvested Value + Expected "
                    "Harvest Value) / Total Feed Sales Amount (unsettled FEED sales only). Risk: "
                    f"High below {RISK_HIGH_BELOW * 100:,.0f}%, Medium {RISK_HIGH_BELOW * 100:,.0f}%–"
                    f"{RISK_MEDIUM_BELOW * 100:,.0f}%, Low {RISK_MEDIUM_BELOW * 100:,.0f}% and above. "
                    f"Price per KG = {RISK_BASE_PRICE_PER_KG:,} + {RISK_PRICE_PER_ABW_GRAM} per 1 g of ABW above "
                    f"{RISK_BASE_ABW} ({RISK_DEFAULT_PRICE_PER_KG:,} when ABW is blank)."
                )
    else:
        st.info("No records available yet to build the risk assessment.")


if _nav == '📑 Feed Limit Report — Zone & Species Wise':
    # =========================================================================
    # FEED LIMIT REPORT — ZONE & SPECIES WISE (NEW SECTION).
    #
    # One row per Customer + Farm (for the selected Zone(s) and Species
    # Culture), laid out like the Excel feed-limit sheet:
    #   Customer Name | Farm Name with Code | <Species> Density |
    #   one column per feed size (1, 1S, 2S, 3S, 3M, 3L, 4) |
    #   Last Purchased | Last Order
    #
    # Each size cell shows "purchased / limit" (just the limit when nothing
    # has been bought yet). Colors: blue = purchased within the limit, orange =
    # purchased MORE than the limit, white = nothing purchased yet.
    #
    # Limit rules (Total Density = that farm's density for the selected
    # species, INCLUDING Full H ponds — same basis as the Feed Usage table):
    #   * limit = size factor x density used, where the factor is the same one
    #     used elsewhere on this page (_FEED_SPECIES_CONFIG);
    #   * density used = Total Density for most sizes, but only 75% of it for
    #     NANAMI 3M / EGO - 03M, 50% for NANAMI 3L / EGO - 03L and 25% for
    #     NANAMI 4 / EGO - 04L (see FR_LIMIT_PCT_OVERRIDES below).
    #
    # Entirely read-only and self-contained; nothing above is touched.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 📑 Feed Limit Report — Zone & Species Wise")

    # Share of Total Density used for the limit calculation of these sizes:
    # limit = size factor x (Total Density x share), e.g. NANAMI 3M on 600,000:
    # (750 / 100000) x (600000 x 75 / 100) = 3375.
    FR_LIMIT_PCT_OVERRIDES = {
        "NANAMI 3M": 0.75, "EGO - 03M": 0.75,
        "NANAMI 3L": 0.50, "EGO - 03L": 0.50,
        "NANAMI 4": 0.25, "EGO - 04L": 0.25,
    }
    # Factor for sizes that have none in _FEED_SPECIES_CONFIG (NANAMI 4 was
    # missing there; set to the same factor as EGO - 04L).
    FR_EXTRA_FACTORS = {"NANAMI 4": 1000 / 100000}
    FR_COLOR_WITHIN = "#00B0F0"   # purchased, within limit
    FR_COLOR_OVER = "#FFC000"     # purchased, over limit
    FR_COLOR_NONE = "#ffffff"     # nothing purchased


    def _fr_escape(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


    def _fr_fmt(v):
        _t = f"{v:,.1f}"
        if _t.endswith(".0"):
            _t = _t[:-2]
        return _t


    def _fr_short_size(label):
        _s = re.sub(r"^NANAMI\s*", "", str(label), flags=re.IGNORECASE)
        _s = re.sub(r"^EGO\s*-\s*0?", "", _s, flags=re.IGNORECASE)
        return _s


    def _fr_order_label(desc):
        _l = str(desc)
        _l = re.sub(r"(?i)\bnanami\b", "N", _l)
        _l = re.sub(r"(?i)\bego\b", "E", _l)
        return _l


    def _fr_customer_code(cust_name, farm_name):
        _match = customer_df[
            (customer_df["Customer Name"] == cust_name) & (customer_df["Farm Name with Code"] == farm_name)
        ]
        if len(_match) == 0:
            return ""
        for _cand in _CUSTOMER_CODE_COLUMN_CANDIDATES:
            if _cand in customer_df.columns:
                _val = str(_match.iloc[0].get(_cand, "")).strip()
                if _val and _val.lower() != "nan":
                    return _val
        return ""


    df_fr_src = load_data()
    _fr_required = {"Customer", "Farm Name with Code", "Pond Number", "Date",
                    "Density", "Species Culture", "Harvest Type", "Harvest Type 2"}
    if len(df_fr_src) > 0 and _fr_required.issubset(df_fr_src.columns):
        df_fr_src = df_fr_src.copy()
        df_fr_src["_ParsedDate"] = pd.to_datetime(df_fr_src["Date"], errors="coerce")

        # Farms where every pond is Full H are left out (nothing running).
        _fr_latest = (
            df_fr_src.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
            .last()
        )
        _fr_latest["_IsFullH"] = _fr_latest.apply(
            lambda p: "full" in (str(p.get("Harvest Type 2", "")).strip()
                                 or str(p.get("Harvest Type", "")).strip()).lower(),
            axis=1,
        )
        _fr_farm_status = (
            _fr_latest.groupby(["Customer", "Farm Name with Code"])
            .agg(_TotalPonds=("Pond Number", "nunique"), _FullHPonds=("_IsFullH", "sum"))
            .reset_index()
        )
        _fr_running_farms = _fr_farm_status[
            _fr_farm_status["_FullHPonds"] < _fr_farm_status["_TotalPonds"]
        ][["Customer", "Farm Name with Code"]]

        # Density per pond = most recent row where Density was actually filled
        # in (includes Full H ponds), tagged with that row's species.
        # Full H status per pond (latest record) — used to drop a farm from a
        # species' list once ALL of that species' ponds on the farm are Full H.
        _fr_fullh_lookup = {
            (_r["Customer"], _r["Farm Name with Code"], _r["Pond Number"]): bool(_r["_IsFullH"])
            for _, _r in _fr_latest.iterrows()
        }
        _fr_density_rows = []
        for _fr_key, _fr_grp in df_fr_src.groupby(["Customer", "Farm Name with Code", "Pond Number"]):
            _fr_g = _fr_grp.dropna(subset=["_ParsedDate"]).sort_values("_ParsedDate", ascending=False)
            for _, _fr_r in _fr_g.iterrows():
                _fr_d = pd.to_numeric(_fr_r.get("Density", ""), errors="coerce")
                if pd.notna(_fr_d):
                    _fr_density_rows.append({
                        "Customer": _fr_key[0], "Farm Name with Code": _fr_key[1],
                        "Density": _fr_d, "_Species": str(_fr_r.get("Species Culture", "")).strip(),
                        "_IsFullH": _fr_fullh_lookup.get(_fr_key, False),
                    })
                    break
        _fr_density_pool = pd.DataFrame(_fr_density_rows, columns=["Customer", "Farm Name with Code", "Density", "_Species", "_IsFullH"])
        _fr_density_pool = _fr_density_pool[_fr_density_pool["_Species"] != ""]

        _fr_species_options = sorted(_fr_density_pool["_Species"].unique().tolist())
        if not _fr_species_options:
            st.info("No Species Culture values found on any saved record.")
        else:
            _fr_species = st.selectbox("Species Culture   ", options=_fr_species_options, key="fr_species_select")

            # Density still includes Full H ponds, but a farm is listed only while it
            # has at least one pond of the SELECTED species that is not Full H yet
            # (so a farm whose Vannamei ponds are all Full H drops off the Vannamei
            # list, and the same for Monodon).
            _fr_species_pool = _fr_density_pool[_fr_density_pool["_Species"] == _fr_species].copy()
            _fr_species_pool["_RunningPond"] = (~_fr_species_pool["_IsFullH"].astype(bool)).astype(int)
            _fr_farms = (
                _fr_species_pool
                .groupby(["Customer", "Farm Name with Code"])
                .agg(_TotalDensity=("Density", "sum"), _RunningPonds=("_RunningPond", "sum"))
                .reset_index()
            )
            _fr_farms = _fr_farms[_fr_farms["_RunningPonds"] > 0].drop(columns=["_RunningPonds"])

            _fr_cfg = None
            for _k, _v in _FEED_SPECIES_CONFIG.items():
                if _k in _fr_species.strip().lower():
                    _fr_cfg = _v
                    break

            if len(_fr_farms) == 0:
                st.info(f"No running farms currently have ponds of '{_fr_species}'.")
            else:
                _fr_zone_lookup = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                    subset=["Customer Name", "Farm Name with Code"]
                ).rename(columns={"Customer Name": "Customer"})
                _fr_farms = _fr_farms.merge(_fr_zone_lookup, on=["Customer", "Farm Name with Code"], how="left")
                _fr_zones = sorted({str(z).strip() for z in _fr_farms["Zone"].tolist()
                                    if str(z).strip() and str(z).strip().lower() != "nan"})
                if _fr_zones:
                    _fr_sel_zones = st.multiselect(
                        "Select Zone(s)      ", options=_fr_zones, default=_fr_zones, key="fr_zone_filter"
                    )
                else:
                    _fr_sel_zones = None
                    st.caption("No Zone information found on the customer list — showing unfiltered.")

                if _fr_sel_zones is not None and not _fr_sel_zones:
                    st.info("Select at least one zone above to display this report.")
                else:
                    _fr_rows = (
                        _fr_farms[_fr_farms["Zone"].astype(str).str.strip().isin(_fr_sel_zones)]
                        if _fr_sel_zones is not None else _fr_farms
                    ).sort_values(by=["Customer", "Farm Name with Code"])

                    if len(_fr_rows) == 0:
                        st.info("No farms found for the selected zone(s).")
                    else:
                        if not _fr_cfg:
                            st.caption(
                                f"No NANAMI/EGO feed mapping is defined for '{_fr_species}' — showing Density only."
                            )
                        _fr_sizes = _fr_cfg["feed_order"] if _fr_cfg else []
                        _fr_factors = _fr_cfg["limit_factors"] if _fr_cfg else {}

                        # Feed purchases per Customer Code (FEED items, not settled).
                        _fr_qty_by_code, _fr_last_by_code = {}, {}
                        try:
                            _fr_sales = load_sales_data()
                        except Exception:
                            _fr_sales = None
                        if _fr_sales is not None and len(_fr_sales) > 0:
                            _fs = _fr_sales.copy()
                            _fs["Quantity"] = pd.to_numeric(_fs["Quantity"], errors="coerce").fillna(0)
                            _fs = _fs[~_fs["Settle"].astype(str).str.strip().str.lower().eq("yes")]
                            _fs = _fs[_fs["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")]
                            _fs["_CodeKey"] = _fs["Customer Code"].astype(str).str.strip().str.lower()
                            _fs["_DescKey"] = _fs["Item Description"].astype(str).str.strip().str.upper()
                            _fs["_ParsedDate"] = pd.to_datetime(_fs["Date"], errors="coerce")
                            for _ck, _g in _fs.groupby("_CodeKey"):
                                _fr_qty_by_code[_ck] = _g.groupby("_DescKey")["Quantity"].sum().to_dict()
                            _fs_pos = _fs[(_fs["Quantity"] > 0)].dropna(subset=["_ParsedDate"])
                            for _ck, _g in _fs_pos.groupby("_CodeKey"):
                                _ld = _g["_ParsedDate"].max()
                                _same = _g[_g["_ParsedDate"] == _ld]
                                _parts = [f"{_fr_order_label(d)} ({q:g})"
                                          for d, q in zip(_same["Item Description"], _same["Quantity"])]
                                _fr_last_by_code[_ck] = (_ld.strftime("%Y-%m-%d"), ", ".join(_parts))

                        _fr_headers = ["Customer Name", "Farm Name with Code", f"{_fr_species} Density"]
                        _fr_headers += [_fr_short_size(s) for s in _fr_sizes] + ["Last Purchased", "Last Order"]

                        _td = "padding:6px 10px;border:1px solid #333;white-space:nowrap;"
                        _fr_th = "".join(
                            f"<th style='padding:6px 10px;border:1px solid #333;white-space:nowrap;"
                            f"text-align:{'left' if i < 2 else 'center'};'>{_fr_escape(h)}</th>"
                            for i, h in enumerate(_fr_headers)
                        )
                        _fr_body = ""
                        _fr_csv_rows = []
                        _fr_totals = {_sz: 0.0 for _sz in _fr_sizes}
                        for _, _row in _fr_rows.iterrows():
                            _dens = _row["_TotalDensity"]
                            _code = _fr_customer_code(_row["Customer"], _row["Farm Name with Code"]).strip().lower()
                            _csv_row = {
                                "Customer Name": _row["Customer"],
                                "Farm Name with Code": _row["Farm Name with Code"],
                                f"{_fr_species} Density": round(float(_dens)),
                            }
                            _cells = (
                                f"<td style='{_td}'>{_fr_escape(_row['Customer'])}</td>"
                                f"<td style='{_td}'>{_fr_escape(_row['Farm Name with Code'])}</td>"
                                f"<td style='{_td}text-align:right;'>{_dens:,.0f}</td>"
                            )
                            for _size in _fr_sizes:
                                _qty = _fr_qty_by_code.get(_code, {}).get(_size.upper(), 0)
                                _factor = _fr_factors.get(_size, FR_EXTRA_FACTORS.get(_size))
                                if _factor is None:
                                    _limit = None
                                else:
                                    # 3M / 3L / 4 use only a share of the density
                                    # (75% / 50% / 25%), then the normal factor.
                                    _eff_dens = _dens * FR_LIMIT_PCT_OVERRIDES.get(_size, 1.0)
                                    _limit = _factor * _eff_dens

                                if _qty > 0:
                                    _txt = f"{_fr_fmt(_qty)}/{_fr_fmt(_limit)}" if _limit is not None else _fr_fmt(_qty)
                                    _bg = FR_COLOR_OVER if (_limit is not None and _qty > _limit) else FR_COLOR_WITHIN
                                else:
                                    _txt = _fr_fmt(_limit) if _limit is not None else "-"
                                    _bg = FR_COLOR_NONE
                                _cells += (f"<td style='{_td}text-align:center;background:{_bg};color:#000;'>"
                                           f"{_fr_escape(_txt)}</td>")
                                _csv_row[_fr_short_size(_size)] = _txt
                                # Total Purchased row: within-limit purchase -> limit - purchased;
                                # nothing purchased -> the limit value itself; over-limit -> ignored.
                                if _limit is not None:
                                    if _qty <= 0:
                                        _fr_totals[_size] += _limit
                                    elif _qty <= _limit:
                                        _fr_totals[_size] += _limit - _qty

                            _last_date, _last_order = _fr_last_by_code.get(_code, ("", ""))
                            _csv_row["Last Purchased"] = _last_date
                            _csv_row["Last Order"] = _last_order
                            _fr_csv_rows.append(_csv_row)
                            _cells += f"<td style='{_td}text-align:center;'>{_fr_escape(_last_date)}</td>"
                            _cells += f"<td style='{_td}'>{_fr_escape(_last_order)}</td>"
                            _fr_body += f"<tr>{_cells}</tr>"

                        # "Total Purchased" last row: one total per feed-size column.
                        _tot_td = f"{_td}font-weight:bold;background:#f2f2f2;"
                        _tot_cells = (
                            f"<td style='{_tot_td}' colspan='2'>Total Purchased</td>"
                            f"<td style='{_tot_td}'></td>"
                        )
                        _tot_csv = {
                            "Customer Name": "Total Purchased", "Farm Name with Code": "",
                            f"{_fr_species} Density": "",
                        }
                        for _size in _fr_sizes:
                            _tot_txt = _fr_fmt(_fr_totals[_size])
                            _tot_cells += f"<td style='{_tot_td}text-align:center;'>{_fr_escape(_tot_txt)}</td>"
                            _tot_csv[_fr_short_size(_size)] = _tot_txt
                        _tot_cells += f"<td style='{_tot_td}'></td><td style='{_tot_td}'></td>"
                        _tot_csv["Last Purchased"] = ""
                        _tot_csv["Last Order"] = ""
                        _fr_body += f"<tr>{_tot_cells}</tr>"
                        _fr_csv_rows.append(_tot_csv)

                        _fr_table_html = (
                            "<div style='overflow-x:auto; width:100%;'>"
                            "<table style='width:100%; border-collapse:collapse; font-size:0.9rem;'>"
                            f"<thead><tr>{_fr_th}</tr></thead><tbody>{_fr_body}</tbody></table></div>"
                        )
                        st.markdown(_fr_table_html, unsafe_allow_html=True)
                        st.caption(
                            f"{len(_fr_rows)} farm(s) shown. Each size cell = purchased / limit (limit only when "
                            "nothing purchased). Blue = within limit, orange = over limit, white = not purchased. "
                            "Total Purchased row (per size) adds up: limit - purchased for within-limit cells, the "
                            "limit itself for not-purchased cells, and ignores over-limit cells. "
                            "Limits: factor x Total Density; for 3M, 3L and 4 the density used is first reduced "
                            "to 75%, 50% and 25% respectively."
                        )

                        _fr_download_html = (
                            "<!DOCTYPE html><html><head><meta charset='utf-8'>"
                            f"<title>Feed Limit Report - {_fr_escape(_fr_species)}</title></head>"
                            "<body style='font-family:Arial,Helvetica,sans-serif;'>"
                            f"<h3>Feed Limit Report - {_fr_escape(_fr_species)} - {date.today().strftime('%Y/%m/%d')}</h3>"
                            f"{_fr_table_html}</body></html>"
                        )
                        st.download_button(
                            "⬇️ Download Feed Limit Report (HTML)",
                            _fr_download_html.encode("utf-8"),
                            file_name=f"feed_limit_report_{_report_safe_filename(_fr_species)}.html",
                            mime="text/html",
                            key="dl_feed_limit_report",
                        )
                        _fr_csv_bytes = pd.DataFrame(_fr_csv_rows).to_csv(index=False).encode("utf-8-sig")
                        st.download_button(
                            "⬇️ Download Feed Limit Report (CSV)",
                            _fr_csv_bytes,
                            file_name=f"feed_limit_report_{_report_safe_filename(_fr_species)}.csv",
                            mime="text/csv",
                            key="dl_feed_limit_report_csv",
                        )
    else:
        st.info("No records available yet to build the feed limit report.")


if _nav == '🧾 Last Feed Purchased Report — Running List':
    # =========================================================================
    # LAST FEED PURCHASED REPORT — RUNNING LIST.
    #
    # One row per RUNNING farm (a farm that does NOT yet have every pond at
    # Full H — same definition as the Running List), grouped by Zone. Each
    # zone starts with a yellow zone row (Chilaw first), then:
    #   Area | Customer Name | Farm Name with Code | Last Feed Purchase Date |
    #   Due date | Last Order
    #
    # "No Zone" and "Batticaloa" farms are left out of this report.
    # Due date colors: more than 7 days = red, 4 to 7 days = green.
    #
    # Last Feed Purchase Date = latest Date of a FEED item (Item No. starts
    # with "FEED", Quantity > 0) in the Sales Details sheet for the farm's
    # Customer Code. Due date = days between today and that date.
    # Last Order = every item bought on that latest date (NANAMI -> N,
    # EGO -> E). Farms with no feed purchase are listed with those cells
    # blank. Entirely read-only.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 🧾 Last Feed Purchased Report — Running List")

    LFP_ZONE_ORDER = ["chilaw", "middle zone", "puttalam"]   # display order

    def _lfp_zone_allowed(zone):
        _z = str(zone).strip().lower()
        return _z != "no zone" and "batticaloa" not in _z

    def _lfp_zone_sort_key(zone):
        _z = str(zone).strip().lower()
        return (LFP_ZONE_ORDER.index(_z) if _z in LFP_ZONE_ORDER else len(LFP_ZONE_ORDER), _z)

    def _lfp_escape(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def _lfp_order_label(desc):
        _l = str(desc)
        _l = re.sub(r"(?i)\bnanami\b", "N", _l)
        _l = re.sub(r"(?i)\bego\b", "E", _l)
        return _l

    def _lfp_customer_code(cust_name, farm_name):
        _match = customer_df[
            (customer_df["Customer Name"] == cust_name) & (customer_df["Farm Name with Code"] == farm_name)
        ]
        if len(_match) == 0:
            return ""
        for _cand in _CUSTOMER_CODE_COLUMN_CANDIDATES:
            if _cand in customer_df.columns:
                _val = str(_match.iloc[0].get(_cand, "")).strip()
                if _val and _val.lower() != "nan":
                    return _val
        return ""

    df_lfp_src = load_data(include_deleted=True)
    _lfp_required = {"Customer", "Farm Name with Code", "Pond Number", "Date",
                     "Harvest Type", "Harvest Type 2"}
    if len(df_lfp_src) > 0 and _lfp_required.issubset(df_lfp_src.columns):
        df_lfp_src = df_lfp_src.copy()
        df_lfp_src["_ParsedDate"] = pd.to_datetime(df_lfp_src["Date"], errors="coerce")

        # Latest record per pond -> Full H check (2nd harvest slot wins).
        _lfp_latest = (
            df_lfp_src.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
            .last()
        )
        _lfp_latest["_IsFullH"] = _lfp_latest.apply(
            lambda p: "full" in (str(p.get("Harvest Type 2", "")).strip()
                                 or str(p.get("Harvest Type", "")).strip()).lower(),
            axis=1,
        )
        _lfp_farm_status = (
            _lfp_latest.groupby(["Customer", "Farm Name with Code"])
            .agg(_TotalPonds=("Pond Number", "nunique"), _FullHPonds=("_IsFullH", "sum"))
            .reset_index()
        )
        _lfp_farms = _lfp_farm_status[
            _lfp_farm_status["_FullHPonds"] < _lfp_farm_status["_TotalPonds"]
        ][["Customer", "Farm Name with Code"]].reset_index(drop=True)

        if len(_lfp_farms) == 0:
            st.info("No running farms — every farm's ponds are fully harvested.")
        else:
            # Zone and Area from Customer List.xlsx
            _lfp_zone_lookup = customer_df[
                ["Customer Name", "Farm Name with Code", "Zone", "Area"]
            ].drop_duplicates(
                subset=["Customer Name", "Farm Name with Code"]
            ).rename(columns={"Customer Name": "Customer"})
            _lfp_farms = _lfp_farms.merge(_lfp_zone_lookup, on=["Customer", "Farm Name with Code"], how="left")
            for _col in ["Zone", "Area"]:
                _lfp_farms[_col] = _lfp_farms[_col].fillna("").astype(str).str.strip()
                _lfp_farms.loc[_lfp_farms[_col].str.lower() == "nan", _col] = ""
            _lfp_farms["Zone"] = _lfp_farms["Zone"].replace("", "No Zone")

            # Leave out "No Zone" and "Batticaloa".
            _lfp_farms = _lfp_farms[_lfp_farms["Zone"].apply(_lfp_zone_allowed)].reset_index(drop=True)

            # Last FEED purchase per Customer Code (same logic as Running List)
            _lfp_info = {}
            try:
                _lfp_sales = load_sales_data()
            except Exception:
                _lfp_sales = None
            if _lfp_sales is not None and len(_lfp_sales) > 0:
                _s = _lfp_sales.copy()
                _s["Quantity"] = pd.to_numeric(_s["Quantity"], errors="coerce").fillna(0)
                _s["_ParsedDate"] = pd.to_datetime(_s["Date"], errors="coerce")
                _feed = _s[
                    _s["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")
                    & (_s["Quantity"] > 0)
                ].dropna(subset=["_ParsedDate"])
                _feed = _feed.assign(_CodeKey=_feed["Customer Code"].astype(str).str.strip().str.lower())
                _today_ts = pd.Timestamp(date.today())
                for _ck, _g in _feed.groupby("_CodeKey"):
                    _ld = _g["_ParsedDate"].max()
                    _same = _g[_g["_ParsedDate"] == _ld]
                    _parts = [f"{_lfp_order_label(d)} ({q:g})"
                              for d, q in zip(_same["Item Description"], _same["Quantity"])]
                    _lfp_info[_ck] = (_ld.strftime("%Y-%m-%d"), (_today_ts - _ld).days, ", ".join(_parts))

            def _lfp_row_info(r):
                _code = _lfp_customer_code(r["Customer"], r["Farm Name with Code"]).strip().lower()
                return _lfp_info.get(_code, ("", "", ""))

            _lfp_vals = [_lfp_row_info(r) for _, r in _lfp_farms.iterrows()]
            _lfp_farms["_LastDate"] = [t[0] for t in _lfp_vals]
            _lfp_farms["_Due"] = pd.Series([t[1] for t in _lfp_vals], index=_lfp_farms.index, dtype=object)
            _lfp_farms["_Order"] = [t[2] for t in _lfp_vals]

            _lfp_zones = sorted(_lfp_farms["Zone"].unique().tolist(), key=_lfp_zone_sort_key)
            _lfp_sel = st.multiselect(
                "Select Zone(s)       ", options=_lfp_zones, default=_lfp_zones, key="lfp_zone_filter"
            )
            if not _lfp_sel:
                st.info("Select at least one zone above to display the report.")
            else:
                _td = "padding:4px 8px;border:1px solid #333;white-space:nowrap;"
                _head_cols = ["Area", "Customer Name", "Farm Name with Code",
                              "Last Feed Purchase Date", "Due date", "Last Order"]
                _head_html = "<tr>" + "".join(
                    f"<td style='{_td}font-weight:bold;background:#f2f2f2;"
                    f"text-align:{'center' if h in ('Last Feed Purchase Date', 'Due date') else 'left'};'>"
                    f"{_lfp_escape(h)}</td>"
                    for h in _head_cols
                ) + "</tr>"
                _title = f"Last Feed Purchased Report - {date.today().strftime('%Y/%m/%d')}"
                _body_html = ""
                _csv_rows = []
                _shown = 0
                for _zone in sorted(_lfp_sel, key=_lfp_zone_sort_key):
                    _zdf = _lfp_farms[_lfp_farms["Zone"] == _zone].copy()
                    _zdf["_sort_area"] = _zdf["Area"].str.lower()
                    _zdf["_sort_cust"] = _zdf["Customer"].astype(str).str.lower()
                    _zdf = _zdf.sort_values(by=["_sort_area", "_sort_cust", "Farm Name with Code"])
                    # Zone name row first, then the column headings.
                    _body_html += (
                        f"<tr><td colspan='6' style='{_td}background:#FFFF00;font-weight:bold;"
                        f"text-align:center;'>{_lfp_escape(_zone.upper())}</td></tr>"
                        + _head_html
                    )
                    _csv_rows.append([_zone.upper(), "", "", "", "", ""])
                    _csv_rows.append(_head_cols)
                    for _, _r in _zdf.iterrows():
                        _shown += 1
                        _due = "" if _r["_Due"] == "" else str(int(_r["_Due"]))
                        # More than 7 days -> red, 4 to 7 days -> green.
                        _due_style = f"{_td}text-align:center;"
                        if _due != "" and int(_due) > 7:
                            _due_style += "background:#ff0000;color:#fff;font-weight:bold;"
                        elif _due != "" and 4 <= int(_due) <= 7:
                            _due_style += "background:#00b050;color:#fff;font-weight:bold;"
                        _body_html += (
                            "<tr>"
                            f"<td style='{_td}'>{_lfp_escape(_r['Area'])}</td>"
                            f"<td style='{_td}'>{_lfp_escape(_r['Customer'])}</td>"
                            f"<td style='{_td}'>{_lfp_escape(_r['Farm Name with Code'])}</td>"
                            f"<td style='{_td}text-align:center;'>{_lfp_escape(_r['_LastDate'])}</td>"
                            f"<td style='{_due_style}'>{_lfp_escape(_due)}</td>"
                            f"<td style='{_td}'>{_lfp_escape(_r['_Order'])}</td>"
                            "</tr>"
                        )
                        _csv_rows.append([
                            _r["Area"], _r["Customer"], _r["Farm Name with Code"],
                            _r["_LastDate"], _due, _r["_Order"],
                        ])

                _lfp_table_html = (
                    "<div style='overflow-x:auto; width:100%;'>"
                    "<table style='width:100%; border-collapse:collapse; font-size:0.9rem;'>"
                    f"<tbody>{_body_html}</tbody></table></div>"
                )
                st.markdown(f"**{_title}**")
                st.markdown(_lfp_table_html, unsafe_allow_html=True)
                st.caption(
                    f"{_shown} running farm(s) shown. Due date = days since the Last Feed Purchase Date "
                    "(red: more than 7 days, green: 4 to 7 days). "
                    "Blank = no FEED purchase found for that farm's Customer Code."
                )

                _lfp_download_html = (
                    "<!DOCTYPE html><html><head><meta charset='utf-8'>"
                    f"<title>{_lfp_escape(_title)}</title>"
                    "<style>@page{size:A4 portrait;margin:8mm;}body{font-family:Arial,Helvetica,sans-serif;"
                    "font-size:12px;}@media print{html,body{-webkit-print-color-adjust:exact;"
                    "print-color-adjust:exact;}}</style></head><body>"
                    f"<h3 style='text-align:center;'>{_lfp_escape(_title)}</h3>"
                    f"{_lfp_table_html}</body></html>"
                )
                st.download_button(
                    "⬇️ Download Last Feed Purchased Report (HTML)",
                    _lfp_download_html.encode("utf-8"),
                    file_name=f"last_feed_purchased_report_{date.today().strftime('%Y%m%d')}.html",
                    mime="text/html",
                    key="dl_lfp_html",
                )
                st.download_button(
                    "⬇️ Download Last Feed Purchased Report (CSV)",
                    pd.DataFrame(_csv_rows).to_csv(index=False, header=False).encode("utf-8-sig"),
                    file_name=f"last_feed_purchased_report_{date.today().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                    key="dl_lfp_csv",
                )
    else:
        st.info("No records available yet to build the report.")


if _nav == '📦 Feed Imports Forecast':
    # =========================================================================
    # FEED IMPORTS FORECAST (rebuilt).
    # Select Date (default today) + Zone (default all zones). Lists every farm
    # that has a RUNNING Vannamei pond on the selected date. A pond is running
    # on a date when its crop cycle started on/before that date and it has no
    # Full H before that date ("Soon to be" rows never count).
    # Pond DOC on the date = selected date - Started Date (row Date - row DOC).
    # Assigned quantity per pond = (limit per 100,000) x density / 100,000,
    # counted only once the pond's DOC has reached that feed's start DOC:
    #   N 3S : 200 per 100,000, from DOC 30
    #   N 3M : 300 per 100,000, from DOC 40
    #   N 3L : 500 per 100,000, from DOC 50
    #   N 4  : 500 per 100,000, from DOC 75
    # A farm's cell = sum over its ponds that have passed that DOC (blank if none).
    # Entirely read-only.
    # =========================================================================
    import io

    st.markdown("---")
    st.markdown("#### 📦 Feed Imports Forecast")

    FIF_RULES = [
        ("N 3S Assigned Quantity", 30, 200),
        ("N 3M Assigned Quantity", 40, 300),
        ("N 3L Assigned Quantity", 50, 500),
        ("N 4 Assigned Quantity", 75, 500),
    ]
    FIF_SPECIES_KEY = "vannamei"

    def _fif_cycles(group):
        """All crop cycles of one pond: list of dicts (start, end or None,
        density, species). Cycles are cut at each Full H, ordered by Timestamp."""
        g = group.sort_values("Timestamp", kind="mergesort")
        cycles, start, density, species = [], pd.NaT, float("nan"), ""
        for _, r in g.iterrows():
            if str(r.get("Cycle Type", "")).strip() == "Soon to be":
                continue
            row_date = pd.to_datetime(r.get("Date"), errors="coerce")
            if pd.isna(start) and pd.notna(row_date):
                try:
                    start = (row_date - pd.Timedelta(days=int(float(r.get("DOC"))))).normalize()
                except (TypeError, ValueError):
                    pass
            d = pd.to_numeric(r.get("Density", ""), errors="coerce")
            if pd.notna(d):
                density = d
            sp = str(r.get("Species Culture", "")).strip()
            if sp:
                species = sp
            t1 = str(r.get("Harvest Type", "")).strip().lower()
            t2 = str(r.get("Harvest Type 2", "")).strip().lower()
            if "full" in t1 or "full" in t2:
                hd_raw = (str(r.get("Harvest Date 2", "")).strip() if "full" in t2
                          else str(r.get("Harvest Date", "")).strip())
                end = pd.to_datetime(hd_raw, errors="coerce")
                if pd.isna(end):
                    end = row_date
                if pd.notna(start):
                    cycles.append({"start": start,
                                   "end": end.normalize() if pd.notna(end) else start,
                                   "density": density, "species": species})
                start, density, species = pd.NaT, float("nan"), ""
        if pd.notna(start):
            cycles.append({"start": start, "end": None, "density": density, "species": species})
        return cycles

    def _fif_fmt(v):
        _t = f"{v:,.1f}"
        return _t[:-2] if _t.endswith(".0") else _t

    df_fif = load_data()
    _fif_required = {"Customer", "Farm Name with Code", "Pond Number", "Date", "DOC", "Density",
                     "Species Culture", "Cycle Type", "Timestamp", "Harvest Type", "Harvest Type 2",
                     "Harvest Date", "Harvest Date 2"}
    if len(df_fif) > 0 and _fif_required.issubset(df_fif.columns):
        _fif_c1, _fif_c2 = st.columns(2)
        with _fif_c1:
            _fif_date = st.date_input("Date", value=date.today(), key="fif_date")
        _fif_target = pd.Timestamp(_fif_date).normalize()

        # Running Vannamei ponds on the selected date
        _fif_ponds = []
        for _key, _grp in df_fif.groupby(["Customer", "Farm Name with Code", "Pond Number"]):
            for _cy in _fif_cycles(_grp):
                if FIF_SPECIES_KEY not in _cy["species"].lower() or pd.isna(_cy["density"]):
                    continue
                if _cy["start"] <= _fif_target and (_cy["end"] is None or _cy["end"] >= _fif_target):
                    _fif_ponds.append({
                        "Customer Name": _key[0], "Farm Name with Code": _key[1], "Pond": _key[2],
                        "Density": float(_cy["density"]),
                        "DOC": (_fif_target - _cy["start"]).days,
                    })
                    break

        if not _fif_ponds:
            st.info(f"No running Vannamei ponds found on {_fif_target.strftime('%Y-%m-%d')}.")
        else:
            _fif_pdf = pd.DataFrame(_fif_ponds)
            for _col, _start_doc, _per_100k in FIF_RULES:
                _fif_pdf[_col] = _fif_pdf.apply(
                    lambda r, s=_start_doc, p=_per_100k: (r["Density"] * p / 100000) if r["DOC"] >= s else float("nan"),
                    axis=1,
                )
            _fif_agg = {"Density": "sum"}
            for _col, _s, _p in FIF_RULES:
                _fif_agg[_col] = lambda s: s.sum() if s.notna().any() else float("nan")
            _fif_farm = (
                _fif_pdf.groupby(["Customer Name", "Farm Name with Code"], as_index=False).agg(_fif_agg)
                .rename(columns={"Density": "Running Ponds Total Density (Vannamei)"})
            )

            _fif_zone = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                subset=["Customer Name", "Farm Name with Code"]
            )
            _fif_farm = _fif_farm.merge(_fif_zone, on=["Customer Name", "Farm Name with Code"], how="left")
            _fif_farm["Zone"] = _fif_farm["Zone"].fillna("").astype(str).str.strip()
            _fif_farm.loc[_fif_farm["Zone"].str.lower() == "nan", "Zone"] = ""
            _fif_farm["Zone"] = _fif_farm["Zone"].replace("", "No Zone")

            _fif_zones = sorted(_fif_farm["Zone"].unique().tolist())
            with _fif_c2:
                _fif_sel = st.multiselect("Select Zone(s)        ", options=_fif_zones,
                                          default=_fif_zones, key="fif_zone_filter")
            if not _fif_sel:
                st.info("Select at least one zone above to display this report.")
            else:
                _fif_view = _fif_farm[_fif_farm["Zone"].isin(_fif_sel)].sort_values(
                    by=["Customer Name", "Farm Name with Code"]
                ).reset_index(drop=True)
                _fif_cols = ["Customer Name", "Farm Name with Code",
                             "Running Ponds Total Density (Vannamei)"] + [c for c, _, _ in FIF_RULES]

                st.markdown(f"**Running farms on {_fif_target.strftime('%Y-%m-%d')} — Vannamei**")
                _m = st.columns(len(FIF_RULES))
                for _mc, (_col, _s, _p) in zip(_m, FIF_RULES):
                    _mc.metric(_col.replace(" Assigned Quantity", " total"), _fif_fmt(_fif_view[_col].sum(skipna=True)))

                st.dataframe(
                    _fif_view[_fif_cols].style.format(
                        {c: "{:,.1f}" for c in _fif_cols[2:]}, na_rep="-"
                    ),
                    use_container_width=True, hide_index=True,
                )
                st.caption(
                    f"{len(_fif_view)} running farm(s). Assigned quantity = limit per 100,000 x running ponds' "
                    "density, counted only for ponds whose DOC on the selected date has reached the start DOC "
                    "(3S: 30, 3M: 40, 3L: 50, N 4: 75). Blank (-) = no pond has reached that DOC yet."
                )

                _fif_xl = _fif_view[_fif_cols].copy()
                _fif_total = {c: _fif_xl[c].sum(skipna=True) for c in _fif_cols[2:]}
                _fif_total.update({"Customer Name": "Total", "Farm Name with Code": ""})
                _fif_xl = pd.concat([_fif_xl, pd.DataFrame([_fif_total])], ignore_index=True)
                _buf = io.BytesIO()
                with pd.ExcelWriter(_buf, engine="openpyxl") as _w:
                    _fif_xl.to_excel(_w, index=False, sheet_name="Feed Imports Forecast")
                st.download_button(
                    "⬇️ Download Feed Imports Forecast (Excel)", _buf.getvalue(),
                    file_name=f"feed_imports_forecast_{_fif_target.strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_feed_imports_forecast_xlsx",
                )
    else:
        st.info("No records available yet to build the feed imports forecast.")


if _nav == '🌾 Harvest List':
    # =========================================================================
    # HARVEST LIST — vertical time-frame line, one point per day, with the
    # harvests submitted that day hanging off it (same idea as the Probiotic
    # Timeline in the Probiotic Sales Dashboard).
    #
    # Each block lists: Customer Name | Farm Name with Code | Pond No |
    # Species Culture | Harvest Type | Harvest Date | Harvest KG | Harvest ABW.
    # Default view: points placed by Harvest Submitted Date, every harvest from
    # HL_FROM_DATE onwards, all zones (no Date range / Zone selectors).
    # Both harvest slots (1st / 2nd) of every saved record are listed as
    # separate harvest events, de-duplicated. Events removed through the
    # recycle bin in All Harvest Details (Harvest Status / Harvest Status 2
    # = 'H') are left out, so this list matches All Harvest Details.
    #
    # Fresh on every visit: everything is drawn inside ONE placeholder slot
    # that is wiped when the section opens, and a spinner is shown while the
    # latest data is read from the Sheet — so details from an earlier visit
    # (or from the previous section) never linger on screen.
    # Entirely read-only — nothing is written to any Google Sheet.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 🌾 Harvest List")

    HL_FROM_DATE = pd.Timestamp("2026-09-01")   # show harvests from this date onwards

    def _hl_esc(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def _hl_parse_kg(raw_value):
        """Plain number, or a combined multi-pond figure like '2000 (2)' ->
        this pond's share (2000 / 2). Unparseable -> NaN. Used for day totals."""
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _m = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", _s)
        if _m:
            _total = pd.to_numeric(_m.group(1).replace(",", ""), errors="coerce")
            _count = pd.to_numeric(_m.group(2), errors="coerce")
            if pd.notna(_total) and pd.notna(_count) and _count > 0:
                return _total / _count
            return float("nan")
        return pd.to_numeric(_s.replace(",", ""), errors="coerce")

    def _hl_to_day(v):
        _s = str(v).strip()
        if not _s or _s.lower() == "nan":
            return pd.NaT
        _t = pd.to_datetime(_s, errors="coerce")
        return _t.normalize() if pd.notna(_t) else pd.NaT

    # One slot for the whole section. Emptying it first clears whatever an
    # earlier visit left behind; the content is then drawn inside it.
    _hl_holder = st.empty()
    _hl_holder.empty()

    with _hl_holder.container():
        with st.spinner("Loading harvest list..."):
            df_hl_src = load_data()

        _hl_required = {"Customer", "Farm Name with Code", "Pond Number", "Date", "Species Culture",
                        "Harvest Date", "Harvest Type", "Harvest KG", "Harvest ABW",
                        "Harvest Date 2", "Harvest Type 2", "Harvest KG 2", "Harvest ABW 2"}
        if len(df_hl_src) > 0 and _hl_required.issubset(df_hl_src.columns):
            _hl_basis = st.selectbox(
                "Show each harvest on its", ["Harvest Submitted Date", "Harvest Date"], index=0, key="hl_basis"
            )

            _hl_events, _hl_seen = [], set()
            for _, _r in df_hl_src.iterrows():
                for _sfx, _status_col in (("", "Harvest Status"), (" 2", "Harvest Status 2")):
                    if str(_r.get(_status_col, "")).strip().upper() == "H":
                        continue
                    _h_type = str(_r.get(f"Harvest Type{_sfx}", "")).strip()
                    _h_date_raw = str(_r.get(f"Harvest Date{_sfx}", "")).strip()
                    if not _h_type and not _h_date_raw:
                        continue
                    _kg_raw = str(_r.get(f"Harvest KG{_sfx}", "")).strip()
                    _abw_raw = str(_r.get(f"Harvest ABW{_sfx}", "")).strip()

                    _harvest_day = _hl_to_day(_h_date_raw)
                    _submitted_day = _hl_to_day(_r.get("Harvest Submitted Date", ""))
                    _row_day = _hl_to_day(_r.get("Date", ""))
                    if _hl_basis == "Harvest Submitted Date":
                        _day = next((d for d in (_submitted_day, _harvest_day, _row_day) if pd.notna(d)), pd.NaT)
                    else:
                        _day = next((d for d in (_harvest_day, _row_day) if pd.notna(d)), pd.NaT)
                    if pd.isna(_day):
                        continue

                    _key = (_r["Customer"], _r["Farm Name with Code"], _r["Pond Number"],
                            _day, _h_type.lower(), _kg_raw, _abw_raw)
                    if _key in _hl_seen:
                        continue
                    _hl_seen.add(_key)
                    _hl_events.append({
                        "Day": _day,
                        "Customer": _r["Customer"],
                        "Farm": _r["Farm Name with Code"],
                        "Pond": _r["Pond Number"],
                        "Species": str(_r.get("Species Culture", "")).strip(),
                        "Type": _h_type,
                        "HDate": _harvest_day.strftime("%Y-%m-%d") if pd.notna(_harvest_day) else (_h_date_raw or "-"),
                        "KG": _kg_raw,
                        "ABW": _abw_raw,
                        "KGNum": _hl_parse_kg(_kg_raw),
                    })

            if not _hl_events:
                st.info("No harvest details recorded yet.")
            else:
                _hl_df = pd.DataFrame(_hl_events)

                # Zone from Customer List.xlsx (only used for the CSV download)
                _hl_zone_lookup = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                    subset=["Customer Name", "Farm Name with Code"]
                ).rename(columns={"Customer Name": "Customer", "Farm Name with Code": "Farm"})
                _hl_df = _hl_df.merge(_hl_zone_lookup, on=["Customer", "Farm"], how="left")
                _hl_df["Zone"] = _hl_df["Zone"].fillna("").astype(str).str.strip()
                _hl_df.loc[_hl_df["Zone"].str.lower() == "nan", "Zone"] = ""
                _hl_df["Zone"] = _hl_df["Zone"].replace("", "No Zone")

                # Default view: everything from HL_FROM_DATE onwards, all zones.
                _hl_view = _hl_df[_hl_df["Day"] >= HL_FROM_DATE]

                if len(_hl_view) == 0:
                    st.info(f"No harvests found from {HL_FROM_DATE.strftime('%Y-%m-%d')} onwards.")
                else:
                    _hl_cols = ["Customer Name", "Farm Name with Code", "Pond No", "Species Culture",
                                "Harvest Type", "Harvest Date", "Harvest KG", "Harvest ABW"]
                    _hl_th = "".join(
                        "<th style='border:1px solid #888;padding:4px 10px;background:#e8eefb;color:#000;"
                        f"white-space:nowrap;text-align:left;'>{_hl_esc(c)}</th>" for c in _hl_cols
                    )
                    _hl_td = "border:1px solid #888;padding:3px 10px;white-space:nowrap;"

                    _hl_html = (
                        "<div style='overflow-x:auto;width:100%;'>"
                        "<div style='border-left:3px solid #888;margin-left:90px;padding-left:0;position:relative;'>"
                    )
                    for _day in sorted(_hl_view["Day"].unique(), reverse=True):
                        _day_df = _hl_view[_hl_view["Day"] == _day].sort_values(
                            by=["Customer", "Farm", "Pond"]
                        )
                        _rows = ""
                        for _, _e in _day_df.iterrows():
                            _is_full = "full" in _e["Type"].lower()
                            _type_style = "color:#1b6b3a;font-weight:bold;" if _is_full else "color:#b8860b;font-weight:bold;"
                            _rows += (
                                "<tr>"
                                f"<td style='{_hl_td}'>{_hl_esc(_e['Customer'])}</td>"
                                f"<td style='{_hl_td}'>{_hl_esc(_e['Farm'])}</td>"
                                f"<td style='{_hl_td}text-align:center;'>{_hl_esc(_e['Pond'])}</td>"
                                f"<td style='{_hl_td}'>{_hl_esc(_e['Species'] or '-')}</td>"
                                f"<td style='{_hl_td}{_type_style}'>{_hl_esc(_e['Type'] or '-')}</td>"
                                f"<td style='{_hl_td}text-align:center;'>{_hl_esc(_e['HDate'])}</td>"
                                f"<td style='{_hl_td}text-align:right;'>{_hl_esc(_e['KG'] or '-')}</td>"
                                f"<td style='{_hl_td}text-align:right;'>{_hl_esc(_e['ABW'] or '-')}</td>"
                                "</tr>"
                            )
                        _day_total = _day_df["KGNum"].sum(skipna=True)
                        _hl_html += (
                            "<div style='position:relative;margin:0 0 22px 0;padding-left:26px;'>"
                            # dot on the vertical line
                            "<div style='position:absolute;left:-8px;top:6px;width:13px;height:13px;"
                            "border-radius:50%;background:#4472c4;border:2px solid #1f3864;'></div>"
                            # date label to the left of the line
                            "<div style='position:absolute;left:-98px;top:2px;width:84px;text-align:right;"
                            f"font-weight:bold;font-size:0.85rem;'>{pd.Timestamp(_day).strftime('%Y-%m-%d')}</div>"
                            "<table style='border-collapse:collapse;font-size:0.85rem;'>"
                            f"<thead><tr>{_hl_th}</tr></thead><tbody>{_rows}</tbody></table>"
                            f"<div style='font-size:0.8rem;margin-top:3px;'>"
                            f"{len(_day_df)} harvest(s) &nbsp;|&nbsp; <b>Day total: {_day_total:,.2f} KG</b></div>"
                            "</div>"
                        )
                    _hl_html += "</div></div>"

                    st.markdown(_hl_html, unsafe_allow_html=True)
                    st.caption(
                        f"{len(_hl_view)} harvest record(s) across {_hl_view['Day'].nunique()} day(s) from "
                        f"{HL_FROM_DATE.strftime('%Y-%m-%d')}, all zones, points placed by {_hl_basis}. "
                        "Green = Full H, gold = Partial H. A combined multi-pond figure like \"2000 (2)\" is shown "
                        "as entered; the day total counts this pond's share of it. Harvests removed via the "
                        "recycle bin in All Harvest Details are not listed."
                    )

                    _hl_csv = (
                        _hl_view.sort_values(by=["Day", "Customer", "Farm", "Pond"], ascending=[False, True, True, True])
                        .assign(Day=lambda d: d["Day"].dt.strftime("%Y-%m-%d"))
                        [["Day", "Zone", "Customer", "Farm", "Pond", "Species", "Type", "HDate", "KG", "ABW"]]
                        .rename(columns={"Day": f"{_hl_basis}", "Customer": "Customer Name",
                                         "Farm": "Farm Name with Code", "Pond": "Pond No",
                                         "Species": "Species Culture", "Type": "Harvest Type",
                                         "HDate": "Harvest Date", "KG": "Harvest KG", "ABW": "Harvest ABW"})
                        .to_csv(index=False).encode("utf-8-sig")
                    )
                    st.download_button(
                        "⬇️ Download Harvest List (CSV)", _hl_csv,
                        file_name=f"harvest_list_from_{HL_FROM_DATE.strftime('%Y%m%d')}.csv",
                        mime="text/csv", key="dl_harvest_list_csv",
                    )
        else:
            st.info("No records available yet to build the harvest list.")


if _nav == '📅 Running Farms — Period Wise':
    # =========================================================================
    # RUNNING FARMS — PERIOD WISE (NEW SECTION).
    #
    # Pick a From date and a To date. The page then lists, zone by zone, every
    # farm that was RUNNING at some point inside that period, with a zone-wise
    # count summary on top.
    #
    # "Running in the period" = the farm has at least ONE pond whose crop cycle
    # overlapped the selected period:
    #   * a pond's cycle starts on its Started Date (a saved row's Date minus
    #     that row's DOC — same "Started on" date the Pond Layout uses);
    #   * a cycle ends on its Full H date (Harvest Date 2 if the 2nd slot says
    #     Full, else Harvest Date; falls back to that row's Date). A cycle with
    #     no Full H yet is still running today;
    #   * a pond can have several cycles (re-stocked after a Full H) — each is
    #     checked on its own, cut at the Full H rows, ordered by Timestamp;
    #   * "Soon to be" rows (cycle not started) never count as running;
    #   * the cycle overlaps when  Started <= To date  AND
    #     (no Full H yet OR Full H date >= From date).
    # A farm is counted once per zone even if several ponds match; the table
    # shows how many of its ponds were running in the period.
    # Entirely read-only — nothing is written to any Google Sheet.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 📅 Running Farms — Period Wise")

    def _rp_esc(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    _rp_c1, _rp_c2 = st.columns(2)
    with _rp_c1:
        _rp_from = st.date_input("From", value=date.today() - timedelta(days=30), key="rp_from_date")
    with _rp_c2:
        _rp_to = st.date_input("To", value=date.today(), key="rp_to_date")

    if _rp_from > _rp_to:
        st.warning("The From date must be on or before the To date.")
    else:
        _rp_from_ts = pd.Timestamp(_rp_from).normalize()
        _rp_to_ts = pd.Timestamp(_rp_to).normalize()

        df_rp_src = load_data()
        _rp_required = {"Customer", "Farm Name with Code", "Pond Number", "Date", "DOC", "Cycle Type",
                        "Timestamp", "Harvest Type", "Harvest Type 2", "Harvest Date", "Harvest Date 2"}
        if len(df_rp_src) > 0 and _rp_required.issubset(df_rp_src.columns):
            df_rp_src = df_rp_src.copy()
            df_rp_src["_ParsedDate"] = pd.to_datetime(df_rp_src["Date"], errors="coerce")

            # Every crop cycle (season) of every pond: (start, end-or-None).
            _rp_active = set()        # (Customer, Farm, Pond) running in the period
            _rp_all_ponds = {}        # (Customer, Farm) -> set of ponds ever saved
            for _rp_key, _rp_grp in df_rp_src.groupby(["Customer", "Farm Name with Code", "Pond Number"]):
                _rp_all_ponds.setdefault((_rp_key[0], _rp_key[1]), set()).add(_rp_key[2])
                _rp_g = _rp_grp.sort_values("Timestamp", kind="mergesort")
                _rp_start = pd.NaT
                _rp_cycles = []
                for _, _rp_row in _rp_g.iterrows():
                    if str(_rp_row.get("Cycle Type", "")).strip() == "Soon to be":
                        continue
                    _rp_row_date = _rp_row["_ParsedDate"]
                    if pd.isna(_rp_start) and pd.notna(_rp_row_date):
                        try:
                            _rp_doc = int(float(_rp_row.get("DOC")))
                            _rp_start = (_rp_row_date - pd.Timedelta(days=_rp_doc)).normalize()
                        except (TypeError, ValueError):
                            pass

                    _rp_t2 = str(_rp_row.get("Harvest Type 2", "")).strip().lower()
                    _rp_t1 = str(_rp_row.get("Harvest Type", "")).strip().lower()
                    if "full" in _rp_t2 or "full" in _rp_t1:
                        _rp_hd_raw = (str(_rp_row.get("Harvest Date 2", "")).strip() if "full" in _rp_t2
                                      else str(_rp_row.get("Harvest Date", "")).strip())
                        _rp_end = pd.to_datetime(_rp_hd_raw, errors="coerce")
                        if pd.isna(_rp_end):
                            _rp_end = _rp_row_date
                        if pd.notna(_rp_start):
                            _rp_end = _rp_end.normalize() if pd.notna(_rp_end) else _rp_start
                            _rp_cycles.append((_rp_start, _rp_end))
                        _rp_start = pd.NaT      # next rows belong to a new cycle

                if pd.notna(_rp_start):
                    _rp_cycles.append((_rp_start, None))   # still running (no Full H yet)

                for _rp_cs, _rp_ce in _rp_cycles:
                    if _rp_cs <= _rp_to_ts and (_rp_ce is None or _rp_ce >= _rp_from_ts):
                        _rp_active.add(_rp_key)
                        break

            if not _rp_active:
                st.info(
                    f"No farm had a running pond between {_rp_from_ts.strftime('%Y-%m-%d')} and "
                    f"{_rp_to_ts.strftime('%Y-%m-%d')}."
                )
            else:
                # One row per running farm: how many of its ponds were running.
                _rp_farm_counts = {}
                for (_c, _f, _p) in _rp_active:
                    _rp_farm_counts[(_c, _f)] = _rp_farm_counts.get((_c, _f), 0) + 1
                _rp_df = pd.DataFrame([
                    {
                        "Customer Name": _c, "Farm Name with Code": _f,
                        "Running Ponds in Period": _n,
                        "Total Ponds": len(_rp_all_ponds.get((_c, _f), set())),
                    }
                    for (_c, _f), _n in _rp_farm_counts.items()
                ])

                _rp_zone_lookup = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                    subset=["Customer Name", "Farm Name with Code"]
                )
                _rp_df = _rp_df.merge(_rp_zone_lookup, on=["Customer Name", "Farm Name with Code"], how="left")
                _rp_df["Zone"] = _rp_df["Zone"].fillna("").astype(str).str.strip()
                _rp_df.loc[_rp_df["Zone"].str.lower() == "nan", "Zone"] = ""
                _rp_df["Zone"] = _rp_df["Zone"].replace("", "No Zone")

                _rp_zones = sorted(_rp_df["Zone"].unique().tolist())
                _rp_sel_zones = st.multiselect(
                    "Select Zone(s)         ", options=_rp_zones, default=_rp_zones, key="rp_zone_filter"
                )

                if not _rp_sel_zones:
                    st.info("Select at least one zone above to display the running farms.")
                else:
                    _rp_view = _rp_df[_rp_df["Zone"].isin(_rp_sel_zones)].sort_values(
                        by=["Zone", "Customer Name", "Farm Name with Code"]
                    )

                    st.markdown(
                        f"**Running farms from {_rp_from_ts.strftime('%Y-%m-%d')} to "
                        f"{_rp_to_ts.strftime('%Y-%m-%d')}**"
                    )

                    # ---- Zone-wise count summary -----------------------------------
                    _rp_summary = (
                        _rp_view.groupby("Zone")
                        .agg(**{
                            "Running Farms": ("Farm Name with Code", "count"),
                            "Running Ponds": ("Running Ponds in Period", "sum"),
                        })
                        .reset_index()
                    )
                    _rp_total_row = pd.DataFrame([{
                        "Zone": "TOTAL",
                        "Running Farms": int(_rp_summary["Running Farms"].sum()),
                        "Running Ponds": int(_rp_summary["Running Ponds"].sum()),
                    }])
                    _rp_summary_show = pd.concat([_rp_summary, _rp_total_row], ignore_index=True)

                    _rp_m1, _rp_m2 = st.columns(2)
                    _rp_m1.metric("Total Running Farms", int(_rp_summary["Running Farms"].sum()))
                    _rp_m2.metric("Total Running Ponds", int(_rp_summary["Running Ponds"].sum()))

                    st.markdown("**Zone wise count**")
                    st.dataframe(_rp_summary_show, use_container_width=True, hide_index=True)

                    # ---- Zone-wise farm lists --------------------------------------
                    _rp_cols = ["Customer Name", "Farm Name with Code", "Running Ponds in Period", "Total Ponds"]
                    for _rp_zone in _rp_sel_zones:
                        _rp_zdf = _rp_view[_rp_view["Zone"] == _rp_zone]
                        if len(_rp_zdf) == 0:
                            continue
                        st.markdown(f"**{_rp_esc(_rp_zone)}** ({len(_rp_zdf)} farm(s) running)")
                        st.dataframe(_rp_zdf[_rp_cols], use_container_width=True, hide_index=True)

                    st.caption(
                        "A farm is listed when at least one of its ponds had a running crop cycle during the "
                        "selected period (cycle Started Date on or before the To date, and no Full H yet or Full H "
                        "on or after the From date). Started Date = saved row Date minus DOC. \"Soon to be\" ponds "
                        "are not counted."
                    )

                    _rp_csv = (
                        _rp_view[["Zone"] + _rp_cols]
                        .to_csv(index=False).encode("utf-8-sig")
                    )
                    st.download_button(
                        "⬇️ Download Running Farms (CSV)", _rp_csv,
                        file_name=f"running_farms_{_rp_from_ts.strftime('%Y%m%d')}_{_rp_to_ts.strftime('%Y%m%d')}.csv",
                        mime="text/csv", key="dl_running_farms_period_csv",
                    )
        else:
            st.info("No records available yet to build the running farms list.")


if _nav == '🎯 Selected DOC Range — Running Farms':
    # =========================================================================
    # SELECTED DOC RANGE — RUNNING FARMS (NEW SECTION).
    # From DOC / To DOC + Zone. Shows the Pond Layout of every RUNNING pond
    # (latest record not Full H, not "Soon to be") whose DOC Today is inside
    # the chosen range, grouped by farm. DOC Today = saved DOC + days since
    # that row's Date (same formula as everywhere else). Read-only.
    # =========================================================================
    import io

    st.markdown("---")
    st.markdown("#### 🎯 Selected DOC Range — Running Farms")

    def _dr_esc(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    df_dr = load_data()
    _dr_required = {"Customer", "Farm Name with Code", "Pond Number", "Date", "DOC", "Density",
                    "Species Culture", "Cycle Type", "Timestamp", "Harvest Type", "Harvest Type 2"}
    if len(df_dr) > 0 and _dr_required.issubset(df_dr.columns):
        _dr_c1, _dr_c2 = st.columns(2)
        with _dr_c1:
            _dr_from = st.number_input("From DOC", min_value=0, value=0, step=1, key="dr_from_doc")
        with _dr_c2:
            _dr_to = st.number_input("To DOC", min_value=0, value=30, step=1, key="dr_to_doc")

        if _dr_from > _dr_to:
            st.warning("From DOC must be less than or equal to To DOC.")
        else:
            df_dr = df_dr.copy()
            df_dr["_ParsedDate"] = pd.to_datetime(df_dr["Date"], errors="coerce")
            _dr_today = pd.Timestamp(date.today())
            _dr_ponds = []
            for _key, _grp in df_dr.groupby(["Customer", "Farm Name with Code", "Pond Number"]):
                _g = _grp.dropna(subset=["_ParsedDate"]).sort_values("_ParsedDate", kind="mergesort")
                if len(_g) == 0:
                    continue
                _last = _g.iloc[-1]
                _h = (str(_last.get("Harvest Type 2", "")).strip()
                      or str(_last.get("Harvest Type", "")).strip()).lower()
                if "full" in _h or str(_last.get("Cycle Type", "")).strip() == "Soon to be":
                    continue
                try:
                    _doc_today = int(float(_last.get("DOC"))) + (_dr_today - _last["_ParsedDate"]).days
                except (TypeError, ValueError):
                    continue
                if not (_dr_from <= _doc_today <= _dr_to):
                    continue
                _dens = float("nan")
                for _, _dr_r in _g.iloc[::-1].iterrows():
                    _dv = pd.to_numeric(_dr_r.get("Density", ""), errors="coerce")
                    if pd.notna(_dv):
                        _dens = _dv
                        break
                _is_partial = _has_partial_current_season(_grp)
                _dr_ponds.append({
                    "Customer Name": _key[0], "Farm Name with Code": _key[1], "Pond No": _key[2],
                    "Stocking Density": _dens, "DOC Today": _doc_today,
                    "Species": str(_last.get("Species Culture", "")).strip(),
                    "Started": (_dr_today - pd.Timedelta(days=_doc_today)).strftime("%Y-%m-%d"),
                    "LVD": str(_last.get("Date", "")).strip() or "-",
                    "Feed": str(_last.get("Feed Per Day", "")).strip() or "-",
                    "ABW": str(_last.get("ABW", "")).strip() or "-",
                    "Expect": pd.to_numeric(_last.get("Expect Harvest (KG)", ""), errors="coerce"),
                    "Partial": _is_partial,
                })

            if not _dr_ponds:
                st.info(f"No running ponds with DOC Today between {_dr_from} and {_dr_to}.")
            else:
                _dr_df = pd.DataFrame(_dr_ponds)
                _dr_zone = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
                    subset=["Customer Name", "Farm Name with Code"]
                )
                _dr_df = _dr_df.merge(_dr_zone, on=["Customer Name", "Farm Name with Code"], how="left")
                _dr_df["Zone"] = _dr_df["Zone"].fillna("").astype(str).str.strip()
                _dr_df.loc[_dr_df["Zone"].str.lower() == "nan", "Zone"] = ""
                _dr_df["Zone"] = _dr_df["Zone"].replace("", "No Zone")

                _dr_zones = sorted(_dr_df["Zone"].unique().tolist())
                _dr_sel = st.multiselect("Select Zone(s)         ", options=_dr_zones,
                                         default=_dr_zones, key="dr_zone_filter")
                if not _dr_sel:
                    st.info("Select at least one zone above to display the ponds.")
                else:
                    _dr_view = _dr_df[_dr_df["Zone"].isin(_dr_sel)].sort_values(
                        by=["Zone", "Customer Name", "Farm Name with Code", "Pond No"]
                    )
                    _n_farms = _dr_view[["Customer Name", "Farm Name with Code"]].drop_duplicates().shape[0]
                    _mm1, _mm2 = st.columns(2)
                    _mm1.metric("Farms", _n_farms)
                    _mm2.metric("Ponds", len(_dr_view))

                    for _zone in _dr_sel:
                        _zdf = _dr_view[_dr_view["Zone"] == _zone]
                        if len(_zdf) == 0:
                            continue
                        st.markdown(f"**🌍 {_dr_esc(_zone)}**")
                        for (_cn, _fn), _fdf in _zdf.groupby(["Customer Name", "Farm Name with Code"], sort=False):
                            _cards = ""
                            for _, _p in _fdf.iterrows():
                                _bg = "#fff3cd" if _p["Partial"] else "#eaf4ff"
                                _letter = ("V" if "vannamei" in _p["Species"].lower()
                                           else "M" if "monodon" in _p["Species"].lower() else "")
                                _dens_s = f"{_p['Stocking Density']:,.0f}" if pd.notna(_p["Stocking Density"]) else "-"
                                _exp_s = f"{_p['Expect']:,.2f} KG" if pd.notna(_p["Expect"]) else "-"
                                _cards += (
                                    "<div style='display:flex;flex-direction:column;align-items:center;margin:6px;'>"
                                    f"<div style='width:210px;min-height:150px;border:2px solid #333;border-radius:6px;"
                                    f"display:flex;flex-direction:column;align-items:center;padding:8px 0;background:{_bg};'>"
                                    f"<div style='font-size:0.8rem;color:#555;'>Pond {_dr_esc(_p['Pond No'])}</div>"
                                    f"<div style='font-size:1.4rem;font-weight:bold;color:red;'>{_p['DOC Today']}</div>"
                                    f"<div style='font-size:0.7rem;color:#777;'>Started on {_dr_esc(_p['Started'])}</div>"
                                    "<div style='font-size:0.85rem;color:#333;text-align:left;width:100%;padding:0 8px;"
                                    "margin-top:4px;line-height:1.4;'>"
                                    f"<div>Stocking Density - {_dens_s}</div>"
                                    f"<div>L.V.D - {_dr_esc(_p['LVD'])}</div>"
                                    f"<div>Feed/Day - {_dr_esc(_p['Feed'])} &nbsp;|&nbsp; ABW - {_dr_esc(_p['ABW'])}</div>"
                                    f"<div><b>Expecting Harvest:</b> {_exp_s}</div></div></div>"
                                    f"<div style='font-size:0.75rem;font-weight:bold;color:#444;margin-top:2px;'>{_letter}</div>"
                                    "</div>"
                                )
                            st.markdown(f"**{_dr_esc(_cn)} — {_dr_esc(_fn)}** ({len(_fdf)} pond(s))")
                            st.markdown(
                                f"<div style='display:flex;flex-wrap:wrap;justify-content:center;'>{_cards}</div>",
                                unsafe_allow_html=True,
                            )

                    st.caption(
                        "Running ponds only (latest record not Full H, not \"Soon to be\"). Blue = Running, "
                        "yellow = Partial H. DOC Today = saved DOC + days since that record's Date."
                    )

                    _dr_xl = _dr_view[["Customer Name", "Farm Name with Code", "Pond No", "Stocking Density"]]
                    _dr_buf = io.BytesIO()
                    with pd.ExcelWriter(_dr_buf, engine="openpyxl") as _w:
                        _dr_xl.to_excel(_w, index=False, sheet_name="DOC Range Ponds")
                    st.download_button(
                        "⬇️ Download Selected DOC Range (Excel)", _dr_buf.getvalue(),
                        file_name=f"running_farms_doc_{_dr_from}_to_{_dr_to}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_doc_range_xlsx",
                    )
    else:
        st.info("No records available yet to build the DOC range list.")


if _nav == '📆 Event Calendar':
    # =========================================================================
    # EVENT CALENDAR — STARTS & HARVESTS (NEW SECTION).
    #
    # Month calendar where every day shows the special events that happened:
    #   🟦 Started   – a pond's crop cycle started (Started Date = row Date - DOC)
    #   🔁 Restock   – a pond started a NEW cycle after an earlier Full H
    #   🟨 Partial H – a partial harvest
    #   🟩 Full H    – a full harvest (closes the cycle)
    # Each day cell shows badge counts (e.g. 🟦2 🟨1 🟩3) and that day's harvest KG.
    # Pick a day below the calendar to see the details grouped by event type:
    #   Started / Restock : Customer, Farm, Pond, Species, Stocking Density
    #   Partial H         : Customer, Farm, Pond, KG, ABW, Estimated Value
    #   Full H            : the same + Cycle length (days) + total harvested KG of the cycle
    #
    # Rules reused from the other sections of this file: cycles are cut at every
    # Full H (ordered by Timestamp, "Soon to be" rows ignored); both harvest slots
    # are read and de-duplicated; harvest slots removed through the recycle bin
    # (Harvest Status / Harvest Status 2 = 'H') are left out; a combined multi-pond
    # KG such as "2000 (2)" counts as this pond's share; price per KG = 1500 + 20
    # for every 1 g of ABW above 10. Entirely read-only — nothing is written to
    # any Google Sheet.
    # =========================================================================
    import calendar

    EC_ICONS = {"Started": "🟦", "Restock": "🔁", "Partial H": "🟨", "Full H": "🟩"}
    EC_ORDER = ["Started", "Restock", "Partial H", "Full H"]
    EC_BASE_PRICE = 1500
    EC_PRICE_PER_GRAM = 20
    EC_BASE_ABW = 10

    # Cached sheet read (2 minutes) — picking a day / month does not re-read the Sheet.
    @st.cache_data(ttl=120, show_spinner=False)
    def _ec_cached_load(include_deleted):
        return load_data(include_deleted=include_deleted)

    def _ec_ts(v):
        s = str(v).strip()
        if not s or s.lower() == "nan":
            return pd.NaT
        t = pd.to_datetime(s, errors="coerce")
        return t.normalize() if pd.notna(t) else pd.NaT

    def _ec_parse_kg(raw):
        """Plain number, or '2000 (2)' -> this pond's share (1000). Else NaN."""
        s = str(raw).strip()
        if not s:
            return float("nan")
        m = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", s)
        if m:
            total = pd.to_numeric(m.group(1).replace(",", ""), errors="coerce")
            count = pd.to_numeric(m.group(2), errors="coerce")
            if pd.notna(total) and pd.notna(count) and count > 0:
                return total / count
            return float("nan")
        return pd.to_numeric(s.replace(",", ""), errors="coerce")

    def _ec_parse_abw(raw):
        """Plain number, or a range like '9-11' -> midpoint. Else NaN."""
        s = str(raw).strip()
        if not s:
            return float("nan")
        m = re.match(r"^(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)$", s)
        if m:
            lo = pd.to_numeric(m.group(1), errors="coerce")
            hi = pd.to_numeric(m.group(2), errors="coerce")
            return (lo + hi) / 2 if pd.notna(lo) and pd.notna(hi) else float("nan")
        return pd.to_numeric(s, errors="coerce")

    def _ec_value(kg, abw_raw):
        abw = _ec_parse_abw(abw_raw)
        if pd.isna(kg) or pd.isna(abw):
            return float("nan")
        return max(EC_BASE_PRICE + EC_PRICE_PER_GRAM * (abw - EC_BASE_ABW), 0) * kg

    def _ec_cycles(g):
        """All crop cycles of one pond (rows already ordered by Timestamp):
        list of dicts {start, end (None = still running), density, species}."""
        cycles = []
        start, density, species = pd.NaT, float("nan"), ""
        for _, r in g.iterrows():
            if str(r.get("Cycle Type", "")).strip() == "Soon to be":
                continue
            row_date = pd.to_datetime(r.get("Date"), errors="coerce")
            if pd.isna(start) and pd.notna(row_date):
                try:
                    start = (row_date - pd.Timedelta(days=int(float(r.get("DOC"))))).normalize()
                except (TypeError, ValueError):
                    pass
            d = pd.to_numeric(r.get("Density", ""), errors="coerce")
            if pd.notna(d):
                density = d
            sp = str(r.get("Species Culture", "")).strip()
            if sp:
                species = sp
            t1 = str(r.get("Harvest Type", "")).strip().lower()
            t2 = str(r.get("Harvest Type 2", "")).strip().lower()
            if "full" in t1 or "full" in t2:
                hd_raw = (str(r.get("Harvest Date 2", "")).strip() if "full" in t2
                          else str(r.get("Harvest Date", "")).strip())
                end = pd.to_datetime(hd_raw, errors="coerce")
                if pd.isna(end):
                    end = row_date
                if pd.notna(start):
                    cycles.append({
                        "start": start,
                        "end": end.normalize() if pd.notna(end) else start,
                        "density": density, "species": species,
                    })
                start, density, species = pd.NaT, float("nan"), ""
        if pd.notna(start):
            cycles.append({"start": start, "end": None, "density": density, "species": species})
        return cycles

    def _ec_build_events(df):
        """One row per event (Started / Restock / Partial H / Full H).
        Returns (events DataFrame, number of ponds that could not be dated)."""
        keys = ["Customer", "Farm Name with Code", "Pond Number"]
        events = []
        undated = 0

        for (cust, farm, pond), grp in df.groupby(keys, sort=False):
            g = grp.sort_values("Timestamp", kind="mergesort")
            cycles = _ec_cycles(g)
            if not cycles and (g["Cycle Type"].astype(str).str.strip() != "Soon to be").any():
                undated += 1

            # ---- harvest events (both slots, de-duplicated)
            pond_events, seen = [], set()
            for _, r in g.iterrows():
                row_day = _ec_ts(r.get("Date", ""))
                for sfx, status_col in (("", "Harvest Status"), (" 2", "Harvest Status 2")):
                    if str(r.get(status_col, "")).strip().upper() == "H":
                        continue                      # removed via recycle bin
                    h_type = str(r.get(f"Harvest Type{sfx}", "")).strip()
                    if not h_type:
                        continue
                    h_day = _ec_ts(r.get(f"Harvest Date{sfx}", ""))
                    if pd.isna(h_day):
                        h_day = row_day
                    if pd.isna(h_day):
                        continue
                    kg_raw = str(r.get(f"Harvest KG{sfx}", "")).strip()
                    abw_raw = str(r.get(f"Harvest ABW{sfx}", "")).strip()
                    dkey = (h_day, h_type.lower(), kg_raw, abw_raw)
                    if dkey in seen:
                        continue
                    seen.add(dkey)
                    sub_day = _ec_ts(r.get("Harvest Submitted Date", ""))
                    kg = _ec_parse_kg(kg_raw)
                    pond_events.append({
                        "Type": "Full H" if "full" in h_type.lower() else "Partial H",
                        "HDate": h_day,
                        "SubDate": sub_day if pd.notna(sub_day) else h_day,
                        "KG": kg, "KGRaw": kg_raw, "ABW": abw_raw,
                        "Value": _ec_value(kg, abw_raw),
                        "Species": str(r.get("Species Culture", "")).strip(),
                    })

            # ---- link each harvest to its crop cycle
            for e in pond_events:
                e["Cycle"] = None
                for i, c in enumerate(cycles):
                    if c["start"] <= e["HDate"] and (c["end"] is None or e["HDate"] <= c["end"]):
                        e["Cycle"] = i
                        break
            cycle_kg, cycle_hist = {}, {}
            for e in sorted(pond_events, key=lambda x: x["HDate"]):
                if e["Cycle"] is None:
                    continue
                if pd.notna(e["KG"]):
                    cycle_kg[e["Cycle"]] = cycle_kg.get(e["Cycle"], 0.0) + e["KG"]
                kg_txt = f" ({e['KG']:,.0f} KG)" if pd.notna(e["KG"]) else ""
                cycle_hist.setdefault(e["Cycle"], []).append(f"{e['Type']} {e['HDate']:%Y-%m-%d}{kg_txt}")

            for e in pond_events:
                ci = e["Cycle"]
                cycle_days, cycle_total, history = None, None, ""
                if ci is not None:
                    c = cycles[ci]
                    history = " → ".join([f"Started {c['start']:%Y-%m-%d}"] + cycle_hist.get(ci, []))
                    if e["Type"] == "Full H":
                        cycle_days = (e["HDate"] - c["start"]).days
                        cycle_total = cycle_kg.get(ci, 0.0)
                events.append({
                    "Customer": cust, "Farm Name with Code": farm, "Pond Number": pond,
                    "Type": e["Type"], "HDate": e["HDate"], "SubDate": e["SubDate"],
                    "Species": e["Species"], "Density": float("nan"),
                    "KG": e["KG"], "KGRaw": e["KGRaw"], "ABW": e["ABW"], "Value": e["Value"],
                    "CycleDays": cycle_days, "CycleKG": cycle_total, "History": history,
                    "EmptyDays": None,
                })

            # ---- start / restock events
            for i, c in enumerate(cycles):
                restock = i > 0
                empty = None
                if restock and cycles[i - 1]["end"] is not None:
                    empty = (c["start"] - cycles[i - 1]["end"]).days
                events.append({
                    "Customer": cust, "Farm Name with Code": farm, "Pond Number": pond,
                    "Type": "Restock" if restock else "Started",
                    "HDate": c["start"], "SubDate": c["start"],
                    "Species": c["species"], "Density": c["density"],
                    "KG": float("nan"), "KGRaw": "", "ABW": "", "Value": float("nan"),
                    "CycleDays": None, "CycleKG": None, "History": "", "EmptyDays": empty,
                })

        cols = ["Customer", "Farm Name with Code", "Pond Number", "Type", "HDate", "SubDate", "Species",
                "Density", "KG", "KGRaw", "ABW", "Value", "CycleDays", "CycleKG", "History", "EmptyDays"]
        ev = pd.DataFrame(events, columns=cols)
        if len(ev):
            ev["HDate"] = pd.to_datetime(ev["HDate"])
            ev["SubDate"] = pd.to_datetime(ev["SubDate"])
        return ev, undated

    def _ec_grid_html(year, month, month_df, today):
        by_day = {d: g for d, g in month_df.groupby(month_df["Day"].dt.day)}
        kg_by_day = {
            d: g.loc[g["Type"].isin(["Partial H", "Full H"]), "KG"].sum() for d, g in by_day.items()
        }
        max_kg = max(kg_by_day.values(), default=0)

        cell_base = ("border:1px solid #D6EBDD;vertical-align:top;height:92px;padding:4px 6px;"
                     "color:#0F2A1C;font-size:0.8rem;")
        head = "".join(
            f"<th style='border:1px solid #D6EBDD;background:#ECF7F0;color:#0F2A1C;padding:4px;"
            f"font-size:0.75rem;'>{d}</th>"
            for d in ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        )
        rows = ""
        for week in calendar.Calendar(firstweekday=0).monthdayscalendar(year, month):
            tds = ""
            for d in week:
                if d == 0:
                    tds += f"<td style='{cell_base}background:#f6f6f6;'></td>"
                    continue
                g = by_day.get(d)
                bg, extra = "#ffffff", ""
                if date(year, month, d) == today:
                    extra = "outline:2px solid #16A34A;outline-offset:-2px;"
                inner = f"<div style='font-weight:700;font-size:0.85rem;'>{d}</div>"
                if g is not None:
                    counts = g["Type"].value_counts()
                    badges = " ".join(f"{EC_ICONS[t]}{int(counts[t])}" for t in EC_ORDER if t in counts)
                    inner += f"<div style='font-size:0.85rem;margin-top:2px;line-height:1.5;'>{badges}</div>"
                    kg = kg_by_day.get(d, 0)
                    if kg > 0:
                        alpha = 0.08 + 0.32 * (kg / max_kg if max_kg else 0)
                        bg = f"rgba(22,163,74,{alpha:.2f})"
                        inner += f"<div style='font-size:0.75rem;font-weight:700;margin-top:2px;'>{kg:,.0f} KG</div>"
                    else:
                        bg = "#f0f6ff"
                tds += f"<td style='{cell_base}background:{bg};{extra}'>{inner}</td>"
            rows += f"<tr>{tds}</tr>"
        return (
            "<div style='overflow-x:auto;width:100%;'>"
            "<table style='width:100%;table-layout:fixed;border-collapse:collapse;min-width:640px;'>"
            f"<thead><tr>{head}</tr></thead><tbody>{rows}</tbody></table></div>"
        )

    def _ec_fmt(v, decimals=0):
        return "" if pd.isna(v) else f"{v:,.{decimals}f}"

    def _ec_show_day(day_df, day):
        counts = day_df["Type"].value_counts()
        kg_total = day_df.loc[day_df["Type"].isin(["Partial H", "Full H"]), "KG"].sum()
        parts = [f"{EC_ICONS[t]} {int(counts[t])} {t}" for t in EC_ORDER if t in counts]
        st.markdown(f"**{day:%A, %Y-%m-%d}** — " + " · ".join(parts) + f" · **{kg_total:,.2f} KG harvested**")

        base = {"Zone": "Zone", "Customer": "Customer Name", "Farm Name with Code": "Farm Name with Code",
                "Pond Number": "Pond No", "Species": "Species"}
        order_cols = ["Zone", "Customer", "Farm Name with Code", "Pond Number"]

        sub = day_df[day_df["Type"] == "Started"].sort_values(order_cols)
        if len(sub):
            st.markdown(f"##### {EC_ICONS['Started']} Pond started ({len(sub)})")
            out = sub[list(base)].rename(columns=base)
            out["Stocking Density"] = sub["Density"].map(_ec_fmt)
            st.dataframe(out, use_container_width=True, hide_index=True)

        sub = day_df[day_df["Type"] == "Restock"].sort_values(order_cols)
        if len(sub):
            st.markdown(f"##### {EC_ICONS['Restock']} Restocked after Full H ({len(sub)})")
            out = sub[list(base)].rename(columns=base)
            out["Stocking Density"] = sub["Density"].map(_ec_fmt)
            out["Days Empty Since Last Full H"] = sub["EmptyDays"].map(_ec_fmt)
            st.dataframe(out, use_container_width=True, hide_index=True)

        sub = day_df[day_df["Type"] == "Partial H"].sort_values(order_cols)
        if len(sub):
            st.markdown(f"##### {EC_ICONS['Partial H']} Partial H ({len(sub)})")
            out = sub[list(base)].rename(columns=base)
            out["Harvest KG"] = sub["KG"].map(lambda v: _ec_fmt(v, 2))
            out["ABW"] = sub["ABW"].replace("", "-")
            out["Estimated Harvest Value"] = sub["Value"].map(lambda v: _ec_fmt(v, 2))
            out["Cycle History"] = sub["History"]
            st.dataframe(out, use_container_width=True, hide_index=True)

        sub = day_df[day_df["Type"] == "Full H"].sort_values(order_cols)
        if len(sub):
            st.markdown(f"##### {EC_ICONS['Full H']} Full H ({len(sub)})")
            out = sub[list(base)].rename(columns=base)
            out["Harvest KG"] = sub["KG"].map(lambda v: _ec_fmt(v, 2))
            out["ABW"] = sub["ABW"].replace("", "-")
            out["Estimated Harvest Value"] = sub["Value"].map(lambda v: _ec_fmt(v, 2))
            out["Cycle Length (days)"] = sub["CycleDays"].map(_ec_fmt)
            out["Cycle Total KG"] = sub["CycleKG"].map(lambda v: _ec_fmt(v, 2))
            out["Cycle History"] = sub["History"]
            st.dataframe(out, use_container_width=True, hide_index=True)

    def _ec_render():
        st.markdown("---")
        st.markdown("#### 📆 Event Calendar — Starts & Harvests")

        top1, top2 = st.columns([1, 3])
        with top1:
            if st.button("🔄 Refresh data", key="ec_refresh_btn"):
                _ec_cached_load.clear()
        with top2:
            include_deleted = st.checkbox(
                "Include records marked Deleted in the data-entry app (same basis as Pond Layout / Pond Timeline)",
                value=True, key="ec_include_deleted",
            )

        with st.spinner("Loading events..."):
            df = _ec_cached_load(include_deleted)

        required = {"Customer", "Farm Name with Code", "Pond Number", "Date", "DOC", "Density", "Species Culture",
                    "Cycle Type", "Timestamp", "Harvest Type", "Harvest Type 2", "Harvest Date", "Harvest Date 2"}
        if len(df) == 0 or not required.issubset(df.columns):
            st.info("No records available yet to build the event calendar.")
            return

        ev, undated = _ec_build_events(df)
        if len(ev) == 0:
            st.info("No start or harvest events found yet.")
            return

        zone_lookup = customer_df[["Customer Name", "Farm Name with Code", "Zone"]].drop_duplicates(
            subset=["Customer Name", "Farm Name with Code"]
        ).rename(columns={"Customer Name": "Customer"})
        ev = ev.merge(zone_lookup, on=["Customer", "Farm Name with Code"], how="left")
        ev["Zone"] = ev["Zone"].fillna("").astype(str).str.strip()
        ev.loc[ev["Zone"].str.lower() == "nan", "Zone"] = ""
        ev["Zone"] = ev["Zone"].replace("", "No Zone")

        # ---- filters
        f1, f2, f3, f4 = st.columns([1.2, 1.4, 1.4, 1.6])
        with f1:
            basis = st.selectbox("Place harvests on", ["Harvest Date", "Harvest Submitted Date"],
                                 index=0, key="ec_basis")
        zones = sorted(ev["Zone"].unique().tolist())
        with f2:
            sel_zones = st.multiselect("Zone(s)", zones, default=zones, key="ec_zones")
        species = sorted([s for s in ev["Species"].astype(str).str.strip().unique() if s])
        with f3:
            sel_species = st.multiselect("Species", species, default=species, key="ec_species")
        with f4:
            sel_types = st.multiselect("Events", EC_ORDER, default=EC_ORDER, key="ec_types",
                                       format_func=lambda t: f"{EC_ICONS[t]} {t}")

        sp_clean = ev["Species"].astype(str).str.strip()
        ev = ev[
            ev["Zone"].isin(sel_zones)
            & (sp_clean.isin(sel_species) | (sp_clean == ""))
            & ev["Type"].isin(sel_types)
        ].copy()
        if len(ev) == 0:
            st.info("No events match the selected filters.")
            return
        ev["Day"] = ev["SubDate"] if basis == "Harvest Submitted Date" else ev["HDate"]
        ev["Day"] = pd.to_datetime(ev["Day"]).dt.normalize()

        # ---- month picker
        today = date.today()
        years = sorted(set(ev["Day"].dt.year.tolist()) | {today.year})
        m1, m2 = st.columns(2)
        with m1:
            year = st.selectbox("Year", years, index=years.index(today.year), key="ec_year")
        with m2:
            month = st.selectbox("Month", list(range(1, 13)), index=today.month - 1,
                                 format_func=lambda m: calendar.month_name[m], key="ec_month")

        month_df = ev[(ev["Day"].dt.year == year) & (ev["Day"].dt.month == month)]

        # ---- month summary
        n = month_df["Type"].value_counts()
        started = int(n.get("Started", 0))
        restock = int(n.get("Restock", 0))
        partial = int(n.get("Partial H", 0))
        full = int(n.get("Full H", 0))
        kg_month = month_df.loc[month_df["Type"].isin(["Partial H", "Full H"]), "KG"].sum()
        mc = st.columns(6)
        mc[0].metric("🟦 Ponds started", started)
        mc[1].metric("🔁 Restocked", restock)
        mc[2].metric("🟨 Partial H", partial)
        mc[3].metric("🟩 Full H", full)
        mc[4].metric("Harvested KG", f"{kg_month:,.0f}")
        mc[5].metric("Net running ponds", f"{started + restock - full:+d}")

        # ---- calendar grid
        st.markdown(f"**{calendar.month_name[month]} {year}**")
        st.markdown(_ec_grid_html(year, month, month_df, today), unsafe_allow_html=True)
        st.caption(
            "🟦 started · 🔁 restocked after a Full H · 🟨 Partial H · 🟩 Full H. Green shading = harvest KG that day "
            "(darker = heavier); light blue = only starts. Today has a green outline. Pick a day below for details."
        )

        if len(month_df) == 0:
            st.info(f"No events in {calendar.month_name[month]} {year} for the selected filters.")
        else:
            # ---- day detail
            day_counts = month_df.groupby("Day")["Type"].apply(
                lambda s: " ".join(f"{EC_ICONS[t]}{int((s == t).sum())}" for t in EC_ORDER if (s == t).any())
            )
            days = sorted(day_counts.index.tolist())
            labels = {d: f"{d:%Y-%m-%d (%a)}   {day_counts[d]}" for d in days}
            today_ts = pd.Timestamp(today)
            default_idx = days.index(today_ts) if today_ts in days else len(days) - 1
            picked = st.selectbox("Select a day to see its events", days, index=default_idx,
                                  format_func=lambda d: labels[d], key=f"ec_day_{year}_{month}")
            _ec_show_day(month_df[month_df["Day"] == picked], picked)

            out = month_df.sort_values(["Day", "Type", "Zone", "Customer", "Farm Name with Code", "Pond Number"])
            csv = out[["Day", "Type", "Zone", "Customer", "Farm Name with Code", "Pond Number", "Species",
                       "Density", "KG", "ABW", "Value", "CycleDays", "CycleKG", "History"]].assign(
                Day=lambda d: d["Day"].dt.strftime("%Y-%m-%d")
            ).to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                "⬇️ Download this month's events (CSV)", csv,
                file_name=f"event_calendar_{year}_{month:02d}.csv", mime="text/csv", key="ec_dl_csv",
            )

        notes = [
            "Started Date = saved row Date minus DOC; a Full H closes the cycle and any later start on that pond is a "
            "restock. A combined multi-pond harvest like \"2000 (2)\" is shown as this pond's share. Estimated value "
            "uses 1500 + 20 per 1 g of ABW above 10. Harvests removed with the recycle bin in All Harvest Details are "
            "not shown. Any harvest type other than Full is counted as Partial H."
        ]
        if undated:
            notes.append(f"{undated} pond(s) have no valid DOC/Date, so their start could not be dated.")
        st.caption(" ".join(notes))

    _ec_render()


if _nav == '🗺️ Running Map':
    # =========================================================================
    # RUNNING MAP — the Running List's area-wise running FARM count, drawn as a
    # map layout. Same rules as Running List: latest record per pond, and a
    # farm is "running" while at least one of its ponds is not Full H.
    # Under each area box: its running farms with Due date and Last Order
    # (same rules as the Last Feed Purchased Report).
    # Puttalam Zone first, then Middle Zone, then Chilaw Zone. Read-only.
    # =========================================================================
    st.markdown("---")
    st.markdown("#### 🗺️ Running Map")

    @st.cache_data(ttl=120, show_spinner=False)
    def _map_cached_data():
        return load_data()

    @st.cache_data(ttl=120, show_spinner=False)
    def _map_cached_sales():
        return load_sales_data()

    if st.button("🔄 Refresh data", key="map_refresh_btn"):
        _map_cached_data.clear()
        _map_cached_sales.clear()

    with st.spinner("Loading running map..."):
        _map_df = _map_cached_data()

    _map_required = {"Customer", "Farm Name with Code", "Pond Number", "Date",
                     "Harvest Type", "Harvest Type 2"}
    if len(_map_df) == 0 or not _map_required.issubset(_map_df.columns):
        st.info("No pond records found, so the map cannot be drawn.")
        st.stop()

    _map_df = _map_df.copy()
    _map_df["_ParsedDate"] = pd.to_datetime(_map_df["Date"], errors="coerce")
    _map_ponds = (
        _map_df.dropna(subset=["_ParsedDate"])
        .sort_values("_ParsedDate")
        .groupby(["Customer", "Farm Name with Code", "Pond Number"], as_index=False)
        .last()
    )
    _map_ponds["_IsFull"] = _map_ponds.apply(
        lambda r: "full" in (str(r.get("Harvest Type 2", "")).strip()
                             or str(r.get("Harvest Type", "")).strip()).lower(),
        axis=1,
    )
    _map_farms = (
        _map_ponds.groupby(["Customer", "Farm Name with Code"])
        .agg(_Ponds=("Pond Number", "nunique"), _Full=("_IsFull", "sum"))
        .reset_index()
    )
    _map_farms = _map_farms[_map_farms["_Full"] < _map_farms["_Ponds"]]

    # Zone and Area come from Customer List.xlsx (first matching row).
    _map_lookup = customer_df[["Customer Name", "Farm Name with Code", "Zone", "Area"]].drop_duplicates(
        subset=["Customer Name", "Farm Name with Code"]
    ).rename(columns={"Customer Name": "Customer"})
    _map_farms = _map_farms.merge(_map_lookup, on=["Customer", "Farm Name with Code"], how="left")
    for _mc in ["Zone", "Area"]:
        _map_farms[_mc] = _map_farms[_mc].fillna("").astype(str).str.strip()
        _map_farms.loc[_map_farms[_mc].str.lower() == "nan", _mc] = ""
    _map_farms["Area"] = _map_farms["Area"].replace("", "No Area")

    _map_zone = _map_farms[_map_farms["Zone"].str.lower() == "middle zone"]

    # Area names are matched ignoring capitals, spaces and punctuation.
    def _map_key(_name):
        return "".join(ch for ch in str(_name).lower() if ch.isalnum())

    _map_zone = _map_zone.assign(_AreaKey=_map_zone["Area"].map(_map_key))
    _map_total = len(_map_zone)

    # ---- Last FEED purchase per Customer Code -----------------------------
    def _map_order_label(desc):
        _l = re.sub(r"(?i)\bnanami\b", "N", str(desc))
        return re.sub(r"(?i)\bego\b", "E", _l)

    def _map_customer_code(cust_name, farm_name):
        _match = customer_df[
            (customer_df["Customer Name"] == cust_name) & (customer_df["Farm Name with Code"] == farm_name)
        ]
        if len(_match) == 0:
            return ""
        for _cand in _CUSTOMER_CODE_COLUMN_CANDIDATES:
            if _cand in customer_df.columns:
                _val = str(_match.iloc[0].get(_cand, "")).strip()
                if _val and _val.lower() != "nan":
                    return _val
        return ""

    try:
        _map_sales = _map_cached_sales()
    except Exception:
        _map_sales = None
        st.warning("Sales Details could not be loaded, so Due date and Last Order are blank.")

    _map_info = {}
    if _map_sales is not None and len(_map_sales) > 0:
        _ms = _map_sales.copy()
        _ms["Quantity"] = pd.to_numeric(_ms["Quantity"], errors="coerce").fillna(0)
        _ms["_ParsedDate"] = pd.to_datetime(_ms["Date"], errors="coerce")
        _mfeed = _ms[
            _ms["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")
            & (_ms["Quantity"] > 0)
        ].dropna(subset=["_ParsedDate"])
        _mfeed = _mfeed.assign(_CodeKey=_mfeed["Customer Code"].astype(str).str.strip().str.lower())
        _map_today = pd.Timestamp(date.today())
        for _ck, _g in _mfeed.groupby("_CodeKey"):
            _ld = _g["_ParsedDate"].max()
            _same = _g[_g["_ParsedDate"] == _ld]
            _parts = [f"{_map_order_label(d)} ({q:g})"
                      for d, q in zip(_same["Item Description"], _same["Quantity"])]
            _map_info[_ck] = ((_map_today - _ld).days, ", ".join(_parts))

    # ---- Draw the map ------------------------------------------------------
    def _map_esc(_v):
        return (str(_v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                .replace("$", "&#36;"))

    _map_td = "border:1px solid #000;color:#000;padding:3px 6px;line-height:1.3;"

    def _map_area_html(_label):
        _adf = _map_zone[_map_zone["_AreaKey"] == _map_key(_label)].sort_values(
            by=["Customer", "Farm Name with Code"]
        )
        # Area bar: name + running farm count
        _html = (
            "<table style='width:100%;border-collapse:collapse;margin:0;background:#fff;font-size:0.95rem;'>"
            f"<tr><td style='{_map_td}font-weight:700;'>{_label}</td>"
            f"<td style='{_map_td}width:60px;text-align:center;font-weight:700;'>{len(_adf)}</td></tr></table>"
        )
        if len(_adf) == 0:
            return f"<div>{_html}</div>"
        _rows = (
            "<tr>" + "".join(
                f"<td style='{_map_td}background:#f2f2f2;font-weight:700;'>{h}</td>"
                for h in ["Customer - Farm", "Due date", "Last Order"]
            ) + "</tr>"
        )
        for _cust, _farm in zip(_adf["Customer"], _adf["Farm Name with Code"]):
            _code = _map_customer_code(_cust, _farm).strip().lower()
            _due, _order = _map_info.get(_code, ("", ""))
            _due_style = f"{_map_td}text-align:center;"
            # Same colors as the report: over 7 days red, 4 to 7 days green.
            if _due != "" and _due > 7:
                _due_style += "background:#ff0000;color:#fff;font-weight:700;"
            elif _due != "" and 4 <= _due <= 7:
                _due_style += "background:#00b050;color:#fff;font-weight:700;"
            _rows += (
                f"<tr><td style='{_map_td}'>{_map_esc(_cust)} - {_map_esc(_farm)}</td>"
                f"<td style='{_due_style}'>{_due}</td>"
                f"<td style='{_map_td}'>{_map_esc(_order)}</td></tr>"
            )
        return (
            f"<div>{_html}"
            "<table style='width:100%;border-collapse:collapse;table-layout:fixed;margin:0;"
            "background:#fff;font-size:0.75rem;overflow-wrap:anywhere;'>"
            "<colgroup><col style='width:44%'><col style='width:15%'><col style='width:41%'></colgroup>"
            f"{_rows}</table></div>"
        )

    _map_left = ["Koththanthiew", "Kattakadu", "Wattawan", "Poonapitiya", "Udappuwa"]
    _map_right = ["Mundalama", "Keeriyankalliya"]
    _map_top, _map_bottom = "Mangalaeliya", "Pulichchikulama"
    _map_col = "display:flex;flex-direction:column;gap:18px;min-width:0;"

    # =========================================================================
    # PUTTALAM ZONE — shown first. Same rules and box style as the other zones.
    # It borrows _map_zone for the shared box builder and restores it at the end.
    # =========================================================================
    _map_zone_keep = _map_zone
    _map_zone = _map_farms[_map_farms["Zone"].str.lower().str.startswith("puttalam")]
    _map_zone = _map_zone.assign(_AreaKey=_map_zone["Area"].map(_map_key))
    _put_total = len(_map_zone)

    _put_left = ["Kalpiti Road"]
    _put_bottom = ["Karaba", "Pulidivayal", "Virithodai", "Madurankuliya",
                   "Kanamulla", "Koththanthiew"]
    _put_right = ["8th Mile Post", "6th Mile Post", "Anakutti", "Sewwanthiew"]
    _put_far = ["5 th Mile post", "Manathiew"]

    st.markdown(
        "<div style='overflow-x:auto;'>"
        "<div style='min-width:1350px;border:2px solid #000;background:#fff;'>"
        "<div style='display:flex;background:#ffff00;color:#000;font-weight:700;border-bottom:2px solid #000;'>"
        "<div style='flex:1;text-align:center;padding:4px;'>PUTTALAM ZONE</div>"
        f"<div style='width:80px;text-align:center;padding:4px;border-left:2px solid #000;'>{_put_total}</div></div>"
        "<div style='display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:18px 20px;padding:24px;'>"
        # Row 1: left area, lagoon, the two right-hand columns
        f"<div style='{_map_col}justify-content:flex-end;padding-bottom:40px;'>"
        + "".join(_map_area_html(a) for a in _put_left)
        + "</div>"
        "<div style='min-height:460px;background:#bdd7ee;border:1px solid #000;color:#000;display:flex;"
        "align-items:center;justify-content:center;text-align:center;font-weight:700;font-size:1.6rem;'>"
        "PUTTALAM LAGOON</div>"
        f"<div style='{_map_col}justify-content:center;'>"
        + "".join(_map_area_html(a) for a in _put_right)
        + f"</div><div style='{_map_col}justify-content:center;'>"
        + "".join(_map_area_html(a) for a in _put_far)
        + "</div>"
        # Row 2: areas below the lagoon
        f"<div style='{_map_col}grid-column:2;'>"
        + "".join(_map_area_html(a) for a in _put_bottom)
        + "</div></div></div></div>",
        unsafe_allow_html=True,
    )

    # ---- Puttalam PDF: A4 landscape, continues on a next page when needed ----
    def _put_build_pdf():
        from io import BytesIO
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.pdfgen import canvas
        from reportlab.platypus import Paragraph, Table, TableStyle

        page_w, page_h = landscape(A4)
        margin, bar_h, gap, col_gap = 18, 18, 8, 9
        inner_w = page_w - 2 * margin
        col_w = (inner_w - 16 - 3 * col_gap) / 4
        x_cols = [margin + 8 + i * (col_w + col_gap) for i in range(4)]
        page_top = page_h - margin - 2 * bar_h - 8
        room = page_top - margin

        cell = ParagraphStyle("putcell", fontName="Helvetica", fontSize=7, leading=8.4)
        bold = ParagraphStyle("putbold", parent=cell, fontName="Helvetica-Bold")
        bar = ParagraphStyle("putbar", parent=bold, fontSize=8.5, leading=10.5)
        due_white = ParagraphStyle("putdue", parent=bold, alignment=1, textColor=colors.white)
        due_plain = ParagraphStyle("putdueplain", parent=cell, alignment=1)

        def _para(text, style):
            return Paragraph(_map_esc(text).replace("&#36;", "$"), style)

        def _area_table(label):
            adf = _map_zone[_map_zone["_AreaKey"] == _map_key(label)].sort_values(
                by=["Customer", "Farm Name with Code"]
            )
            data = [[_para(label, bar), "", _para(len(adf), bar)]]
            extra = [("SPAN", (0, 0), (1, 0))]
            if len(adf) > 0:
                data.append([_para(h, bold) for h in ("Customer - Farm", "Due", "Last Order")])
                extra.append(("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#f2f2f2")))
                for row_no, (cust, farm) in enumerate(
                    zip(adf["Customer"], adf["Farm Name with Code"]), start=2
                ):
                    code = _map_customer_code(cust, farm).strip().lower()
                    due, order = _map_info.get(code, ("", ""))
                    due_style = due_plain
                    if due != "" and due >= 4:
                        due_style = due_white
                        fill = "#ff0000" if due > 7 else "#00b050"
                        extra.append(("BACKGROUND", (1, row_no), (1, row_no), colors.HexColor(fill)))
                    data.append([_para(f"{cust} - {farm}", cell), _para(due, due_style), _para(order, cell)])
            table = Table(data, colWidths=[col_w * 0.44, col_w * 0.14, col_w * 0.42],
                          repeatRows=min(2, len(data)))
            table.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2),
                ("TOPPADDING", (0, 0), (-1, -1), 1.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ] + extra))
            return table

        def _height(table):
            return table.wrap(col_w, 10000)[1]

        pages = {}

        def _place(column, table, page, y):
            # y is the distance used from the top of the page's map area
            while table is not None:
                height, leftover = _height(table), None
                if height > room - y:
                    pieces = table.split(col_w, room - y)
                    if len(pieces) == 2:
                        table, leftover = pieces
                        height = _height(table)
                    elif y > 0:
                        page, y = page + 1, 0
                        continue
                pages.setdefault(page, []).append((column, table, y, height))
                y += height + gap
                table = leftover
                if table is not None:
                    page, y = page + 1, 0
            return page, y

        left = [_area_table(a) for a in _put_left]
        right = [_area_table(a) for a in _put_right]
        far = [_area_table(a) for a in _put_far]
        right_h = sum(_height(t) + gap for t in right)
        lagoon_h = min(max(250, right_h), 340)

        page, y = 0, max(0, lagoon_h - sum(_height(t) + gap for t in left) - 25)
        for table in left:
            page, y = _place(0, table, page, y)

        page, y = 0, lagoon_h + gap
        for name in _put_bottom:
            page, y = _place(1, _area_table(name), page, y)

        for column, tables in ((2, right), (3, far)):
            used = sum(_height(t) + gap for t in tables)
            page, y = 0, max(0, (lagoon_h - used) / 2)
            for table in tables:
                page, y = _place(column, table, page, y)

        buf = BytesIO()
        c = canvas.Canvas(buf, pagesize=(page_w, page_h))
        c.setTitle("Running Map - Puttalam Zone")
        for page_no in range(max(pages, default=0) + 1):
            c.setFillColor(colors.black)
            c.setFont("Helvetica-Bold", 11)
            c.drawCentredString(page_w / 2, page_h - margin - 11,
                                f"Running Map - {date.today().strftime('%Y/%m/%d')}")
            top = page_h - margin - bar_h
            c.setFillColor(colors.yellow)
            c.rect(margin, top - bar_h, inner_w, bar_h, fill=1, stroke=1)
            c.setFillColor(colors.black)
            c.line(margin + inner_w - 55, top, margin + inner_w - 55, top - bar_h)
            c.drawCentredString(page_w / 2, top - 13, "PUTTALAM ZONE")
            c.drawCentredString(margin + inner_w - 27.5, top - 13, str(_put_total))
            if page_no == 0:
                c.setFillColor(colors.HexColor("#bdd7ee"))
                c.rect(x_cols[1], page_top - lagoon_h, col_w, lagoon_h, fill=1, stroke=1)
                c.setFillColor(colors.black)
                c.setFont("Helvetica-Bold", 14)
                c.drawCentredString(x_cols[1] + col_w / 2, page_top - lagoon_h / 2 - 5, "PUTTALAM LAGOON")
            for column, table, y, height in pages.get(page_no, []):
                _height(table)
                table.drawOn(c, x_cols[column], page_top - y - height)
            c.showPage()
        c.save()
        return buf.getvalue()

    try:
        _put_pdf = _put_build_pdf()
    except ImportError:
        st.warning("PDF download needs the reportlab package. Add reportlab to requirements.txt.")
    else:
        st.download_button(
            "⬇️ Download Puttalam Zone Map (PDF)",
            _put_pdf,
            file_name=f"running_map_puttalam_zone_{date.today().strftime('%Y%m%d')}.pdf",
            mime="application/pdf",
            key="dl_put_map_pdf",
        )

    _put_known = {_map_key(a) for a in _put_left + _put_bottom + _put_right + _put_far}
    _put_other = _map_zone[~_map_zone["_AreaKey"].isin(_put_known)]
    if len(_put_other) > 0:
        st.warning(
            f"Puttalam Zone: {len(_put_other)} running farm(s) are in the total but not on the map, "
            "because their Area name has no matching box: "
            + ", ".join(f"{a} ({n})" for a, n in _put_other["Area"].value_counts().items())
        )

    st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
    _map_zone = _map_zone_keep

    st.markdown(
        "<div style='overflow-x:auto;'>"
        "<div style='min-width:1150px;border:2px solid #000;background:#fff;'>"
        "<div style='display:flex;background:#ffff00;color:#000;font-weight:700;border-bottom:2px solid #000;'>"
        "<div style='flex:1;text-align:center;padding:4px;'>MIDDLE ZONE</div>"
        f"<div style='width:80px;text-align:center;padding:4px;border-left:2px solid #000;'>{_map_total}</div></div>"
        "<div style='display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:24px;padding:24px;'>"
        f"<div style='{_map_col}justify-content:space-around;'>"
        + "".join(_map_area_html(a) for a in _map_left)
        + f"</div><div style='{_map_col}'>"
        + _map_area_html(_map_top)
        + "<div style='flex:1;min-height:450px;background:#9bc2e6;border:1px solid #000;color:#000;"
          "display:flex;align-items:center;justify-content:center;font-weight:700;font-size:1.6rem;'>"
          "MUNDEL LAGOON</div>"
        + _map_area_html(_map_bottom)
        + f"</div><div style='{_map_col}justify-content:space-around;'>"
        + "".join(_map_area_html(a) for a in _map_right)
        + "</div></div></div></div>",
        unsafe_allow_html=True,
    )

    # ---- PDF download: the same map, fitted on one A4 landscape page --------
    def _map_build_pdf():
        from io import BytesIO
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.pdfgen import canvas
        from reportlab.platypus import Paragraph, Table, TableStyle

        page_w, page_h = landscape(A4)
        margin, title_h, pad, gap, col_gap = 18, 18, 10, 8, 14
        inner_w = page_w - 2 * margin
        col_w = (inner_w - 2 * pad - 2 * col_gap) / 3

        cell = ParagraphStyle("mapcell", fontName="Helvetica", fontSize=7, leading=8.4)
        bold = ParagraphStyle("mapbold", parent=cell, fontName="Helvetica-Bold")
        bar = ParagraphStyle("mapbar", parent=bold, fontSize=9, leading=11)
        due_white = ParagraphStyle("mapdue", parent=bold, alignment=1, textColor=colors.white)
        due_plain = ParagraphStyle("mapdueplain", parent=cell, alignment=1)

        def _para(text, style):
            return Paragraph(_map_esc(text).replace("&#36;", "$"), style)

        def _tbl(data, widths, extra):
            table = Table(data, colWidths=widths)
            table.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 1.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ] + extra))
            return table

        def _area_tables(label):
            adf = _map_zone[_map_zone["_AreaKey"] == _map_key(label)].sort_values(
                by=["Customer", "Farm Name with Code"]
            )
            parts = [_tbl([[_para(label, bar), _para(len(adf), bar)]], [col_w - 36, 36], [])]
            if len(adf) > 0:
                data = [[_para(h, bold) for h in ("Customer - Farm", "Due date", "Last Order")]]
                extra = [("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#f2f2f2"))]
                for row_no, (cust, farm) in enumerate(
                    zip(adf["Customer"], adf["Farm Name with Code"]), start=1
                ):
                    code = _map_customer_code(cust, farm).strip().lower()
                    due, order = _map_info.get(code, ("", ""))
                    due_style = due_plain
                    if due != "" and due >= 4:
                        due_style = due_white
                        fill = "#ff0000" if due > 7 else "#00b050"
                        extra.append(("BACKGROUND", (1, row_no), (1, row_no), colors.HexColor(fill)))
                    data.append([_para(f"{cust} - {farm}", cell), _para(due, due_style), _para(order, cell)])
                parts.append(_tbl(data, [col_w * 0.44, col_w * 0.14, col_w * 0.42], extra))
            sizes = [t.wrap(col_w, 10000)[1] for t in parts]
            return list(zip(parts, sizes)), sum(sizes)

        left = [_area_tables(a) for a in _map_left]
        right = [_area_tables(a) for a in _map_right]
        top, bottom = _area_tables(_map_top), _area_tables(_map_bottom)

        # Height the map needs; if more than the page, the whole map is scaled.
        min_lagoon = 110
        avail_h = page_h - 2 * margin - title_h
        body_h = max(
            avail_h - title_h - 2 * pad,
            sum(h for _, h in left) + gap * (len(left) - 1),
            sum(h for _, h in right) + gap * (len(right) - 1),
            top[1] + bottom[1] + min_lagoon + 2 * gap,
        )
        map_h = title_h + 2 * pad + body_h
        scale = min(1.0, (page_h - 2 * margin) / (map_h + title_h))

        buf = BytesIO()
        c = canvas.Canvas(buf, pagesize=(page_w, page_h))
        c.setTitle("Running Map - Middle Zone")
        c.translate((page_w - inner_w * scale) / 2, page_h - margin)
        c.scale(scale, scale)

        # Report title, yellow zone bar with total, outer border
        c.setFont("Helvetica-Bold", 11)
        c.drawCentredString(inner_w / 2, -11, f"Running Map - {date.today().strftime('%Y/%m/%d')}")
        y_top = -title_h
        c.setFillColor(colors.yellow)
        c.rect(0, y_top - title_h, inner_w, title_h, fill=1, stroke=1)
        c.setFillColor(colors.black)
        c.line(inner_w - 55, y_top, inner_w - 55, y_top - title_h)
        c.drawCentredString(inner_w / 2, y_top - 13, "MIDDLE ZONE")
        c.drawCentredString(inner_w - 27.5, y_top - 13, str(_map_total))
        c.rect(0, y_top - map_h, inner_w, map_h, fill=0, stroke=1)

        def _draw(area, x, y):
            for table, height in area[0]:
                y -= height
                table.drawOn(c, x, y)

        body_top = y_top - title_h - pad
        x_left, x_mid, x_right = pad, pad + col_w + col_gap, pad + 2 * (col_w + col_gap)

        for x, areas in ((x_left, left), (x_right, right)):
            space = (body_h - sum(h for _, h in areas)) / len(areas)
            y = body_top - space / 2
            for area in areas:
                _draw(area, x, y)
                y -= area[1] + space

        _draw(top, x_mid, body_top)
        _draw(bottom, x_mid, body_top - body_h + bottom[1])
        lagoon_h = body_h - top[1] - bottom[1] - 2 * gap
        lagoon_y = body_top - top[1] - gap - lagoon_h
        c.setFillColor(colors.HexColor("#9bc2e6"))
        c.rect(x_mid, lagoon_y, col_w, lagoon_h, fill=1, stroke=1)
        c.setFillColor(colors.black)
        c.setFont("Helvetica-Bold", 16)
        c.drawCentredString(x_mid + col_w / 2, lagoon_y + lagoon_h / 2 - 5, "MUNDEL LAGOON")

        c.showPage()
        c.save()
        return buf.getvalue()

    try:
        _map_pdf = _map_build_pdf()
    except ImportError:
        st.warning("PDF download needs the reportlab package. Add reportlab to requirements.txt.")
    else:
        st.download_button(
            "⬇️ Download Running Map (PDF)",
            _map_pdf,
            file_name=f"running_map_middle_zone_{date.today().strftime('%Y%m%d')}.pdf",
            mime="application/pdf",
            key="dl_map_pdf",
        )

    # Areas in the data that have no box on the map are listed, so that the
    # header total can always be checked against the boxes.
    _map_known = {_map_key(a) for a in _map_left + _map_right + [_map_top, _map_bottom]}
    _map_other = _map_zone[~_map_zone["_AreaKey"].isin(_map_known)]
    if len(_map_other) > 0:
        st.warning(
            f"{len(_map_other)} running farm(s) are in the total but not on the map, "
            "because their Area name has no matching box: "
            + ", ".join(f"{a} ({n})" for a, n in _map_other["Area"].value_counts().items())
        )

    # =========================================================================
    # CHILAW ZONE — same rules and box style as Middle Zone, shown after it.
    # Must stay after the Middle Zone code, because it re-uses _map_zone.
    # =========================================================================
    st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
    _map_zone = _map_farms[_map_farms["Zone"].str.lower().str.startswith("chilaw")]
    _map_zone = _map_zone.assign(_AreaKey=_map_zone["Area"].map(_map_key))
    _chi_total = len(_map_zone)

    # Rows from top to bottom, following the given layout. "low" boxes sit
    # between the left and middle columns, under the lagoon.
    _CHI_ROWS = [
        {"mid": "Pinkattiya"},
        {"left": "Muthupanthiya"},
        {"left": "Naguleliya", "mid": "Bogahawetiya"},
        {"mid": "Wairankattuwa"},
        {"mid": "Arachchikattuwa"},
        {"mid": "Kottage"},
        {"mid": "Bangadeniya"},
        {"left": "Wattakkaliya", "mid": "Jayabima"},
        {"left": "Ambakadawila", "lagoon": True},
        {"right": "Madampe"},
        {"low": "Iranawila"},
        {"low": "Thoduwawa"},
    ]

    _chi_cells = []
    for _r, _row in enumerate(_CHI_ROWS, start=1):
        for _slot, _col in (("left", 1), ("mid", 2), ("right", 3)):
            if _slot in _row:
                _chi_cells.append(
                    f"<div style='grid-row:{_r};grid-column:{_col};min-width:0;'>"
                    f"{_map_area_html(_row[_slot])}</div>"
                )
        if "low" in _row:
            _chi_cells.append(
                f"<div style='grid-row:{_r};grid-column:1 / 3;width:calc(50% - 12px);"
                f"justify-self:center;min-width:0;'>{_map_area_html(_row['low'])}</div>"
            )
        if _row.get("lagoon"):
            _chi_cells.append(
                f"<div style='grid-row:{_r};grid-column:2;min-height:420px;background:#9bc2e6;"
                "border:1px solid #000;color:#000;display:flex;align-items:center;"
                "justify-content:center;text-align:center;font-weight:700;font-size:1.6rem;'>"
                "CHILAW<br>LAGOON</div>"
            )

    st.markdown(
        "<div style='overflow-x:auto;'>"
        "<div style='min-width:1150px;border:2px solid #000;background:#fff;'>"
        "<div style='display:flex;background:#ffff00;color:#000;font-weight:700;border-bottom:2px solid #000;'>"
        "<div style='flex:1;text-align:center;padding:4px;'>CHILAW ZONE</div>"
        f"<div style='width:80px;text-align:center;padding:4px;border-left:2px solid #000;'>{_chi_total}</div></div>"
        "<div style='display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:18px 24px;"
        "align-items:start;padding:24px;'>"
        + "".join(_chi_cells)
        + "</div></div></div>",
        unsafe_allow_html=True,
    )

    # ---- Chilaw PDF: A4 portrait, continues on a next page when lists are long
    def _chi_build_pdf():
        from io import BytesIO
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle
        from reportlab.pdfgen import canvas
        from reportlab.platypus import Paragraph, Table, TableStyle

        page_w, page_h = A4
        margin, bar_h, gap, col_gap = 18, 18, 7, 10
        inner_w = page_w - 2 * margin
        col_w = (inner_w - 16 - 2 * col_gap) / 3
        x_cols = {"left": margin + 8}
        x_cols["mid"] = x_cols["left"] + col_w + col_gap
        x_cols["right"] = x_cols["mid"] + col_w + col_gap
        x_cols["low"] = (x_cols["left"] + x_cols["mid"]) / 2

        cell = ParagraphStyle("chicell", fontName="Helvetica", fontSize=7, leading=8.4)
        bold = ParagraphStyle("chibold", parent=cell, fontName="Helvetica-Bold")
        bar = ParagraphStyle("chibar", parent=bold, fontSize=8.5, leading=10.5)
        due_white = ParagraphStyle("chidue", parent=bold, alignment=1, textColor=colors.white)
        due_plain = ParagraphStyle("chidueplain", parent=cell, alignment=1)

        def _para(text, style):
            return Paragraph(_map_esc(text).replace("&#36;", "$"), style)

        def _area_table(label):
            adf = _map_zone[_map_zone["_AreaKey"] == _map_key(label)].sort_values(
                by=["Customer", "Farm Name with Code"]
            )
            data = [[_para(label, bar), "", _para(len(adf), bar)]]
            extra = [("SPAN", (0, 0), (1, 0))]
            if len(adf) > 0:
                data.append([_para(h, bold) for h in ("Customer - Farm", "Due", "Last Order")])
                extra.append(("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#f2f2f2")))
                for row_no, (cust, farm) in enumerate(
                    zip(adf["Customer"], adf["Farm Name with Code"]), start=2
                ):
                    code = _map_customer_code(cust, farm).strip().lower()
                    due, order = _map_info.get(code, ("", ""))
                    due_style = due_plain
                    if due != "" and due >= 4:
                        due_style = due_white
                        fill = "#ff0000" if due > 7 else "#00b050"
                        extra.append(("BACKGROUND", (1, row_no), (1, row_no), colors.HexColor(fill)))
                    data.append([_para(f"{cust} - {farm}", cell), _para(due, due_style), _para(order, cell)])
            table = Table(data, colWidths=[col_w * 0.44, col_w * 0.14, col_w * 0.42],
                          repeatRows=min(2, len(data)))
            table.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 2),
                ("RIGHTPADDING", (0, 0), (-1, -1), 2),
                ("TOPPADDING", (0, 0), (-1, -1), 1.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ] + extra))
            return table

        buf = BytesIO()
        c = canvas.Canvas(buf, pagesize=A4)
        c.setTitle("Running Map - Chilaw Zone")
        page_top = page_h - margin - 2 * bar_h - 8
        page_room = page_top - margin

        def _new_page():
            c.setFillColor(colors.black)
            c.setFont("Helvetica-Bold", 11)
            c.drawCentredString(page_w / 2, page_h - margin - 11,
                                f"Running Map - {date.today().strftime('%Y/%m/%d')}")
            top = page_h - margin - bar_h
            c.setFillColor(colors.yellow)
            c.rect(margin, top - bar_h, inner_w, bar_h, fill=1, stroke=1)
            c.setFillColor(colors.black)
            c.line(margin + inner_w - 55, top, margin + inner_w - 55, top - bar_h)
            c.drawCentredString(page_w / 2, top - 13, "CHILAW ZONE")
            c.drawCentredString(margin + inner_w - 27.5, top - 13, str(_chi_total))
            return page_top

        y = _new_page()
        for row in _CHI_ROWS:
            tables = [(slot, _area_table(row[slot])) for slot in ("left", "mid", "right", "low") if slot in row]
            heights = [t.wrap(col_w, 10000)[1] for _, t in tables]
            if row.get("lagoon"):
                heights.append(150)
            row_h = max(heights)
            if row_h > y - margin and y < page_top:
                c.showPage()
                y = _new_page()

            if row.get("lagoon"):
                lag_h = min(row_h, page_room)
                c.setFillColor(colors.HexColor("#9bc2e6"))
                c.rect(x_cols["mid"], y - lag_h, col_w, lag_h, fill=1, stroke=1)
                c.setFillColor(colors.black)
                c.setFont("Helvetica-Bold", 16)
                mid_x = x_cols["mid"] + col_w / 2
                c.drawCentredString(mid_x, y - lag_h / 2 + 4, "CHILAW")
                c.drawCentredString(mid_x, y - lag_h / 2 - 15, "LAGOON")

            # An area list taller than one page is split and carried over.
            pending = tables
            while pending:
                rest, used = [], 0
                for slot, table in pending:
                    height = table.wrap(col_w, 10000)[1]
                    if height > y - margin:
                        pieces = table.split(col_w, y - margin)
                        if len(pieces) == 2:
                            table, leftover = pieces
                            rest.append((slot, leftover))
                            height = table.wrap(col_w, 10000)[1]
                    table.drawOn(c, x_cols[slot], y - height)
                    used = max(used, height)
                if rest:
                    c.showPage()
                    y = _new_page()
                else:
                    y -= max(used, row_h if row.get("lagoon") else 0) + gap
                pending = rest

            if not tables:
                y -= row_h + gap

        c.showPage()
        c.save()
        return buf.getvalue()

    try:
        _chi_pdf = _chi_build_pdf()
    except ImportError:
        st.warning("PDF download needs the reportlab package. Add reportlab to requirements.txt.")
    else:
        st.download_button(
            "⬇️ Download Chilaw Zone Map (PDF)",
            _chi_pdf,
            file_name=f"running_map_chilaw_zone_{date.today().strftime('%Y%m%d')}.pdf",
            mime="application/pdf",
            key="dl_chi_map_pdf",
        )

    _chi_known = {_map_key(row[k]) for row in _CHI_ROWS for k in ("left", "mid", "right", "low") if k in row}
    _chi_other = _map_zone[~_map_zone["_AreaKey"].isin(_chi_known)]
    if len(_chi_other) > 0:
        st.warning(
            f"Chilaw Zone: {len(_chi_other)} running farm(s) are in the total but not on the map, "
            "because their Area name has no matching box: "
            + ", ".join(f"{a} ({n})" for a, n in _chi_other["Area"].value_counts().items())
        )

if _nav != _NAV_MAIN:
    st.stop()

# =========================================================================
# STEP 1: "Enter Water Quality Data" — Customer / Farm selection.
# For the manager this is just a filter to choose whose records to view —
# there is no data entry after this, only the read-only table below.
# =========================================================================
st.subheader("📋 Enter Customer Details")

col1, col2 = st.columns(2)
with col1:
    customer = st.selectbox("Customer Name *", all_customers, key="customer_select")

farm_options = sorted(
    customer_df.loc[customer_df["Customer Name"] == customer, "Farm Name with Code"]
    .dropna().unique().tolist()
)
if not farm_options:
    farm_options = ["-- No farms found for this customer --"]

with col2:
    farm = st.selectbox("Farm Name with Code *", farm_options, key=f"farm_select_{customer}")

farm_row_match = customer_df[
    (customer_df["Customer Name"] == customer) & (customer_df["Farm Name with Code"] == farm)
]
if len(farm_row_match) > 0 and "Marketing Manager" in customer_df.columns:
    mm = farm_row_match.iloc[0].get("Marketing Manager", "")
    if str(mm).strip():
        st.caption(f"Marketing Manager: {mm}")

# The Customer Code / Customer ID for the selected farm (used below to
# filter the Sales Details sheet). "Customer List.xlsx" may store this
# under any of a few likely column names — the first one that exists and
# has a non-blank value for this row wins.
_CUSTOMER_CODE_COLUMN_CANDIDATES = [
    "Customer Code", "Customer ID", "Customer Code with Code", "Code", "Cust Code",
]
selected_customer_code = ""
if len(farm_row_match) > 0:
    for _cand in _CUSTOMER_CODE_COLUMN_CANDIDATES:
        if _cand in customer_df.columns:
            _val = str(farm_row_match.iloc[0].get(_cand, "")).strip()
            if _val and _val.lower() != "nan":
                selected_customer_code = _val
                break

# =========================================================================
# ALL SAVED RECORDS — read-only, straight from the Google Sheet, for the
# selected Customer + Farm across every pond.
# =========================================================================
st.markdown("---")
st.markdown(f"#### 📊 All Saved Records — {farm}")

if st.button("🔄 Refresh"):
    st.rerun()

# Hidden by default — tick this to show the full "All Saved Records"
# table below. The totals / Pond Layout sections further down are
# unaffected and still show either way.
show_all_saved_records = st.checkbox(
    "Show All Saved Records table", value=False, key="show_all_saved_records"
)

# FIX: rows flagged Deleted = Yes in the Sheet are now INCLUDED here, so
# they stay visible in "All Saved Records", "Pond Layout" and "Pond
# Timeline" (all three are built from df_farm_summary / the timeline's
# own include_deleted load). Every other section of the page still reads
# load_data() and keeps hiding deleted rows exactly as before.
df_farm_summary = load_data(include_deleted=True)
_farm_required = {"Customer", "Farm Name with Code"}
if len(df_farm_summary) > 0 and _farm_required.issubset(df_farm_summary.columns):
    df_farm_summary = df_farm_summary[
        (df_farm_summary["Customer"] == customer) & (df_farm_summary["Farm Name with Code"] == farm)
    ].copy()
else:
    df_farm_summary = pd.DataFrame(columns=COLUMN_ORDER)

# The totals below (Total Density, Total Expecting Harvest and the feed
# "Do not exceed" limits used by Sales Details) keep their ORIGINAL
# behaviour — they are calculated from the farm's rows WITHOUT the ones
# flagged Deleted = Yes, so only the three displays above change.
if "Deleted" in df_farm_summary.columns:
    _farm_deleted_mask = df_farm_summary["Deleted"].astype(str).str.strip().str.lower().isin(["yes", "true", "1"])
else:
    _farm_deleted_mask = pd.Series(False, index=df_farm_summary.index)
df_farm_totals_src = df_farm_summary[~_farm_deleted_mask].copy()

# Initialized here (before the branch below) so both are always defined —
# even when this farm has no saved records yet — since the Sales Details
# section further down the page reads total_density_by_species to compute
# the NANAMI feed "Do not exceed" limits.
total_expect_harvest_kg = None
total_density_by_species = {}
# Same as total_density_by_species but INCLUDES Full H ponds. Used only
# for the NANAMI / EGO feed "Do not exceed" limits in Sales Details.
total_density_for_feed_limit_by_species = {}

if len(df_farm_summary) > 0:
    if "Date" in df_farm_summary.columns:
        df_farm_summary["_ParsedDate"] = pd.to_datetime(df_farm_summary["Date"], errors="coerce")
        df_farm_totals_src["_ParsedDate"] = pd.to_datetime(df_farm_totals_src["Date"], errors="coerce")

        # Latest saved record per pond — shared basis for both totals below
        # (built from df_farm_totals_src, i.e. without Deleted = Yes rows).
        _latest_per_pond = None
        if "Pond Number" in df_farm_totals_src.columns:
            _latest_per_pond = (
                df_farm_totals_src.dropna(subset=["_ParsedDate"])
                .sort_values("_ParsedDate")
                .groupby("Pond Number", as_index=False)
                .last()
            )

        # Total Expect Harvest (KG) for the farm = each pond's MOST RECENT
        # saved record's "Expect Harvest (KG)" value, summed across every
        # pond on this farm (not every historical row, which would double
        # count a pond's earlier daily estimates). Same logic as app.py.
        if _latest_per_pond is not None and "Expect Harvest (KG)" in df_farm_summary.columns:
            # Ponds whose latest record is a Full Harvest (2nd slot first,
            # then 1st slot) are excluded from this total.
            _expect_not_full_h_mask = ~_latest_per_pond.apply(
                lambda _p: "full" in (
                    str(_p.get("Harvest Type 2", "")).strip() or str(_p.get("Harvest Type", "")).strip()
                ).lower(),
                axis=1,
            )
            _harvest_vals = pd.to_numeric(
                _latest_per_pond.loc[_expect_not_full_h_mask, "Expect Harvest (KG)"], errors="coerce"
            ).dropna()
            if len(_harvest_vals) > 0:
                total_expect_harvest_kg = float(_harvest_vals.sum())

        # Total Density for the farm = each pond's MOST RECENT saved
        # record's "Density" value, summed across every pond on this farm
        # EXCEPT ponds whose latest record shows a Full Harvest (checking
        # Harvest Type 2 first, then Harvest Type — same "2nd slot wins"
        # rule used by the Pond Layout section below). Split out per
        # Species Culture (e.g. Vannamei ponds get their own total,
        # separate from Monodon ponds) instead of one combined number,
        # since a farm can be running more than one species at once.
        if _latest_per_pond is not None and "Density" in df_farm_summary.columns:
            def _is_pond_full_h_for_density(prow):
                _t = str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()
                return "full" in _t.lower()

            _not_full_h_mask = ~_latest_per_pond.apply(_is_pond_full_h_for_density, axis=1)
            _density_pool = _latest_per_pond.loc[_not_full_h_mask].copy()
            _density_pool["Density"] = pd.to_numeric(_density_pool["Density"], errors="coerce")
            _density_pool = _density_pool.dropna(subset=["Density"])
            if len(_density_pool) > 0:
                if "Species Culture" in _density_pool.columns:
                    _density_species_label = (
                        _density_pool["Species Culture"].astype(str).str.strip().replace("", "Unspecified")
                    )
                else:
                    _density_species_label = pd.Series("Unspecified", index=_density_pool.index)
                total_density_by_species = (
                    _density_pool.groupby(_density_species_label)["Density"].sum().to_dict()
                )

            # ---- Feed-limit density: same idea, but Full H ponds are NOT excluded.
            _feed_limit_pool = _latest_per_pond.copy()
            _feed_limit_pool["Density"] = pd.to_numeric(_feed_limit_pool["Density"], errors="coerce")
            _feed_limit_pool = _feed_limit_pool.dropna(subset=["Density"])
            if len(_feed_limit_pool) > 0:
                if "Species Culture" in _feed_limit_pool.columns:
                    _feed_limit_species_label = (
                        _feed_limit_pool["Species Culture"].astype(str).str.strip().replace("", "Unspecified")
                    )
                else:
                    _feed_limit_species_label = pd.Series("Unspecified", index=_feed_limit_pool.index)
                total_density_for_feed_limit_by_species = (
                    _feed_limit_pool.groupby(_feed_limit_species_label)["Density"].sum().to_dict()
                )

        sort_cols = [c for c in ["Pond Number"] if c in df_farm_summary.columns] + ["_ParsedDate"]
        df_farm_summary = df_farm_summary.sort_values(by=sort_cols).drop(columns=["_ParsedDate"])

    # "DOC Today" = this row's saved DOC + however many days have passed
    # between its Date and today (i.e. what the DOC would be right now).
    # It's a live, always-changing number rather than something actually
    # saved in the Sheet, so it's shown in red/bold to stand out. Rows
    # whose Cycle Type is "Soon to be" haven't actually started yet, so
    # DOC Today just stays 0 for them instead of counting elapsed days.
    # A row whose Harvest Type (checking the more recent Harvest Type 2
    # first, then Harvest Type) says "Full" instead STOPS ADVANCING at
    # that row's Full Harvest date — the pond was fully harvested there,
    # so DOC Today shouldn't keep counting up to today. Same rule used
    # for "DOC" in the All Harvest Details table below.
    def _compute_doc_today(row):
        if str(row.get("Cycle Type") or "").strip() == "Soon to be":
            return "0"
        parsed = pd.to_datetime(row.get("Date"), errors="coerce")
        if pd.isna(parsed):
            return ""
        try:
            doc_num = int(float(row.get("DOC")))
        except (TypeError, ValueError):
            return ""
        _t2 = str(row.get("Harvest Type 2", "")).strip().lower()
        _t1 = str(row.get("Harvest Type", "")).strip().lower()
        _full_harvest_date_str = ""
        if "full" in _t2:
            _full_harvest_date_str = str(row.get("Harvest Date 2", "")).strip()
        elif "full" in _t1:
            _full_harvest_date_str = str(row.get("Harvest Date", "")).strip()
        if _full_harvest_date_str:
            _full_harvest_date = pd.to_datetime(_full_harvest_date_str, errors="coerce")
            if pd.notna(_full_harvest_date):
                return str(doc_num + (_full_harvest_date - parsed).days)
        days_passed = (pd.Timestamp(date.today()) - parsed).days
        return str(doc_num + days_passed)

    df_farm_summary["DOC Today"] = df_farm_summary.apply(_compute_doc_today, axis=1)

    # "Survival Rate" = Survival QTY expressed as a percentage of the
    # pond's stocked Density for that row (Survival QTY / Density * 100).
    # Density here is treated as the stocking count for the pond (same
    # value shown as "Stocking Density" in the Pond Layout cards below),
    # so this reads as "what fraction of what was stocked is still
    # estimated to be alive". Blank/zero/non-numeric Density or Survival
    # QTY leaves the cell blank rather than showing a divide-by-zero or
    # bogus value.
    def _compute_survival_rate(row):
        density_val = pd.to_numeric(row.get("Density"), errors="coerce")
        survival_qty_val = pd.to_numeric(row.get("Survival QTY"), errors="coerce")
        if pd.isna(density_val) or density_val <= 0 or pd.isna(survival_qty_val):
            return ""
        return f"{(survival_qty_val / density_val) * 100:,.2f}%"

    df_farm_summary["Survival Rate"] = df_farm_summary.apply(_compute_survival_rate, axis=1)

    _farm_display_cols = ["Pond Number", "Date", "Species Culture", "Cycle Type", "DOC", "DOC Today", "Density",
                           "Feed Per Day", "ABW", "Expect Harvest (KG)", "Survival QTY", "Survival Rate",
                           "Issues", "Water Color", "Grade", "Remark", "Technician",
                           "Harvest Date", "Harvest Type", "Harvest KG", "Harvest ABW",
                           "Harvest Date 2", "Harvest Type 2", "Harvest KG 2", "Harvest ABW 2"]
    _farm_display_cols = [c for c in _farm_display_cols if c in df_farm_summary.columns]

    # st.dataframe has no way to color/bold an individual column's text, so
    # this one table is rendered as a plain HTML table instead ("All Harvest
    # Details" below keeps using st.dataframe as before).
    def _escape_html(v):
        return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def _render_highlighted_table(df, cols, highlight_col, highlight_style="color:red;font-weight:bold;"):
        header_html = "".join(
            f"<th style='padding:6px 10px;border-bottom:2px solid #ccc;text-align:left;white-space:nowrap;'>{_escape_html(c)}</th>"
            for c in cols
        )
        rows_html = ""
        for _, r in df.iterrows():
            cells_html = ""
            for c in cols:
                cell_style = "padding:6px 10px;border-bottom:1px solid #eee;white-space:nowrap;"
                if c == highlight_col:
                    cell_style += highlight_style
                cells_html += f"<td style='{cell_style}'>{_escape_html(r.get(c, ''))}</td>"
            rows_html += f"<tr>{cells_html}</tr>"
        return (
            "<div style='overflow-x:auto; width:100%;'>"
            "<table style='width:100%; border-collapse:collapse; font-size:0.9rem;'>"
            f"<thead><tr>{header_html}</tr></thead>"
            f"<tbody>{rows_html}</tbody>"
            "</table></div>"
        )

    if show_all_saved_records:
        st.markdown(
            _render_highlighted_table(df_farm_summary, _farm_display_cols, "DOC Today"),
            unsafe_allow_html=True,
        )
        st.caption(f"{len(df_farm_summary)} saved record(s) across all ponds for {farm}.")

    if total_density_by_species:
        for _density_species, _density_val in total_density_by_species.items():
            st.markdown(
                f"**🧮 {_density_species} Ponds Total Density — {farm}: {_density_val:,.2f}**"
            )
        st.caption(
            "(sum of each pond's latest Density, excluding ponds at Full Harvest, split by Species Culture)"
        )

    if total_expect_harvest_kg is not None:
        st.markdown(
            f"**🌾 Total Expecting Harvest (KG) — {farm}: {total_expect_harvest_kg:,.2f} kg** "
            "(sum of each pond's latest Expect Harvest (KG) estimate, excluding Full H ponds)"
        )

    # =========================================================================
    # POND LAYOUT — one card per Pond Number (using that pond's most recent
    # saved record). This combines the interactive colored-box "Pond
    # Layout" with the extra detail fields shown on the printable "Farm
    # Overview Report" pond cards below: alongside the big DOC Today /
    # Full H / Soon to be status and the WQ Special Cases flag + Total
    # Harvest KG, each card now also shows Stocking Density, L.V.D (that
    # pond's own saved Date), Feed/Day, ABW, and an Expecting Harvest
    # (KG) / Harvest Weight line — same fields, same "2nd harvest slot wins"
    # and combined-harvest-KG parsing rules used by the Farm Overview
    # Report further down this page.
    #
    # NOTE: this section reads df_farm_summary, which now INCLUDES rows
    # flagged Deleted = Yes, so deleted records still show here.
    # =========================================================================
    if "Pond Number" in df_farm_summary.columns and "DOC Today" in df_farm_summary.columns:
        st.markdown("---")
        st.markdown(f"#### 🟦 Pond Layout — {farm}")

        _pond_latest = (
            df_farm_summary.assign(_PondSortDate=pd.to_datetime(df_farm_summary["Date"], errors="coerce"))
            .dropna(subset=["_PondSortDate"])
            .sort_values("_PondSortDate")
            .groupby("Pond Number", as_index=False)
            .last()
            .sort_values("Pond Number")
        )

        def _escape_html_pond(v):
            return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

        def _pond_harvest_type(prow):
            return str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()

        # A pond keeps showing Partial H if it had a Partial harvest in its
        # CURRENT SEASON (rows after its last Full H) — not just its most
        # recent row (daily entries often leave Harvest Type blank after the
        # harvest day). An older season's Partial H no longer carries over
        # once the pond is re-stocked after a Full H.
        # Full H intentionally does NOT carry forward this way — it only
        # reflects the pond's latest record, same as before.
        _partial_history_by_pond = {
            _pn: _has_partial_current_season(_g)
            for _pn, _g in df_farm_summary.groupby("Pond Number")
        }

        # Latest NOTES per pond (the Sheet's last column, "Notes") — the most
        # recent saved record for that pond that actually has text in Notes.
        # Shown above each pond's box in the loop below. A pond with no Notes
        # text on any record simply has no entry here and shows nothing.
        _latest_notes_by_pond = {}
        if "Notes" in df_farm_summary.columns:
            _notes_src = df_farm_summary.assign(
                _NotesSortDate=pd.to_datetime(df_farm_summary["Date"], errors="coerce")
            )
            _notes_src = _notes_src[
                _notes_src["Notes"].astype(str).str.strip().replace("nan", "") != ""
            ]
            if len(_notes_src) > 0:
                _notes_src = _notes_src.sort_values("_NotesSortDate", kind="mergesort", na_position="first")
                _latest_notes_by_pond = (
                    _notes_src.groupby("Pond Number")["Notes"].last().astype(str).str.strip().to_dict()
                )

        # A Harvest KG / Harvest KG 2 cell is normally a plain number for a
        # single pond. But when a Partial (or Full) Harvest is done across
        # several ponds at once (e.g. Ponds 1 and 2 harvested together), the
        # user enters the COMBINED total with the pond count in parentheses,
        # e.g. "2000 (2)" — meaning 2000 kg total split across 2 ponds, and
        # that same combined value is saved on EACH of those ponds' own
        # rows. So this returns each pond's PER-POND share (2000 / 2 = 1000)
        # instead of counting the full combined figure for every pond
        # involved. Plain numeric values (no parentheses) are returned
        # as-is; unparseable values return NaN. Same parser used by the
        # Farm Overview Report further down this page.
        def _parse_pond_harvest_kg(raw_value):
            _s = str(raw_value).strip()
            if not _s:
                return float("nan")
            _match = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", _s)
            if _match:
                _total = pd.to_numeric(_match.group(1).replace(",", ""), errors="coerce")
                _count = pd.to_numeric(_match.group(2), errors="coerce")
                if pd.notna(_total) and pd.notna(_count) and _count > 0:
                    return _total / _count
                return float("nan")
            return pd.to_numeric(_s.replace(",", ""), errors="coerce")

        # Total Harvest KG per pond — summed across EVERY saved record for
        # that pond (not just its latest one), so a pond that had one or
        # more Partial H harvests and then later a Full H harvest gets both
        # added together. Each row can contribute from both harvest slots
        # (Harvest KG / Harvest KG 2) whenever that slot's own Harvest Type
        # is filled in — a slot with a KG value but no Type text is skipped,
        # same "Type must say something" guard used elsewhere in this file.
        def _harvest_kg_sum_row(row):
            _row_total = 0.0
            _t1 = str(row.get("Harvest Type", "")).strip()
            _kg1 = _parse_pond_harvest_kg(row.get("Harvest KG", ""))
            if _t1 and pd.notna(_kg1):
                _row_total += _kg1
            _t2 = str(row.get("Harvest Type 2", "")).strip()
            _kg2 = _parse_pond_harvest_kg(row.get("Harvest KG 2", ""))
            if _t2 and pd.notna(_kg2):
                _row_total += _kg2
            return _row_total

        # Pond Layout only: the "Total: X KG" shown on a card counts the harvests
        # of the pond's CURRENT season only, so a restocked pond doesn't carry
        # the previous season's harvest total.
        #   * pond still has its latest row at Full H -> the season that just
        #     ended (rows after the previous Full H, up to and including this one)
        #   * new rows exist after the last Full H     -> only those new rows
        #   * pond never had a Full H                  -> all its rows
        # The Pond Timeline below does NOT use this — it keeps drawing every season.
        def _display_season_rows(group):
            g = group.sort_values("Timestamp", kind="mergesort").reset_index(drop=True)
            _full_flag = (
                g["Harvest Type"].astype(str).str.lower().str.contains("full")
                | g["Harvest Type 2"].astype(str).str.lower().str.contains("full")
            )
            _full_pos = [i for i, f in enumerate(_full_flag.tolist()) if f]
            if not _full_pos:
                return g
            if _full_pos[-1] == len(g) - 1:
                _start = _full_pos[-2] + 1 if len(_full_pos) > 1 else 0
                return g.iloc[_start:]
            return g.iloc[_full_pos[-1] + 1:]

        _total_harvest_kg_by_pond = {
            _pn: sum(_harvest_kg_sum_row(_r) for _, _r in _display_season_rows(_g).iterrows())
            for _pn, _g in df_farm_summary.groupby("Pond Number")
        }

        def _pond_status(prow):
            _pond_no_status = prow.get("Pond Number", "")
            _h_type_lower = _pond_harvest_type(prow).lower()
            _has_partial_history = bool(_partial_history_by_pond.get(_pond_no_status, False))
            if "full" in _h_type_lower:
                return "Full H"
            elif "partial" in _h_type_lower or _has_partial_history:
                return "Partial H"
            elif str(prow.get("Cycle Type", "")).strip() == "Soon to be":
                return "Soon to be"
            else:
                return "Running"

        def _pond_box_color(prow):
            _status = _pond_status(prow)
            if _status == "Partial H":
                return "#fff3cd"  # yellow — Partial Harvest
            elif _status == "Full H":
                return "#d4edda"  # green — Full Harvest
            elif _status == "Soon to be":
                return "#e2e2e2"  # gray — cycle hasn't started yet
            else:
                return "#eaf4ff"  # default blue — no harvest yet

        def _species_letter(prow):
            _species = str(prow.get("Species Culture", "")).strip().lower()
            if "vannamei" in _species:
                return "V"
            elif "monodon" in _species:
                return "M"
            else:
                return ""

        _pond_boxes_html = ""
        for _, _prow in _pond_latest.iterrows():
            _pond_no = _escape_html_pond(_prow.get("Pond Number", ""))
            _box_color = _pond_box_color(_prow)
            _status_box = _pond_status(_prow)

            # Latest Notes for this pond (Sheet's last column) — shown ABOVE
            # the pond box. Empty when the pond has no Notes text.
            _notes_val = str(_latest_notes_by_pond.get(_prow.get("Pond Number", ""), "")).strip()
            _notes_html = (
                "<div style='width:210px;box-sizing:border-box;margin-bottom:4px;padding:4px 6px;"
                "background:#fffbe6;border:1px solid #e6c200;border-radius:6px;font-size:0.8rem;"
                "color:#333;text-align:left;line-height:1.3;word-break:break-word;'>"
                f"{_escape_html_pond(_notes_val)}</div>"
                if _notes_val and _notes_val.lower() != "nan" else ""
            )

            # Sad-face icon shown in the top-right corner of the box when
            # this pond's latest saved record has any text in the
            # "WQ Special Cases" column, plus the same text repeated as a
            # small label under the box.
            _wq_special_val = str(_prow.get("WQ Special Cases", "")).strip()
            _wq_special_icon_html = (
                "<div style='position:absolute;top:2px;right:4px;font-size:1.3rem;line-height:1;' "
                "title='WQ Special Case'>🫨</div>"
                if _wq_special_val else ""
            )
            _wq_special_text_html = (
                f"<div style='font-size:0.85rem;color:#b45309;text-align:center;"
                f"max-width:190px;margin-top:2px;'>🫨 {_escape_html_pond(_wq_special_val)}</div>"
                if _wq_special_val else ""
            )

            # ---- Farm-Overview-style detail lines shown on every card:
            # Stocking Density, L.V.D (this pond's own saved Date),
            # Feed/Day, ABW.
            _density_val = pd.to_numeric(_prow.get("Density", ""), errors="coerce")
            _density_str = f"{_density_val:,.0f}" if pd.notna(_density_val) else "-"
            _lvd_str = _escape_html_pond(str(_prow.get("Date", "")).strip() or "-")
            _feed_day_str = _escape_html_pond(_prow.get("Feed Per Day", "") or "-")
            _abw_str = _escape_html_pond(_prow.get("ABW", "") or "-")
            _extra_details_html = (
                "<div style='font-size:0.85rem;color:#333;text-align:left;width:100%;"
                "padding:0 8px;margin-top:4px;line-height:1.4;'>"
                f"<div>Stocking Density - {_density_str}</div>"
                f"<div>L.V.D - {_lvd_str}</div>"
                f"<div>Feed/Day - {_feed_day_str} &nbsp;|&nbsp; ABW - {_abw_str}</div>"
                "</div>"
            )

            # Issues (from this pond's latest saved record) — shown at the
            # bottom inside the box as "Disease: <issue>", with the issue
            # text in red. Stays empty when the latest record has no Issues.
            _issues_val = str(_prow.get("Issues", "")).strip()
            _issues_html = (
                "<div style='margin-top:auto;width:100%;text-align:center;font-size:0.85rem;"
                "font-weight:bold;border-top:1px dashed #bbb;padding-top:3px;'>"
                "<span style='color:#333;'></span>"
                f"<span style='color:red;'>{_escape_html_pond(_issues_val)}</span></div>"
                if _issues_val and _issues_val.lower() != "nan" else ""
            )

            if _status_box == "Full H":
                # Full H ponds: show "Full H" + its Harvest Date, plus the
                # pond's Total Harvest KG (all harvests summed) instead of
                # DOC Today.
                _h_date = str(_prow.get("Harvest Date 2", "")).strip() or str(_prow.get("Harvest Date", "")).strip()
                _h_date = _escape_html_pond(_h_date or "-")
                _total_kg_box = _total_harvest_kg_by_pond.get(_prow.get("Pond Number", ""), 0)
                _total_kg_html = (
                    f"<div style='font-size:0.75rem;color:#333;'>Total: {_total_kg_box:,.2f} KG</div>"
                    if _total_kg_box else ""
                )
                _box_middle_html = (
                    "<div style='font-size:1.2rem;font-weight:bold;color:red;'>Full H</div>"
                    f"<div style='font-size:0.75rem;color:#333;'>Harvest Date - {_h_date}</div>"
                    f"{_total_kg_html}"
                )
            elif _status_box == "Soon to be":
                # Soon to be ponds: show "Soon to be" instead of DOC Today,
                # matching the gray box color already assigned by
                # _pond_box_color() for this status.
                _box_middle_html = (
                    "<div style='font-size:1.1rem;font-weight:bold;color:#555;'>Soon to be</div>"
                )
            else:
                # Running / Partial H ponds: keep showing the DOC Today
                # number, but the label under it now shows the pond's
                # Started Date (today's date minus DOC Today days) instead
                # of the literal "DOC Today" text. Partial H ponds
                # additionally show the pond's Total Harvest KG (all
                # harvests summed so far) — Running ponds have no harvest
                # yet, so this stays blank for them.
                if _status_box == "Partial H":
                    _total_kg_box = _total_harvest_kg_by_pond.get(_prow.get("Pond Number", ""), 0)
                    _total_kg_html = (
                        f"<div style='font-size:0.7rem;color:#333;'>Total: {_total_kg_box:,.2f} KG</div>"
                        if _total_kg_box else ""
                    )
                else:
                    _total_kg_html = ""

                _doc_today_raw = _prow.get("DOC Today", "")
                _doc_today_val = _escape_html_pond(_doc_today_raw or "-")
                try:
                    _started_date = (
                        pd.Timestamp(date.today()) - pd.Timedelta(days=int(float(_doc_today_raw)))
                    ).strftime("%Y-%m-%d")
                except (TypeError, ValueError):
                    _started_label = "Started on ---"
                    _started_date = None
                if _started_date is not None:
                    _started_label = f"Started on {_started_date}"
                _box_middle_html = (
                    f"<div style='font-size:1.4rem;font-weight:bold;color:red;'>{_doc_today_val}</div>"
                    f"<div style='font-size:0.7rem;color:#777;'>{_escape_html_pond(_started_label)}</div>"
                    f"{_total_kg_html}"
                )

            # Expecting Harvest (KG) / Harvest Weight line — same label
            # switch and "2nd slot wins" rule used by the Farm Overview
            # Report's printable pond cards further down this page. Uses
            # the same _parse_pond_harvest_kg() parser as the "Total: X KG"
            # line above — a plain pd.to_numeric() here would fail on a
            # combined-harvest value like "3500 (2)" (3500kg split across
            # 2 ponds) and silently show "-" even though a real number was
            # saved, which is why Harvest Weight could show "-" while
            # Total still showed the correct figure.
            if _status_box == "Full H":
                _t2_expect = str(_prow.get("Harvest Type 2", "")).strip().lower()
                _kg2_expect = _parse_pond_harvest_kg(_prow.get("Harvest KG 2", ""))
                _kg1_expect = _parse_pond_harvest_kg(_prow.get("Harvest KG", ""))
                _harvest_kg_val = _kg2_expect if ("full" in _t2_expect and pd.notna(_kg2_expect)) else _kg1_expect
                _expect_label = "Harvest Weight"
                _expect_val = f"{_harvest_kg_val:,.2f} KG" if pd.notna(_harvest_kg_val) else "-"
            elif _status_box == "Soon to be":
                _expect_label = "Expecting Harvest"
                _expect_val = "-"
            else:
                _expect_label = "Expecting Harvest"
                _expect_kg = pd.to_numeric(_prow.get("Expect Harvest (KG)", ""), errors="coerce")
                _expect_val = f"{_expect_kg:,.2f} KG" if pd.notna(_expect_kg) else "-"

            _expect_html = (
                "<div style='font-size:0.85rem;color:#333;text-align:center;width:100%;margin-top:4px;"
                "border-top:1px dashed #bbb;padding-top:3px;'>"
                f"<b>{_expect_label}:</b> {_escape_html_pond(_expect_val)}</div>"
            )

            # Survival Rate line — Survival QTY as a percentage of this
            # pond's Density (Survival QTY / Density * 100), placed right
            # after the Expecting Harvest / Harvest Weight line above.
            # Blank/zero/non-numeric Density or Survival QTY shows "-"
            # instead of a divide-by-zero or bogus value.
            _density_for_survival = pd.to_numeric(_prow.get("Density", ""), errors="coerce")
            _survival_qty_val = pd.to_numeric(_prow.get("Survival QTY", ""), errors="coerce")
            if pd.notna(_density_for_survival) and _density_for_survival > 0 and pd.notna(_survival_qty_val):
                _survival_rate_str = f"{(_survival_qty_val / _density_for_survival) * 100:,.2f}%"
            else:
                _survival_rate_str = "-"
            _survival_rate_html = (
                "<div style='font-size:0.85rem;color:#333;text-align:center;width:100%;margin-top:2px;'>"
                f"<b>Survival Rate:</b> {_escape_html_pond(_survival_rate_str)}</div>"
            )

            _species_label = _species_letter(_prow)
            _species_html = (
                f"<div style='font-size:0.75rem;font-weight:bold;color:#444;margin-top:2px;'>{_species_label}</div>"
                if _species_label else ""
            )

            _pond_boxes_html += (
                "<div style='display:flex;flex-direction:column;align-items:center;margin:6px;'>"
                f"{_notes_html}"
                f"<div style='position:relative;width:210px;min-height:175px;border:2px solid #333;"
                "border-radius:6px;display:flex;flex-direction:column;align-items:center;"
                f"justify-content:flex-start;padding:8px 0;background:{_box_color};'>"
                f"{_wq_special_icon_html}"
                f"<div style='font-size:0.8rem;color:#555;'>Pond {_pond_no}</div>"
                f"{_box_middle_html}"
                f"{_expect_html}"
                f"{_survival_rate_html}"
                f"{_extra_details_html}"
                f"{_issues_html}"
                "</div>"
                f"{_species_html}"
                f"{_wq_special_text_html}"
                "</div>"
            )

        st.markdown(
            "<div style='display:flex;gap:18px;justify-content:center;margin-bottom:8px;font-size:0.85rem;'>"
            "<div><span style='display:inline-block;width:14px;height:14px;background:#eaf4ff;"
            "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Running</div>"
            "<div><span style='display:inline-block;width:14px;height:14px;background:#fff3cd;"
            "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Partial H</div>"
            "<div><span style='display:inline-block;width:14px;height:14px;background:#d4edda;"
            "border:1px solid #333;border-radius:3px;vertical-align:middle;margin-right:6px;'></span>Full H</div>"
            "</div>",
            unsafe_allow_html=True,
        )

        st.markdown(
            f"<div style='display:flex;flex-wrap:wrap;justify-content:center;'>{_pond_boxes_html}</div>",
            unsafe_allow_html=True,
        )

        # =====================================================================
        # POND TIMELINE — one vertical line per pond (placed right after the
        # Pond Layout above, same Customer + Farm). Each line shows:
        #   * Started Date (latest record's Date minus DOC — same "Started on"
        #     date the Pond Layout cards use)
        #   * every Harvest event saved for that pond (both harvest slots of every
        #     saved record, de-duplicated): Harvest Type + Date, with its Quantity
        #     (KG) and ABW. A combined multi-pond figure like "2000 (2)" shows the
        #     pond's per-pond share, same parser as the Pond Layout's Total KG.
        #   * the end of the line: a green "Full H" circle for a Full Harvested
        #     pond, otherwise a blue circle with the pond's DOC Today.
        # Positions are proportional to the dates. View-only — nothing is written.
        # Reuses _species_letter / _parse_pond_harvest_kg from the Pond Layout
        # block above.
        #
        # This timeline reads its OWN copy of the farm's rows that INCLUDES
        # records flagged Deleted = Yes (load_data(include_deleted=True)), so
        # deleted records no longer disappear from the timeline.
        # =====================================================================
        st.markdown("---")
        st.markdown(f"#### 🗓️ Pond Timeline — {farm}")

        def _ph_esc(v):
            return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

        def _ph_ts(v):
            _s = str(v).strip()
            if not _s or _s.lower() == "nan":
                return pd.NaT
            _t = pd.to_datetime(_s, errors="coerce")
            return _t.normalize() if pd.notna(_t) else pd.NaT

        _ph_today = pd.Timestamp(date.today())

        # Timeline-only source: includes rows flagged Deleted = Yes so their
        # harvest events / start dates stay on the timeline.
        _ph_all = load_data(include_deleted=True)
        _ph_all = _ph_all[
            (_ph_all["Customer"] == customer) & (_ph_all["Farm Name with Code"] == farm)
        ].copy()
        if len(_ph_all) > 0:
            _ph_all["DOC Today"] = _ph_all.apply(_compute_doc_today, axis=1)
        else:
            _ph_all["DOC Today"] = ""
        _ph_latest = (
            _ph_all.assign(_PondSortDate=pd.to_datetime(_ph_all["Date"], errors="coerce"))
            .dropna(subset=["_PondSortDate"])
            .sort_values("_PondSortDate")
            .groupby("Pond Number", as_index=False)
            .last()
            .sort_values("Pond Number")
        )
        _ph_partial_hist = {
            _pn: _has_partial_current_season(_g) for _pn, _g in _ph_all.groupby("Pond Number")
        }

        def _ph_pond_status(prow):
            _h = (str(prow.get("Harvest Type 2", "")).strip()
                  or str(prow.get("Harvest Type", "")).strip()).lower()
            if "full" in _h:
                return "Full H"
            elif "partial" in _h or _ph_partial_hist.get(prow.get("Pond Number", ""), False):
                return "Partial H"
            elif str(prow.get("Cycle Type", "")).strip() == "Soon to be":
                return "Soon to be"
            return "Running"

        _ph_ponds = []
        for _, _ph_pr in _ph_latest.iterrows():
            _ph_no = _ph_pr.get("Pond Number", "")
            _ph_status = _ph_pond_status(_ph_pr)
            _ph_rows = _ph_all[_ph_all["Pond Number"] == _ph_no]

            # Started Date = latest record Date - DOC (not for "Soon to be" ponds)
            _ph_start = pd.NaT
            if _ph_status != "Soon to be":
                try:
                    _ph_doc = int(float(_ph_pr.get("DOC")))
                except (TypeError, ValueError):
                    _ph_doc = None
                _ph_row_date = _ph_ts(_ph_pr.get("Date", ""))
                if _ph_doc is not None and pd.notna(_ph_row_date):
                    _ph_start = _ph_row_date - pd.Timedelta(days=_ph_doc)

            # Harvest events — both slots of every saved record, de-duplicated.
            _ph_events, _ph_seen = [], set()
            for _, _ph_rw in _ph_rows.iterrows():
                for _ph_sfx in ("", " 2"):
                    _ph_type = str(_ph_rw.get(f"Harvest Type{_ph_sfx}", "")).strip()
                    _ph_hd = str(_ph_rw.get(f"Harvest Date{_ph_sfx}", "")).strip()
                    if not _ph_type and not _ph_hd:
                        continue
                    _ph_kg_raw = str(_ph_rw.get(f"Harvest KG{_ph_sfx}", "")).strip()
                    _ph_abw = str(_ph_rw.get(f"Harvest ABW{_ph_sfx}", "")).strip()
                    _ph_dt = _ph_ts(_ph_hd)
                    if pd.isna(_ph_dt):
                        _ph_dt = _ph_ts(_ph_rw.get("Date", ""))
                    if pd.isna(_ph_dt):
                        continue
                    _ph_key = (_ph_dt, _ph_type.lower(), _ph_kg_raw, _ph_abw)
                    if _ph_key in _ph_seen:
                        continue
                    _ph_seen.add(_ph_key)
                    _ph_kg = _parse_pond_harvest_kg(_ph_kg_raw)
                    _ph_events.append({
                        "date": _ph_dt,
                        "type": _ph_type or "Harvest",
                        "full": "full" in _ph_type.lower(),
                        "kg": _ph_kg,
                        "abw": _ph_abw,
                    })
            _ph_events.sort(key=lambda e: e["date"])

            # End of the pond's line: Full H date for a Full H pond, else today.
            _ph_end = _ph_today
            if _ph_status == "Full H":
                _ph_full_dates = [e["date"] for e in _ph_events if e["full"]]
                _ph_end = max(_ph_full_dates) if _ph_full_dates else _ph_ts(_ph_pr.get("Date", ""))
                if pd.isna(_ph_end):
                    _ph_end = _ph_today
            if pd.notna(_ph_start) and _ph_end < _ph_start:
                _ph_end = _ph_start

            _ph_dens = pd.to_numeric(_ph_pr.get("Density", ""), errors="coerce")
            _ph_ponds.append({
                "name": str(_ph_no), "status": _ph_status, "start": _ph_start, "end": _ph_end,
                "events": _ph_events, "letter": _species_letter(_ph_pr), "density": _ph_dens,
                "doc_today": str(_ph_pr.get("DOC Today", "")).strip() or "-",
                "total_kg": sum(e["kg"] for e in _ph_events if pd.notna(e["kg"])),
            })

        _ph_started = [p for p in _ph_ponds if pd.notna(p["start"])]
        if not _ph_started:
            st.info("No started ponds (valid DOC + Date) found for this farm yet, so the Pond Timeline can't be drawn.")
        else:
            _ph_all_days = [p["start"] for p in _ph_started] + [e["date"] for p in _ph_ponds for e in p["events"]]
            _ph_tmin = min(_ph_all_days)
            _ph_tmax = max([_ph_today] + [p["end"] for p in _ph_started] + [e["date"] for p in _ph_ponds for e in p["events"]])
            _PH_PPD, _PH_Y0 = 7, 90              # pixels per day, top offset
            _PH_AX, _PH_X0, _PH_DX = 105, 170, 240
            _ph_y = lambda d: _PH_Y0 + (d - _ph_tmin).days * _PH_PPD

            _ph_svg = []
            def _ph_text(x, y, txt, anchor="start", weight="normal", size=12, fill="#222"):
                _ph_svg.append(
                    f"<text x='{x}' y='{y}' text-anchor='{anchor}' font-weight='{weight}' font-size='{size}' "
                    f"fill='{fill}'>{_ph_esc(txt)}</text>"
                )

            _ph_width = _PH_X0 + _PH_DX * len(_ph_ponds) + 30
            _ph_bottom = _ph_y(_ph_tmax) + 90

            # light date grid on the left (every 10 days from the first start)
            _ph_g = _ph_tmin
            while _ph_g <= _ph_tmax:
                _ph_gy = _ph_y(_ph_g)
                _ph_svg.append(f"<line x1='{_PH_AX}' y1='{_ph_gy}' x2='{_ph_width - 20}' y2='{_ph_gy}' stroke='#eee'/>")
                _ph_text(_PH_AX - 6, _ph_gy + 4, _ph_g.strftime("%Y-%m-%d"), "end", "normal", 10, "#888")
                _ph_g += pd.Timedelta(days=10)
            _ph_ty = _ph_y(_ph_today)
            _ph_svg.append(
                f"<line x1='{_PH_AX}' y1='{_ph_ty}' x2='{_ph_width - 20}' y2='{_ph_ty}' stroke='#c33' stroke-dasharray='4 4'/>"
            )
            _ph_text(_PH_AX - 6, _ph_ty - 4, "Today", "end", "bold", 10, "#c33")
            _ph_max_bottom = 0   # lowest y used by any pushed-down label (keeps the SVG tall enough)

            for _i, _p in enumerate(_ph_ponds):
                _px = _PH_X0 + _i * _PH_DX
                _ph_text(_px, 34, f"Pond {_p['name']}" + (f" - {_p['letter']}" if _p["letter"] else ""),
                         "middle", "bold", 14)
                _ph_text(_px, 52, "Stocking Density: " + (f"{_p['density']:,.0f}" if pd.notna(_p["density"]) else "-"),
                         "middle", "normal", 11)
                _ph_text(_px, 68, f"Total Harvested: {_p['total_kg']:,.2f} KG" if _p["events"] else "Total Harvested: -",
                         "middle", "bold", 11, "#1b6b3a")
                if pd.isna(_p["start"]):
                    _ph_text(_px, _PH_Y0, "Soon to be" if _p["status"] == "Soon to be" else "No start date",
                             "middle", "bold", 12, "#777")
                    continue

                _is_full = _p["status"] == "Full H"
                _line_col = "#2e9e57" if _is_full else "#222"
                _y1, _y2 = _ph_y(_p["start"]), _ph_y(_p["end"])
                _ph_svg.append(f"<line x1='{_px}' y1='{_y1}' x2='{_px}' y2='{_y2}' stroke='{_line_col}' stroke-width='1.5'/>")

                # labels (Started Date + every harvest event), pushed down when they would overlap
                _ph_items = [("start", _p["start"], None)] + [("ev", e["date"], e) for e in _p["events"]]
                _ph_items.sort(key=lambda it: (it[1], 0 if it[0] == "start" else 1))
                _ph_prev_bottom = -999
                for _kind, _d, _e in _ph_items:
                    _ty = _ph_y(_d)
                    _ly = max(_ty, _ph_prev_bottom + 4)
                    _ph_prev_bottom = _ly + 28
                    _ph_max_bottom = max(_ph_max_bottom, _ly + 28)
                    _ph_svg.append(f"<line x1='{_px - 8}' y1='{_ty}' x2='{_px + 8}' y2='{_ty}' stroke='{_line_col}'/>")
                    if _ly != _ty:
                        _ph_svg.append(f"<line x1='{_px + 8}' y1='{_ty}' x2='{_px + 18}' y2='{_ly - 4}' stroke='#aaa'/>")
                    if _kind == "start":
                        _ph_text(_px + 22, _ly, "Started Date", "start", "bold", 11)
                        _ph_text(_px + 22, _ly + 13, _d.strftime("%Y-%m-%d"), "start", "normal", 11)
                    else:
                        _col = "#1b6b3a" if _e["full"] else "#b8860b"
                        _ph_text(_px + 22, _ly, f"{_e['type']} - {_d.strftime('%Y-%m-%d')}", "start", "bold", 11, _col)
                        _kg_txt = f"{_e['kg']:,.2f} KG" if pd.notna(_e["kg"]) else "- KG"
                        _ph_text(_px + 22, _ly + 13, f"{_kg_txt} | ABW {_e['abw'] or '-'}", "start", "normal", 11)

                # end of the line: Full H or DOC Today
                if _is_full:
                    _ph_svg.append(f"<circle cx='{_px}' cy='{_y2}' r='16' fill='#2e9e57' stroke='#1b6b3a'/>")
                    _ph_text(_px, _y2 + 4, "Full H", "middle", "bold", 10, "#ffffff")
                else:
                    _ph_svg.append(f"<circle cx='{_px}' cy='{_y2}' r='16' fill='#4472c4' stroke='#1f3864'/>")
                    _ph_text(_px, _y2 + 4, _p["doc_today"], "middle", "bold", 12, "#ffd966")
                    _ph_text(_px, _y2 + 32, "DOC Today", "middle", "normal", 11)

            _ph_height = int(max(_ph_bottom, _ph_max_bottom + 50) + 20)
            _ph_title = _ph_esc(f"{customer} — {farm} — Pond Timeline (printed {_ph_today.strftime('%Y-%m-%d')})")
            components.html(
                "<style>"
                "body{margin:0;font-family:sans-serif;}"
                ".ph-btn{background:#4472c4;color:#fff;border:none;border-radius:6px;padding:6px 14px;"
                "font-size:14px;cursor:pointer;margin:0 0 8px 0;}"
                ".ph-btn:hover{background:#365ea5;}"
                ".ph-title{font-weight:bold;font-size:14px;margin:0 0 6px 0;text-align:center;}"
                "@page{size:landscape;margin:10mm;}"
                "@media print{.ph-btn{display:none;}"
                "html,body{-webkit-print-color-adjust:exact;print-color-adjust:exact;}"
                ".ph-card{overflow:visible !important;}"
                ".ph-card svg{width:100% !important;height:auto !important;}}"
                "</style>"
                "<button class='ph-btn' onclick='window.print()'>🖨️ Print</button>"
                "<div class='ph-card' style='background:#fff;color:#222;border-radius:8px;padding:8px;overflow-x:auto;'>"
                f"<div class='ph-title'>{_ph_title}</div>"
                f"<svg viewBox='0 0 {_ph_width} {_ph_height}' width='{_ph_width}' height='{_ph_height}' "
                f"style='display:block;margin:0 auto;' "
                f"xmlns='http://www.w3.org/2000/svg' font-family='sans-serif'>{''.join(_ph_svg)}</svg></div>",
                height=_ph_height + 90,
                scrolling=True,
            )
            st.caption(
                "Positions are proportional to the dates. Each pond line runs from its Started Date (latest record "
                "Date − DOC) to today, or to its Full H date. Harvest events show Harvest Type, date, quantity and "
                "ABW; a combined multi-pond harvest like \"2000 (2)\" shows this pond's share. Full H ponds turn "
                "green and end in \"Full H\"; all other ponds end in a circle showing DOC Today."
            )
            _ph_farm_total_kg = sum(p["total_kg"] for p in _ph_ponds)
            st.markdown(f"**🌾 Total Harvested Quantity — {farm}: {_ph_farm_total_kg:,.2f} KG** "
                        "(sum of every harvest event shown in the timeline above)")
else:
    st.info(f"No saved records yet for {farm}.")

# =========================================================================
# SALES DETAILS — read-only from the Google Sheet's perspective (nothing
# here ever writes back to the Sales Details spreadsheet), filtered to the
# Customer Code belonging to the Customer + Farm selected above. Shown as
# individual sales line items with a per-row "Delete" checkbox — checking
# it just hides that row from THIS view (and from the totals below) for
# the current session; it never touches the Google Sheet, so a refresh or
# a new session brings the row right back.
# =========================================================================
st.markdown("---")
st.markdown(f"#### 🧾 Sales Details — {farm}")

try:
    df_sales = load_sales_data()
except Exception as e:
    df_sales = None
    st.error(f"❌ Could not connect to the Sales Details Google Sheet. Check sharing settings.\n\n{e}")

if df_sales is not None:
    if not selected_customer_code:
        st.info(
            "No Customer Code found for this farm in 'Customer List.xlsx', so Sales Details "
            "can't be filtered. Add a 'Customer Code' column to the customer list to enable this."
        )
    elif len(df_sales) == 0:
        st.info("No sales records found in the Sales Details sheet.")
    else:
        df_sales_farm = df_sales[
            df_sales["Customer Code"].astype(str).str.strip().str.lower()
            == selected_customer_code.strip().lower()
        ].copy()

        if len(df_sales_farm) == 0:
            st.info(f"No sales records found for Customer Code '{selected_customer_code}'.")
        else:
            df_sales_farm["Quantity"] = pd.to_numeric(df_sales_farm["Quantity"], errors="coerce").fillna(0)
            df_sales_farm["Sales Amt"] = pd.to_numeric(df_sales_farm["Sales Amt"], errors="coerce").fillna(0)
            df_sales_farm["Settle"] = df_sales_farm["Settle"].astype(str)

            # Same pivot as before: one row per Date, one column per Item
            # Description, cell value = summed Quantity for that date/item.
            pivot_sales = df_sales_farm.pivot_table(
                index="Date",
                columns="Item Description",
                values="Quantity",
                aggfunc="sum",
                fill_value=0,
            )
            pivot_sales = pivot_sales.sort_index()
            pivot_sales.index.name = "Date"

            # pivot_table sorts its columns alphabetically, which puts
            # "NANAMI 3L" before "NANAMI 3M" before "NANAMI 3S" (and
            # "EGO - 03L" before "EGO - 03M" before "EGO - 03S") since "L"
            # < "M" < "S". Re-order just these two size groups into their
            # correct size sequence (3S, 3M, 3L) — every other column
            # (including where these two groups sit relative to the rest
            # of the item columns) is left exactly as pivot_table produced it.
            _cols_list = list(pivot_sales.columns)
            for _size_group in (["NANAMI 3S", "NANAMI 3M", "NANAMI 3L"],
                                 ["EGO - 03S", "EGO - 03M", "EGO - 03L"]):
                _present = [c for c in _size_group if c in _cols_list]
                if len(_present) > 1:
                    _positions = sorted(_cols_list.index(c) for c in _present)
                    for _pos, _col in zip(_positions, _present):
                        _cols_list[_pos] = _col
            pivot_sales = pivot_sales[_cols_list]

            # Dates already marked Settle = 'Yes' in the Sheet are treated
            # as permanently removed — they're excluded before the table
            # is even built, so a refresh doesn't bring them back.
            _settled_by_date = (
                df_sales_farm.groupby("Date")["Settle"]
                .apply(lambda s: s.str.strip().str.lower().eq("yes").all())
            )

            pivot_display = pivot_sales.reset_index()
            pivot_display = pivot_display[
                ~pivot_display["Date"].map(_settled_by_date).fillna(False)
            ].reset_index(drop=True)
            sales_editor_key = f"sales_delete_editor_{selected_customer_code}"

            st.caption(
                "🗑️ Select a row's checkbox (left edge) then click the recycle-bin icon "
                "above the table to remove that date — this writes 'Yes' to the Settle "
                "column in the Google Sheet, so it stays removed after a refresh."
            )
            edited_pivot = st.data_editor(
                pivot_display,
                use_container_width=True,
                hide_index=True,
                key=sales_editor_key,
                num_rows="dynamic",
                disabled=list(pivot_display.columns),
            )

            # A date missing from edited_pivot was just removed via the
            # recycle bin — mark every one of that date's line items as
            # Settle = 'Yes' in the Sheet so the removal persists.
            removed_dates = set(pivot_display["Date"]) - set(edited_pivot["Date"].dropna())
            if removed_dates:
                sales_ws = get_sales_worksheet()
                settle_col_idx = get_or_create_column(sales_ws, "Settle")
                for _removed_date in removed_dates:
                    _rows_for_date = df_sales_farm[df_sales_farm["Date"] == _removed_date]
                    for _, _r in _rows_for_date.iterrows():
                        _current_settle = str(_r.get("Settle", "")).strip().lower()
                        if _current_settle != "yes":
                            sales_ws.update_cell(int(_r["_RowNumber"]), settle_col_idx, "Yes")
                st.rerun()

            # Last Feed Order — the most recent date on which any FEED
            # item ("Item No." starting with "FEED") was purchased for this
            # farm, plus the total Quantity per item bought on that date
            # (same logic as the Marketing Manager view). Uses
            # df_sales_farm (not yet filtered to visible/kept dates).
            _last_feed_mask = (
                df_sales_farm["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")
            )
            df_last_feed = df_sales_farm[_last_feed_mask]
            if len(df_last_feed) > 0:
                _last_feed_date = df_last_feed["Date"].max()
                _last_feed_items = (
                    df_last_feed[df_last_feed["Date"] == _last_feed_date]
                    .groupby("Item Description")["Quantity"]
                    .sum()
                )
                _last_feed_order_str = ", ".join(
                    f"{_item} - {_qty:,.0f}" for _item, _qty in _last_feed_items.items()
                )
                st.markdown(
                    f"**Last Feed Order: {_last_feed_order_str}  |  Last Feed Purchased Date: {_last_feed_date}**"
                )
            else:
                st.markdown("**Last Feed Order: -  |  Last Feed Purchased Date: -**")

            kept_dates = edited_pivot["Date"].dropna()
            _num_hidden = len(pivot_display) - len(kept_dates)

            df_sales_farm_visible = df_sales_farm[df_sales_farm["Date"].isin(kept_dates)]

            _caption = (
                f"{len(df_sales_farm_visible)} sales line item(s) across "
                f"{len(kept_dates)} date(s) for Customer Code '{selected_customer_code}'."
            )
            if _num_hidden:
                _caption += f" ({_num_hidden} row(s) hidden in this view.)"
            st.caption(_caption)

            # Total Quantity / Total Sales Amt reflect FEED items only —
            # rows whose "Item No." starts with "FEED" (same prefix check
            # used by the Running List's feed-purchase rollup below), so
            # non-feed line items no longer inflate these two totals.
            _sales_totals_feed_mask = (
                df_sales_farm_visible["Item No."].astype(str).str.strip().str.upper().str.startswith("FEED")
            )
            df_sales_farm_visible_feed_only = df_sales_farm_visible[_sales_totals_feed_mask]

            total_qty = df_sales_farm_visible_feed_only["Quantity"].sum() if len(df_sales_farm_visible_feed_only) else 0
            total_amt = df_sales_farm_visible_feed_only["Sales Amt"].sum() if len(df_sales_farm_visible_feed_only) else 0
            st.markdown(
                f"**Total Feed Quantity: {total_qty:,.0f}  |  Total Feed Sales Amt: {total_amt:,.2f}**"
            )

            # =================================================================
            # FEED ORDER STATUS — two rows of rectangles, one per feed size,
            # in a fixed order: NANAMI FEED sizes, then EGO FEED sizes. Each
            # box shows that size's total purchased Quantity in the middle
            # and its latest purchase Date below. Boxes are colored one way
            # if any quantity has been purchased, another if not yet.
            #
            # NANAMI_LIMIT_FACTORS / EGO_LIMIT_FACTORS hold the "Do not
            # exceed" formula for each brand's sizes. Each size's limit =
            # factor * that farm's Total Density for the species the brand
            # is fed to — NANAMI uses Vannamei Ponds Total Density, EGO
            # uses Monodon Ponds Total Density. These feed-limit densities
            # come from total_density_for_feed_limit_by_species (computed in
            # "All Saved Records" above), which INCLUDES ponds at Full
            # Harvest, unlike the displayed "🧮 ... Ponds Total Density"
            # lines.
            # =================================================================
            NANAMI_FEED_ORDER = [
                "NANAMI 1", "NANAMI 1S", "NANAMI 2S", "NANAMI 3S",
                "NANAMI 3M", "NANAMI 3L", "NANAMI 4",
            ]
            EGO_FEED_ORDER = [
                "EGO - 01", "EGO - 01S", "EGO - 02S", "EGO - 03S",
                "EGO - 03M", "EGO - 03L", "EGO - 04L",
            ]
            NANAMI_LIMIT_FACTORS = {
                "NANAMI 1": 50 / 100000,
                "NANAMI 1S": 150 / 100000,
                "NANAMI 2S": 150 / 100000,
                "NANAMI 3S": 150 / 100000,
                "NANAMI 3M": 750 / 100000,
                "NANAMI 3L": 1000 / 100000
            }
            EGO_LIMIT_FACTORS = {
                "EGO - 01": 50 / 100000,
                "EGO - 01S": 150 / 100000,
                "EGO - 02S": 150 / 100000,
                "EGO - 03S": 200 / 100000,
                "EGO - 03M": 500 / 100000,
                "EGO - 03L": 750 / 100000, "EGO - 04L": 1000 / 100000
            }

            # The Vannamei / Monodon entries from
            # total_density_for_feed_limit_by_species (computed in the
            # "All Saved Records" section above, for this same Customer +
            # Farm, INCLUDING Full H ponds). Matched case-insensitively
            # since the exact text comes from whatever the Species Culture
            # column contains (e.g. "Vannamei", "L. vannamei", "Monodon",
            # etc.).
            _vannamei_total_density = 0.0
            _monodon_total_density = 0.0
            for _density_species_key, _density_species_val in total_density_for_feed_limit_by_species.items():
                _density_key_lower = str(_density_species_key).lower()
                if "vannamei" in _density_key_lower:
                    _vannamei_total_density = _density_species_val
                elif "monodon" in _density_key_lower:
                    _monodon_total_density = _density_species_val

            def _escape_html_feed(v):
                return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

            def _render_feed_row(title, size_labels, limit_factors=None, limit_density=0.0):
                _desc_upper = df_sales_farm_visible["Item Description"].astype(str).str.strip().str.upper()
                boxes_html = ""
                for _label in size_labels:
                    _subset = df_sales_farm_visible[_desc_upper == _label.upper()]
                    _qty = _subset["Quantity"].sum() if len(_subset) else 0
                    _latest_date = _subset["Date"].max() if len(_subset) else "-"
                    _has_qty = _qty > 0

                    # "Do not exceed" limit for this size, if it has one —
                    # factor * limit_density (Vannamei Ponds Total Density
                    # for NANAMI, Monodon Ponds Total Density for EGO).
                    _limit_val = None
                    if limit_factors and _label in limit_factors:
                        _limit_val = limit_factors[_label] * limit_density

                    if _limit_val is not None and _qty > _limit_val:
                        _box_color = "#ff4d4d"  # red — exceeded its "Do not exceed" limit
                    elif _has_qty:
                        _box_color = "#d4edda"  # green if purchased, gray if not yet
                    else:
                        _box_color = "#e2e2e2"

                    _qty_label = f"{_qty:,.0f}" if _has_qty else "-"

                    # Limit caption sits BELOW the box, outside its border —
                    # only shown for sizes that have a limit_factors entry.
                    _limit_caption_html = ""
                    if _limit_val is not None:
                        _limit_caption_html = (
                            "<div style='font-size:0.65rem;color:#555;text-align:center;"
                            f"margin-top:3px;max-width:120px;'>Do not exceed: {_limit_val:,.2f}</div>"
                        )

                    boxes_html += (
                        "<div style='display:flex;flex-direction:column;align-items:center;margin:5px;'>"
                        "<div style='width:120px;height:80px;border:2px solid #333;border-radius:6px;"
                        "display:flex;flex-direction:column;align-items:center;justify-content:center;"
                        f"background:{_box_color};'>"
                        f"<div style='font-size:0.7rem;color:#555;'>{_escape_html_feed(_label)}</div>"
                        f"<div style='font-size:1.2rem;font-weight:bold;color:#111;'>{_qty_label}</div>"
                        f"<div style='font-size:0.65rem;color:#777;'>{_escape_html_feed(_latest_date)}</div>"
                        "</div>"
                        f"{_limit_caption_html}"
                        "</div>"
                    )
                st.markdown(f"**{title}**")
                st.markdown(
                    f"<div style='display:flex;flex-wrap:wrap;justify-content:center;'>{boxes_html}</div>",
                    unsafe_allow_html=True,
                )

            st.markdown("---")
            _render_feed_row("🐟 NANAMI FEED", NANAMI_FEED_ORDER, limit_factors=NANAMI_LIMIT_FACTORS,
                              limit_density=_vannamei_total_density)
            st.markdown("")
            _render_feed_row("🐟 EGO FEED", EGO_FEED_ORDER, limit_factors=EGO_LIMIT_FACTORS,
                              limit_density=_monodon_total_density)

# =========================================================================
# FARM OVERVIEW REPORT (A5, PRINTABLE) — a one-page overview for the
# Customer + Farm selected at the top of this page, built the same way as
# the Vehicle Parts app's printable Issue Slip (self-contained HTML with
# its own Print button, plus a download button for the standalone file).
#
# Left side: "Pond Layout" — one card per pond (that pond's most recent
# saved record), showing Pond Number, Species letter, the big DOC Today
# number, "Started on" date, Stocking Density, L.V.D (Last Visited Date =
# that pond's own saved "Date"), Feed/Day, ABW, and Expected Harvest (KG)
# — followed by the farm's Total Expect Harvest (KG).
#
# Right side: "Sales Layout" — the same NANAMI/EGO feed boxes (with their
# "Do not exceed" limits) shown in the Sales Details section above, plus
# the farm's Last Feed Purchase Date and the item(s)/quantities bought on
# that date.
#
# Fully self-contained (own copies of the pond-status / feed-limit lookups
# used elsewhere in this file) so it works on its own even if the sections
# above found nothing to show for this farm. Entirely read-only — it never
# writes to either Google Sheet.
# =========================================================================
st.markdown("---")
st.markdown(f"#### 🖨️ Farm Overview Report — {farm}")
st.caption(
    "A printable A5 summary for this Customer + Farm — pond layout on one side, "
    "sales details and feed limits on the other."
)

_REPORT_NANAMI_FEED_ORDER = [
    "NANAMI 1", "NANAMI 1S", "NANAMI 2S", "NANAMI 3S", "NANAMI 3M", "NANAMI 3L", "NANAMI 4",
]
_REPORT_EGO_FEED_ORDER = [
    "EGO - 01", "EGO - 01S", "EGO - 02S", "EGO - 03S", "EGO - 03M", "EGO - 03L", "EGO - 04L",
]
_REPORT_NANAMI_LIMIT_FACTORS = {
    "NANAMI 1": 50 / 100000,
    "NANAMI 1S": 150 / 100000,
    "NANAMI 2S": 150 / 100000,
    "NANAMI 3S": 150 / 100000,
    "NANAMI 3M": 750 / 100000,
    "NANAMI 3L": 1000 / 100000,
}
_REPORT_EGO_LIMIT_FACTORS = {
    "EGO - 01": 50 / 100000,
    "EGO - 01S": 150 / 100000,
    "EGO - 02S": 150 / 100000,
    "EGO - 03S": 200 / 100000,
    "EGO - 03M": 500 / 100000,
    "EGO - 03L": 750 / 100000,
    "EGO - 04L": 1000 / 100000,
}
_REPORT_FEED_PREFIX = "FEED"


def _report_escape_html(v):
    return str(v).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _report_fmt_num(v, decimals=0):
    try:
        f = float(v)
    except (TypeError, ValueError):
        return "-"
    if pd.isna(f):
        return "-"
    return f"{f:,.{decimals}f}"


def _report_safe_filename(s):
    return "".join(c if c.isalnum() else "_" for c in str(s)).strip("_") or "farm"


def build_farm_overview_report_html(customer_name, farm_name, customer_code):
    """Builds the self-contained, printable A5-landscape HTML report for
    one Customer + Farm. Mirrors build_issue_slip_html()'s structure/style
    in the Vehicle Parts app, but with a two-column layout (Pond Layout +
    Total Expect Harvest on the left, Sales Layout + feed limits + last
    purchase details on the right)."""

    # ---- Pond Layout (latest saved record per pond) --------------------
    df_report = load_data()
    if len(df_report) > 0 and {"Customer", "Farm Name with Code"}.issubset(df_report.columns):
        df_report = df_report[
            (df_report["Customer"] == customer_name) & (df_report["Farm Name with Code"] == farm_name)
        ].copy()
    else:
        df_report = pd.DataFrame(columns=COLUMN_ORDER)

    pond_cards_html = ""
    total_expect_harvest_report = 0.0
    density_by_species_report = {}

    if len(df_report) > 0 and "Date" in df_report.columns:
        df_report["_ParsedDate"] = pd.to_datetime(df_report["Date"], errors="coerce")

        # Partial H counts only if it happened in the pond's CURRENT SEASON
        # (rows after its last Full H) — same rule as the Pond Layout section.
        _partial_hist_report = {
            _pn: _has_partial_current_season(_g)
            for _pn, _g in df_report.groupby("Pond Number")
        }

        _latest_report = (
            df_report.dropna(subset=["_ParsedDate"])
            .sort_values("_ParsedDate")
            .groupby("Pond Number", as_index=False)
            .last()
            .sort_values("Pond Number")
        )

        def _report_pond_status(prow):
            _h_type = (str(prow.get("Harvest Type 2", "")).strip()
                       or str(prow.get("Harvest Type", "")).strip()).lower()
            _has_partial = bool(_partial_hist_report.get(prow.get("Pond Number", ""), False))
            if "full" in _h_type:
                return "Full H"
            elif "partial" in _h_type or _has_partial:
                return "Partial H"
            elif str(prow.get("Cycle Type", "")).strip() == "Soon to be":
                return "Soon to be"
            else:
                return "Running"

        def _report_species_letter(prow):
            _s = str(prow.get("Species Culture", "")).strip().lower()
            if "vannamei" in _s:
                return "V"
            elif "monodon" in _s:
                return "M"
            return ""

        def _report_doc_today(prow):
            if str(prow.get("Cycle Type") or "").strip() == "Soon to be":
                return None
            _parsed = pd.to_datetime(prow.get("Date"), errors="coerce")
            if pd.isna(_parsed):
                return None
            try:
                _doc_num = int(float(prow.get("DOC")))
            except (TypeError, ValueError):
                return None
            _t2 = str(prow.get("Harvest Type 2", "")).strip().lower()
            _t1 = str(prow.get("Harvest Type", "")).strip().lower()
            _full_date_str = ""
            if "full" in _t2:
                _full_date_str = str(prow.get("Harvest Date 2", "")).strip()
            elif "full" in _t1:
                _full_date_str = str(prow.get("Harvest Date", "")).strip()
            if _full_date_str:
                _full_date = pd.to_datetime(_full_date_str, errors="coerce")
                if pd.notna(_full_date):
                    return _doc_num + (_full_date - _parsed).days
            return _doc_num + (pd.Timestamp(date.today()) - _parsed).days

        # Total Expect Harvest (every pond's latest estimate, same basis
        # as the "All Saved Records" section above) + Total Density split
        # by species (INCLUDING Full-Harvest ponds — this dict is used
        # only for the feed "Limit" values in the Sales Layout below).
        _harvest_vals_report = pd.to_numeric(
            _latest_report.get("Expect Harvest (KG)", pd.Series(dtype=float)), errors="coerce"
        ).dropna()
        if len(_harvest_vals_report) > 0:
            total_expect_harvest_report = float(_harvest_vals_report.sum())

        def _report_is_full_h(prow):
            _t = str(prow.get("Harvest Type 2", "")).strip() or str(prow.get("Harvest Type", "")).strip()
            return "full" in _t.lower()

        _density_pool_report = _latest_report.copy()
        _density_pool_report["Density"] = pd.to_numeric(_density_pool_report.get("Density", ""), errors="coerce")
        _density_pool_report = _density_pool_report.dropna(subset=["Density"])
        if len(_density_pool_report) > 0:
            _species_label_report = (
                _density_pool_report["Species Culture"].astype(str).str.strip().replace("", "Unspecified")
                if "Species Culture" in _density_pool_report.columns
                else pd.Series("Unspecified", index=_density_pool_report.index)
            )
            density_by_species_report = _density_pool_report.groupby(_species_label_report)["Density"].sum().to_dict()

        # ---- one printable card per pond, matching the sample layout ----
        for _, prow in _latest_report.iterrows():
            _status = _report_pond_status(prow)
            _pond_no = _report_escape_html(prow.get("Pond Number", ""))
            _species = _report_escape_html(_report_species_letter(prow))
            _lvd = _report_escape_html(str(prow.get("Date", "")).strip() or "-")
            _density_val = pd.to_numeric(prow.get("Density", ""), errors="coerce")
            _density_str = _report_fmt_num(_density_val) if pd.notna(_density_val) else "-"
            _feed_day = _report_escape_html(prow.get("Feed Per Day", "") or "-")
            _abw = _report_escape_html(prow.get("ABW", "") or "-")

            if _status == "Full H":
                _h_date = str(prow.get("Harvest Date 2", "")).strip() or str(prow.get("Harvest Date", "")).strip()
                _big_row_html = "<div class='pc-big pc-full'>FULL H</div>"
                _line2 = f"Harvest Date - {_report_escape_html(_h_date or '-')}"
                _t2 = str(prow.get("Harvest Type 2", "")).strip().lower()
                _kg2 = pd.to_numeric(prow.get("Harvest KG 2", ""), errors="coerce")
                _kg1 = pd.to_numeric(prow.get("Harvest KG", ""), errors="coerce")
                _harvest_kg_val = _kg2 if ("full" in _t2 and pd.notna(_kg2)) else _kg1
                _expect_label = "Harvest Weight"
                _expect_val = f"{_report_fmt_num(_harvest_kg_val)} KG" if pd.notna(_harvest_kg_val) else "-"
            elif _status == "Soon to be":
                _big_row_html = "<div class='pc-big pc-soon'>SOON TO BE</div>"
                _line2 = "Started on -"
                _expect_label = "Expecting Harvest"
                _expect_val = "-"
            else:
                _doc_val = _report_doc_today(prow)
                _doc_str = str(_doc_val) if _doc_val is not None else "-"
                _status_class = "pc-partial" if _status == "Partial H" else "pc-running"
                _big_row_html = f"<div class='pc-big {_status_class}'>{_report_escape_html(_doc_str)}</div>"
                try:
                    _started = (pd.Timestamp(date.today()) - pd.Timedelta(days=int(_doc_val))).strftime("%Y-%m-%d")
                except (TypeError, ValueError):
                    _started = "-"
                _line2 = f"Started on {_report_escape_html(_started)}"
                _expect_label = "Expecting Harvest"
                _expect_kg = pd.to_numeric(prow.get("Expect Harvest (KG)", ""), errors="coerce")
                _expect_val = f"{_report_fmt_num(_expect_kg)} KG" if pd.notna(_expect_kg) else "-"

            pond_cards_html += f"""
            <table class="pc">
              <tr><td colspan="2" class="pc-head">POND {_pond_no}</td></tr>
              <tr><td colspan="2" class="pc-species">{_species}</td></tr>
              <tr><td colspan="2">{_big_row_html}</td></tr>
              <tr><td colspan="2" class="pc-sub">{_line2}</td></tr>
              <tr><td colspan="2" class="pc-sub">Stocking Density - {_density_str}</td></tr>
              <tr><td colspan="2" class="pc-sub">L.V.D - {_lvd}</td></tr>
              <tr><td class="pc-halfhead">Feed/Day</td><td class="pc-halfhead">ABW</td></tr>
              <tr><td>{_feed_day}</td><td>{_abw}</td></tr>
              <tr><td colspan="2" class="pc-halfhead">{_expect_label}</td></tr>
              <tr><td colspan="2" class="pc-expect">{_expect_val}</td></tr>
            </table>
            """

    # ---- Sales Layout (feed boxes + last purchase), same basis as the
    # Sales Details section above, rebuilt self-contained here ----------
    try:
        df_sales_report = load_sales_data()
    except Exception:
        df_sales_report = None

    feed_boxes_html = ""
    last_feed_date_str = "-"
    last_order_str = "-"

    if df_sales_report is not None and len(df_sales_report) > 0 and customer_code:
        df_sales_report = df_sales_report.copy()
        df_sales_report["Quantity"] = pd.to_numeric(df_sales_report["Quantity"], errors="coerce").fillna(0)
        df_sales_report["Settle"] = df_sales_report["Settle"].astype(str)
        df_sales_farm_report = df_sales_report[
            (df_sales_report["Customer Code"].astype(str).str.strip().str.lower() == customer_code.strip().lower())
            & (~df_sales_report["Settle"].str.strip().str.lower().eq("yes"))
        ].copy()

        _vannamei_density_report = 0.0
        _monodon_density_report = 0.0
        for _k, _v in density_by_species_report.items():
            _kl = str(_k).lower()
            if "vannamei" in _kl:
                _vannamei_density_report = _v
            elif "monodon" in _kl:
                _monodon_density_report = _v

        def _report_feed_box_cells(size_labels, limit_factors, limit_density):
            _cells_html = ""
            _desc_upper = df_sales_farm_report["Item Description"].astype(str).str.strip().str.upper()
            for _label in size_labels:
                _subset = df_sales_farm_report[_desc_upper == _label.upper()]
                _qty = _subset["Quantity"].sum() if len(_subset) else 0
                _limit_val = limit_factors.get(_label)
                _limit_val = _limit_val * limit_density if _limit_val is not None else None

                if _limit_val is not None and _qty > _limit_val:
                    _cls = "fb-over"
                elif _qty > 0:
                    _cls = "fb-ok"
                else:
                    _cls = "fb-empty"

                _limit_html = (
                    f"<div class='fb-limit'>Limit: {_report_fmt_num(_limit_val, 2)}</div>"
                    if _limit_val is not None else ""
                )
                _qty_label = _report_fmt_num(_qty) if _qty > 0 else "-"
                _cells_html += (
                    f"<td class='{_cls}'><div class='fb-label'>{_report_escape_html(_label)}</div>"
                    f"<div class='fb-qty'>{_qty_label}</div>{_limit_html}</td>"
                )
            return _cells_html

        feed_boxes_html += (
            "<div class='fb-title'>NANAMI FEED</div><table class='fb-table'><tr>"
            + _report_feed_box_cells(_REPORT_NANAMI_FEED_ORDER, _REPORT_NANAMI_LIMIT_FACTORS, _vannamei_density_report)
            + "</tr></table>"
        )
        feed_boxes_html += (
            "<div class='fb-title'>EGO FEED</div><table class='fb-table'><tr>"
            + _report_feed_box_cells(_REPORT_EGO_FEED_ORDER, _REPORT_EGO_LIMIT_FACTORS, _monodon_density_report)
            + "</tr></table>"
        )

        _feed_mask_report = (
            df_sales_farm_report["Item No."].astype(str).str.strip().str.upper().str.startswith(_REPORT_FEED_PREFIX)
            & (df_sales_farm_report["Quantity"] > 0)
        )
        _feed_only_report = df_sales_farm_report[_feed_mask_report].copy()
        _feed_only_report["_ParsedDate"] = pd.to_datetime(_feed_only_report["Date"], errors="coerce")
        if _feed_only_report["_ParsedDate"].notna().any():
            _last_date_report = _feed_only_report["_ParsedDate"].max()
            last_feed_date_str = _last_date_report.strftime("%Y-%m-%d")
            _same_day_report = _feed_only_report[_feed_only_report["_ParsedDate"] == _last_date_report]
            _order_parts_report = [
                f"{_report_escape_html(d)} ({q:g})"
                for d, q in zip(_same_day_report["Item Description"], _same_day_report["Quantity"])
            ]
            last_order_str = ", ".join(_order_parts_report) if _order_parts_report else "-"

    today_str = date.today().strftime("%Y-%m-%d")

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>Farm Overview - {_report_escape_html(farm_name)}</title>
<style>
  @page {{ size: A5 landscape; margin: 8mm; }}
  body {{ font-family: Arial, Helvetica, sans-serif; font-size: 12px; color:#000; margin:0; padding:10px; background:#fff; }}
  h1 {{ font-size:18px; text-align:center; margin:0 0 4px 0; letter-spacing:.3px; }}
  .meta {{ text-align:center; font-size:13px; margin-bottom:10px; }}
  .report-page {{ page-break-after: always; }}
  .report-page:last-child {{ page-break-after: auto; }}
  .section-title {{ font-size:13px; font-weight:bold; margin:6px 0 8px 0; border-bottom:1px solid #333; padding-bottom:2px; }}
  .pond-wrap {{ display:flex; flex-wrap:wrap; gap:8px; }}
  table.pc {{ border-collapse:collapse; width:120px; }}
  table.pc td {{ border:1px solid #333; text-align:center; padding:3px 2px; font-size:10px; }}
  .pc-head {{ font-weight:bold; background:#eee; }}
  .pc-species {{ font-weight:bold; }}
  .pc-big {{ font-size:22px; font-weight:bold; padding:6px 0 !important; }}
  .pc-running {{ color:#c00; }}
  .pc-partial {{ color:#b8860b; }}
  .pc-full {{ color:#1a7a1a; font-size:15px; }}
  .pc-soon {{ color:#555; font-size:12px; }}
  .pc-sub {{ font-size:9px; color:#333; }}
  .pc-halfhead {{ font-weight:bold; background:#f5f5f5; font-size:9px; }}
  .pc-expect {{ font-weight:bold; }}
  .totals {{ margin-top:10px; font-size:12px; font-weight:bold; }}
  table.fb-table {{ border-collapse:collapse; width:100%; margin-bottom:8px; table-layout:fixed; }}
  table.fb-table td {{ border:1px solid #333; text-align:center; padding:4px 2px; font-size:9px; vertical-align:top; }}
  .fb-title {{ font-weight:bold; font-size:11px; margin-top:6px; }}
  .fb-label {{ font-weight:bold; }}
  .fb-qty {{ font-size:13px; font-weight:bold; margin:2px 0; }}
  .fb-limit {{ font-size:8px; color:#333; }}
  .fb-ok {{ background:#d4edda; }}
  .fb-over {{ background:#ff4d4d; color:#fff; }}
  .fb-empty {{ background:#eee; }}
  .feed-info {{ margin-top:10px; font-size:11px; }}
  .feed-info div {{ margin-bottom:4px; }}
  .print-btn {{ margin:8px 0; text-align:center; }}
  .print-btn button {{ font-size:12px; padding:5px 12px; cursor:pointer; }}
  @media print {{ .print-btn {{ display:none; }} body {{ padding:6mm; }} }}
</style>
</head>
<body>
  <div class="print-btn"><button onclick="window.print()">🖨️ Print / Save as PDF (2 sides, 1 sheet)</button></div>

  <div class="report-page">
    <h1>Farm Overview - KMN</h1>
    <div class="meta">
      Date: <b>{today_str}</b> &nbsp;|&nbsp;
      Customer Name: <b>{_report_escape_html(customer_name)}</b> &nbsp;|&nbsp;
      Farm Name with Code: <b>{_report_escape_html(farm_name)}</b>
    </div>
    <div class="section-title">Pond Layout</div>
    <div class="pond-wrap">{pond_cards_html or "<div style='font-size:11px;color:#555;'>No saved pond records.</div>"}</div>
    <div class="totals">Total Expecting Harvest (KG): {_report_fmt_num(total_expect_harvest_report, 2)} kg</div>
  </div>

  <div class="report-page">
    <h1>Farm Overview - KMN</h1>
    <div class="meta">
      Date: <b>{today_str}</b> &nbsp;|&nbsp;
      Customer Name: <b>{_report_escape_html(customer_name)}</b> &nbsp;|&nbsp;
      Farm Name with Code: <b>{_report_escape_html(farm_name)}</b>
    </div>
    <div class="section-title">Sales Layout — Feed Limits</div>
    {feed_boxes_html or "<div style='font-size:11px;color:#555;'>No sales records for this farm.</div>"}
    <div class="feed-info">
      <div><b>Last Feed Purchase Date:</b> {_report_escape_html(last_feed_date_str)}</div>
      <div><b>Last Order:</b> {_report_escape_html(last_order_str)}</div>
    </div>
  </div>
</body>
</html>"""


if st.button("🧾 Generate Farm Overview Report", key="farm_overview_generate_btn"):
    st.session_state["farm_overview_html"] = build_farm_overview_report_html(
        customer, farm, selected_customer_code
    )
    st.session_state["farm_overview_farm"] = farm

if st.session_state.get("farm_overview_html") and st.session_state.get("farm_overview_farm") == farm:
    st.divider()
    components.html(st.session_state["farm_overview_html"], height=900, scrolling=True)
    st.download_button(
        "⬇️ Download printable Farm Overview (HTML)",
        st.session_state["farm_overview_html"].encode("utf-8"),
        file_name=f"farm_overview_{_report_safe_filename(farm)}.html",
        mime="text/html",
        key="dl_farm_overview",
    )

# =========================================================================
# ALL HARVEST DETAILS — every row (across ALL customers/farms/ponds in the
# Google Sheet, not just the one selected above) that has a non-blank
# value in EITHER harvest slot: Harvest Date/Type (the first harvest) or
# Harvest Date 2/Type 2 (a second harvest for the same pond row).
#
# A sheet row that has BOTH slots filled in (a Partial harvest followed
# later by a Full harvest on the same pond record) is shown here as TWO
# SEPARATE ROWS — one per harvest event — so each can be reviewed and
# removed on its own via the recycle bin, without affecting the other
# harvest event on that same underlying sheet row. This split is purely a
# display/edit-time thing: nothing is duplicated, merged, or deleted in
# the Google Sheet because of it.
#
# The recycle-bin delete on this table writes a flag to the main Sheet —
# 'Harvest Status' = 'H' for the 1st harvest slot's row, 'Harvest Status 2'
# = 'H' for the 2nd slot's row — and that flag is filtered out ONLY here
# (and in the Zone Wise breakdown right below, which reuses this same
# dataframe). It does NOT affect All Saved Records, Pond Layout, Running
# List, Species Summary, or Feed Usage, since those all read load_data()
# directly and load_data() never filters on either Harvest Status column.
# =========================================================================
st.markdown("---")
st.markdown("#### 🌾 All Harvest Details")

df_all_records = load_data()
_harvest_cols_needed = {"Harvest Date", "Harvest Type", "Harvest Date 2", "Harvest Type 2"}
if len(df_all_records) > 0 and _harvest_cols_needed.issubset(df_all_records.columns):
    _harvest_mask = (
        (df_all_records["Harvest Date"].astype(str).str.strip() != "")
        | (df_all_records["Harvest Type"].astype(str).str.strip() != "")
        | (df_all_records["Harvest Date 2"].astype(str).str.strip() != "")
        | (df_all_records["Harvest Type 2"].astype(str).str.strip() != "")
    )
    df_harvest_source = df_all_records[_harvest_mask].copy()
else:
    df_harvest_source = pd.DataFrame(columns=COLUMN_ORDER)

if len(df_harvest_source) > 0:
    # "DOC" and "Date" below are computed ONCE per underlying sheet row
    # (unchanged formulas — DOC checks whichever slot's Type says "Full",
    # 2nd slot first; Date uses the Timestamp's own date) and then carried
    # onto BOTH split rows for that sheet row, since they describe the
    # saved record as a whole rather than one harvest slot specifically.
    def _harvest_doc_display(row):
        try:
            _doc_num = int(float(row.get("DOC")))
        except (TypeError, ValueError):
            return row.get("DOC", "")
        _row_date = pd.to_datetime(row.get("Date"), errors="coerce")
        if pd.isna(_row_date):
            return row.get("DOC", "")
        _t2 = str(row.get("Harvest Type 2", "")).strip().lower()
        _t1 = str(row.get("Harvest Type", "")).strip().lower()
        _full_harvest_date_str = ""
        if "full" in _t2:
            _full_harvest_date_str = str(row.get("Harvest Date 2", "")).strip()
        elif "full" in _t1:
            _full_harvest_date_str = str(row.get("Harvest Date", "")).strip()
        if _full_harvest_date_str:
            _full_harvest_date = pd.to_datetime(_full_harvest_date_str, errors="coerce")
            if pd.notna(_full_harvest_date):
                return str(_doc_num + (_full_harvest_date - _row_date).days)
        return str(_doc_num + (pd.Timestamp(date.today()) - _row_date).days)

    df_harvest_source["DOC"] = df_harvest_source.apply(_harvest_doc_display, axis=1)

    if "Timestamp" in df_harvest_source.columns:
        _harvest_timestamp_date = pd.to_datetime(
            df_harvest_source["Timestamp"], errors="coerce"
        ).dt.strftime("%Y-%m-%d")
        df_harvest_source["Date"] = _harvest_timestamp_date.fillna(df_harvest_source["Date"])

    # ---- split each qualifying sheet row into one row per filled harvest
    # slot. Each split row carries a "_SlotKey" (Timestamp + which slot)
    # used only internally to track recycle-bin deletions below — it is
    # never shown in the table.
    _split_rows = []
    for _, _r in df_harvest_source.iterrows():
        _status1 = str(_r.get("Harvest Status", "")).strip().upper()
        _status2 = str(_r.get("Harvest Status 2", "")).strip().upper()
        _slot1_filled = (
            str(_r.get("Harvest Date", "")).strip() != "" or str(_r.get("Harvest Type", "")).strip() != ""
        )
        _slot2_filled = (
            str(_r.get("Harvest Date 2", "")).strip() != "" or str(_r.get("Harvest Type 2", "")).strip() != ""
        )
        if _slot1_filled and _status1 != "H":
            _row1 = _r.to_dict()
            _row1["_SlotKey"] = f"{_r.get('Timestamp', '')}__1"
            _split_rows.append(_row1)
        if _slot2_filled and _status2 != "H":
            _row2 = _r.to_dict()
            _row2["_SlotKey"] = f"{_r.get('Timestamp', '')}__2"
            _row2["Harvest Date"] = _r.get("Harvest Date 2", "")
            _row2["Harvest Type"] = _r.get("Harvest Type 2", "")
            _row2["Harvest KG"] = _r.get("Harvest KG 2", "")
            _row2["Harvest ABW"] = _r.get("Harvest ABW 2", "")
            _split_rows.append(_row2)

    df_harvest_all = (
        pd.DataFrame(_split_rows) if _split_rows
        else df_harvest_source.iloc[0:0].assign(_SlotKey=pd.Series(dtype=str))
    )
else:
    df_harvest_all = pd.DataFrame(columns=COLUMN_ORDER)

if len(df_harvest_all) > 0:
    if "Date" in df_harvest_all.columns:
        df_harvest_all["_ParsedDate"] = pd.to_datetime(df_harvest_all["Date"], errors="coerce")
        _harvest_sort_cols = [c for c in ["Customer", "Farm Name with Code", "Pond Number"]
                               if c in df_harvest_all.columns] + ["_ParsedDate"]
        df_harvest_all = df_harvest_all.sort_values(by=_harvest_sort_cols).drop(columns=["_ParsedDate"])

    # "Estimated Harvest Value" — a self-contained per-row estimate:
    #   price per KG = 1500 + 20 for every 1g of ABW above 10
    #   Estimated Harvest Value = price per KG * Harvest KG
    # e.g. Harvest KG 1200, ABW 13 -> (1500 + 20*(13-10)) * 1200.
    #
    # Harvest KG can be a combined figure across several ponds written as
    # "1500 (3)" (1500 total split across 3 ponds) — same pattern already
    # parsed elsewhere in this file (Pond Layout's _parse_pond_harvest_kg)
    # — so that's parsed into a per-pond share (1500 / 3) here too, via a
    # local copy of that same parser so this section stays self-contained.
    # Harvest ABW can likewise be a range like "9-11" — parsed as its
    # midpoint, (9+11)/2 = 10.
    def _harvest_value_parse_kg(raw_value):
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _match = re.match(r"^([\d,]+(?:\.\d+)?)\s*\(\s*(\d+)\s*\)\s*$", _s)
        if _match:
            _total = pd.to_numeric(_match.group(1).replace(",", ""), errors="coerce")
            _count = pd.to_numeric(_match.group(2), errors="coerce")
            if pd.notna(_total) and pd.notna(_count) and _count > 0:
                return _total / _count
            return float("nan")
        return pd.to_numeric(_s.replace(",", ""), errors="coerce")

    def _harvest_value_parse_abw(raw_value):
        _s = str(raw_value).strip()
        if not _s:
            return float("nan")
        _range_match = re.match(r"^(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)$", _s)
        if _range_match:
            _lo = pd.to_numeric(_range_match.group(1), errors="coerce")
            _hi = pd.to_numeric(_range_match.group(2), errors="coerce")
            if pd.notna(_lo) and pd.notna(_hi):
                return (_lo + _hi) / 2
            return float("nan")
        return pd.to_numeric(_s, errors="coerce")

    def _harvest_estimated_value(row):
        _kg_val = _harvest_value_parse_kg(row.get("Harvest KG", ""))
        _abw_val = _harvest_value_parse_abw(row.get("Harvest ABW", ""))
        if pd.isna(_kg_val) or pd.isna(_abw_val):
            return ""
        _price_per_kg = 1500 + 20 * (_abw_val - 10)
        return f"{_price_per_kg * _kg_val:,.2f}"

    df_harvest_all["Estimated Harvest Value"] = df_harvest_all.apply(_harvest_estimated_value, axis=1)

    # NOTE: "Cycle Type" intentionally left out of this table's display
    # columns — it isn't shown in All Harvest Details or its Zone Wise
    # breakdown below. "Harvest Date 2" / "Harvest Type 2" / "Harvest KG 2"
    # / "Harvest ABW 2" are also left out now — each harvest slot gets its
    # own row above, so the single "Harvest Date/Type/KG/ABW" columns
    # already carry whichever slot that row represents.
    _harvest_display_cols = ["Customer", "Farm Name with Code", "Pond Number", "Date", "DOC",
                              "Species Culture", "Harvest Date", "Harvest Type",
                              "Harvest KG", "Harvest ABW", "Estimated Harvest Value",
                              "Harvest Submitted Date", "Technician"]
    _harvest_display_cols = [c for c in _harvest_display_cols if c in df_harvest_all.columns]

    st.caption(
        "🗑️ Select a row's checkbox (left edge) then click the recycle-bin icon above the "
        "table to remove that harvest record. A saved record with both a Partial and a Full "
        "harvest is shown here as two separate rows — one per harvest event — and each can be "
        "removed on its own without affecting the other. Removing the 1st harvest event writes "
        "'H' to a 'Harvest Status' column in the Google Sheet; removing the 2nd writes 'H' to a "
        "'Harvest Status 2' column — either way it stays removed after a refresh, and nothing is "
        "ever deleted from the Sheet. This only hides it from the All Harvest Details / Zone Wise "
        "tables below — it still shows up everywhere else on this page (All Saved Records, Pond "
        "Layout, Running List, etc.)."
    )
    _harvest_full_cols = ["_SlotKey", "Timestamp"] + _harvest_display_cols
    df_harvest_editor_source = df_harvest_all[_harvest_full_cols].reset_index(drop=True)

    # Streamlit turns OFF its built-in click-to-sort on data_editor tables
    # whenever num_rows="dynamic" is set (needed just below for the
    # recycle-bin delete) — that's a Streamlit-level constraint, not
    # something togglable from here. So sorting is offered manually via
    # these two controls instead, applied to the data before it's handed
    # to the editor. Defaults to "Harvest Submitted Date" / Descending so
    # the most recently submitted harvests show up first.
    _hsort_col1, _hsort_col2 = st.columns(2)
    with _hsort_col1:
        _default_sort_idx = (
            _harvest_display_cols.index("Harvest Submitted Date")
            if "Harvest Submitted Date" in _harvest_display_cols else 0
        )
        _harvest_sort_by = st.selectbox(
            "Sort by", options=_harvest_display_cols, index=_default_sort_idx, key="harvest_sort_by"
        )
    with _hsort_col2:
        _harvest_sort_order = st.selectbox(
            "Order", options=["Ascending", "Descending"], index=1, key="harvest_sort_order"
        )

    def _harvest_sort_key(series):
        numeric = pd.to_numeric(series, errors="coerce")
        if numeric.notna().sum() >= max(1, len(series) * 0.5):
            return numeric
        parsed_dt = pd.to_datetime(series, errors="coerce")
        if parsed_dt.notna().sum() >= max(1, len(series) * 0.5):
            return parsed_dt
        return series.astype(str).str.lower()

    df_harvest_editor_source = (
        df_harvest_editor_source.assign(_SortKey=_harvest_sort_key(df_harvest_editor_source[_harvest_sort_by]))
        .sort_values(by="_SortKey", ascending=(_harvest_sort_order == "Ascending"), na_position="last")
        .drop(columns=["_SortKey"])
        .reset_index(drop=True)
    )

    edited_harvest_all = st.data_editor(
        df_harvest_editor_source,
        use_container_width=True,
        hide_index=True,
        key="harvest_all_editor",
        num_rows="dynamic",
        column_order=_harvest_display_cols,
        disabled=_harvest_display_cols,
    )

    # A "_SlotKey" missing from edited_harvest_all was just removed via the
    # recycle bin — mark that harvest event's flag in the main Sheet so the
    # removal persists (this table + Zone Wise only — see the load_data()/
    # df_harvest_all note above). "_SlotKey" is "<Timestamp>__1" or
    # "<Timestamp>__2" — the suffix picks which flag column gets the 'H',
    # so the other harvest slot on that same sheet row is left untouched.
    removed_slot_keys = set(df_harvest_editor_source["_SlotKey"]) - set(edited_harvest_all["_SlotKey"].dropna())
    if removed_slot_keys:
        try:
            ws_main = get_worksheet()
            harvest_status_col_idx = get_or_create_column(ws_main, "Harvest Status")
            harvest_status2_col_idx = get_or_create_column(ws_main, "Harvest Status 2")
            for _slot_key in removed_slot_keys:
                _ts_part, _, _slot_part = str(_slot_key).rpartition("__")
                if not _ts_part:
                    continue
                _cell = ws_main.find(_ts_part, in_column=1)
                if _cell:
                    _target_col_idx = harvest_status_col_idx if _slot_part == "1" else harvest_status2_col_idx
                    ws_main.update_cell(_cell.row, _target_col_idx, "H")
            st.rerun()
        except gspread.exceptions.APIError as e:
            st.error(f"❌ Could not save that removal to the Google Sheet. Please try again.\n\n{e}")

    _num_harvest_hidden = len(df_harvest_editor_source) - len(edited_harvest_all)
    _harvest_caption = f"{len(edited_harvest_all)} harvest record(s) shown."
    if _num_harvest_hidden:
        _harvest_caption += f" ({_num_harvest_hidden} row(s) hidden in this view.)"
    st.caption(_harvest_caption)
else:
    st.info("No harvest details recorded yet.")

# =========================================================================
# ALL HARVEST DETAILS — ZONE WISE. Same rows as "All Harvest Details"
# above (already split one row per harvest event), grouped by Zone into
# their own tables, so the manager can review harvests zone-by-zone
# without changing anything else on this page.
# =========================================================================
st.markdown("---")
st.markdown("#### 🌍 All Harvest Details — Zone Wise")

if len(df_harvest_all) > 0 and "Zone" in df_harvest_all.columns:
    _zones_present = sorted(
        {str(z).strip() for z in df_harvest_all["Zone"].tolist() if str(z).strip() and str(z).strip().lower() != "nan"}
    )
    if _zones_present:
        _selected_zones_harvest = st.multiselect(
            "Select Zone(s)", options=_zones_present, default=_zones_present, key="harvest_zone_filter"
        )
        if not _selected_zones_harvest:
            st.info("Select at least one zone above to display harvest details.")
        else:
            for _zone in _selected_zones_harvest:
                _zone_df = df_harvest_all[df_harvest_all["Zone"].astype(str).str.strip() == _zone]
                st.markdown(f"**{_zone}** ({len(_zone_df)} record(s))")
                st.dataframe(
                    _zone_df[_harvest_display_cols], use_container_width=True, hide_index=True
                )
    else:
        st.info("No Zone information found on the harvest records.")
else:
    st.info("No harvest details recorded yet.")

st.markdown("---")
st.markdown(
    "<p style='text-align: center; color: #5B7A69; font-size: 0.8rem; font-weight: 500;'>"
    "KMN Aqua Services - Water Quality Monitoring System "
    "(View — read only)</p>",
    unsafe_allow_html=True,
)
