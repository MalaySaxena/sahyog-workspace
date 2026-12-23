import streamlit as st
import pandas as pd
import datetime
import os
import openpyxl
import plotly.express as px
import json
import re
import numpy as np
import io
import zipfile
import uuid
import threading
import hashlib

FILE_IO_LOCK = threading.Lock()

# -----------------------------------------------------------------------------
# 1. APP CONFIGURATION & MINIMAL STYLING
# -----------------------------------------------------------------------------
st.set_page_config(page_title="Sahyog Financials", layout="wide", page_icon="S")

st.markdown("""
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 1280px;
    }
    [data-testid="stSidebar"] .block-container {
        padding-top: 1.25rem;
    }
    [data-testid="stMetric"] {
        background-color: #f8fafc;
        border: 1px solid #e2e8f0;
        border-radius: 8px;
        padding: 12px 14px;
    }
    [data-testid="stMetricLabel"] {
        font-size: 0.78rem;
        color: #64748b;
    }
    [data-testid="stMetricValue"] {
        font-size: 1.25rem;
        color: #0f172a;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        border-bottom: 1px solid #e2e8f0;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: transparent;
        border-radius: 6px 6px 0 0;
        padding: 6px 14px;
        font-size: 0.9rem;
        font-weight: 500;
        color: #475569;
    }
    .stTabs [aria-selected="true"] {
        color: #1F4E79 !important;
        border-bottom: 2px solid #1F4E79 !important;
        font-weight: 600;
    }
    .login-heading {
        text-align: center;
        margin-top: 3rem;
        margin-bottom: 1rem;
    }
    .login-heading h2 {
        color: #1F4E79;
        margin: 0;
        font-weight: 700;
    }
    .login-heading p {
        color: #64748b;
        font-size: 0.85rem;
        margin: 4px 0 0 0;
    }
    .subtle-divider {
        margin: 0.75rem 0;
        border: 0;
        border-top: 1px solid #e2e8f0;
    }
    </style>
""", unsafe_allow_html=True)


# -----------------------------------------------------------------------------
# 1.5 HELPER FUNCTIONS & AUTHENTICATION ENGINE
# -----------------------------------------------------------------------------
def clean_int_string(val):
    """Converts numbers/floats to clean whole integer strings (e.g. 12345.0 -> '12345')."""
    if pd.isna(val) or val is None:
        return ""
    val_str = str(val).strip()
    if val_str.lower() in ["nan", "none", ""]:
        return ""
    if val_str.endswith(".0"):
        return val_str[:-2]
    try:
        if "." in val_str:
            f_val = float(val_str)
            if f_val.is_integer():
                return str(int(f_val))
    except ValueError:
        pass
    return val_str


def format_date_val(d):
    """Converts Date object or tuple to YYYY-MM-DD string, returning empty string if blank/None."""
    if d is None:
        return ""
    if isinstance(d, (list, tuple)):
        if len(d) == 0 or d[0] is None:
            return ""
        d = d[0]
    if hasattr(d, "strftime"):
        return d.strftime("%Y-%m-%d")
    s = str(d).strip()
    if s.lower() in ["none", "nat", "nan", ""]:
        return ""
    return s


def check_credentials(username, password):
    clean_username = username.strip().lower()
    try:
        if "users" in st.secrets:
            users = st.secrets["users"]
            if clean_username in users and users[clean_username] == password:
                return True
    except Exception:
        pass

    default_users = {

    }
    return clean_username in default_users and default_users[clean_username] == password


def render_login_screen():
    _, col, _ = st.columns([1.2, 1, 1.2])
    with col:
        st.markdown(
            '<div class="login-heading"><h2>Sahyog Financials</h2><p>Workspace Login · v11.3</p></div>',
            unsafe_allow_html=True,
        )

        if "login_attempts" not in st.session_state:
            st.session_state["login_attempts"] = 0
        if "lockout_until" not in st.session_state:
            st.session_state["lockout_until"] = None

        now = datetime.datetime.now()
        if st.session_state["lockout_until"]:
            if now < st.session_state["lockout_until"]:
                remaining_sec = int((st.session_state["lockout_until"] - now).total_seconds())
                st.error(f"Too many failed attempts. Try again in {remaining_sec}s.")
                st.stop()
            else:
                st.session_state["lockout_until"] = None
                st.session_state["login_attempts"] = 0

        with st.form("login_form"):
            username_input = st.text_input("Username")
            password_input = st.text_input("Password", type="password")
            submit_login = st.form_submit_button("Sign In", type="primary", use_container_width=True)

            if submit_login:
                if not username_input or not password_input:
                    st.warning("Enter both username and password.")
                elif check_credentials(username_input, password_input.strip()):
                    st.session_state["authenticated"] = True
                    st.session_state["username"] = username_input.strip()
                    st.session_state["login_attempts"] = 0
                    st.session_state["lockout_until"] = None
                    st.rerun()
                else:
                    st.session_state["login_attempts"] += 1
                    attempts_left = max(0, 5 - st.session_state["login_attempts"])
                    if st.session_state["login_attempts"] >= 5:
                        st.session_state["lockout_until"] = datetime.datetime.now() + datetime.timedelta(minutes=5)
                        st.error("Maximum attempts reached. Locked for 5 minutes.")
                        st.rerun()
                    else:
                        st.error(f"Invalid credentials. {attempts_left} attempt(s) left.")


if "authenticated" not in st.session_state:
    st.session_state["authenticated"] = False

if not st.session_state["authenticated"]:
    render_login_screen()
    st.stop()


# -----------------------------------------------------------------------------
# 2. AUTO-PATH RESOLUTION & DATABASE ENGINE
# -----------------------------------------------------------------------------
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__)) if '__file__' in locals() else '.'
EXCEL_FILE = os.path.join(SCRIPT_DIR, "Live_Wealth_Manager_Book.xlsx")
SYNC_LOG_FILE = os.path.join(SCRIPT_DIR, "sync_log.json")

# Master Schemas matching Live_Wealth_Manager_Book.xlsx exactly
SCHEMA_COLUMNS = [
    "Date", "Name", "Amount", "Ucc / APP./FOLIO NO.", "SCHEME", "TYPE", 
    "Top Up", "FROM", "TO", "PAYMENT DETAIL", "BANK DETAIL", "REMARK", 
    "Code", "STNAME", "EXIT LOAD", "Other Remarks", "Entry checked by",
    "Entry created by", "Last edited by", "Last edit timestamp"
]

CLIENT_MASTER_SCHEMA = [
    "Code", "Partner/Employee", "Group Name", "Investor Name", "UCC", "PAN",
    "Email Id", "Mobile No", "Tax Status", "Invested Equity", "Invested Debt",
    "Invested Hybrid", "Invested Total", "Current Equity AUM", "Current Debt AUM",
    "Current Hybrid AUM", "Current Total AUM", "Total XIRR (%)"
]

SCHEME_MASTER_SCHEMA = [
    "Code", "AMC Name", "Mutual Fund Scheme Name", "NAV (₹)",
    "Invested Total (₹)", "Current AUM Total (₹)", "Equity AUM (₹)",
    "Debt AUM (₹)", "Hybrid AUM (₹)", "Brokerage Weight"
]

def load_scheme_weight_map():
    weight_files = ["weight_3.xlsx", "weight_2.xlsx", "weight.xlsx"]
    weight_map = {}
    check_dirs = [
        os.path.dirname(__file__) if '__file__' in locals() else '.',
        os.path.join(os.path.dirname(__file__) if '__file__' in locals() else '.', "temp_downloads")
    ]
    for wf_name in weight_files:
        for cdir in check_dirs:
            fpath = os.path.join(cdir, wf_name)
            if os.path.exists(fpath):
                try:
                    df_w = pd.read_excel(fpath)
                    df_w_clean = df_w.dropna(how='all', axis=1)
                    alias_s, alias_w = None, None
                    for col in df_w_clean.columns:
                        c_clean = str(col).strip().lower()
                        if 'scheme' in c_clean or 'product' in c_clean:
                            alias_s = col
                        elif 'weight' in c_clean or 'brokerage' in c_clean:
                            alias_w = col
                    if alias_s and alias_w:
                        for _, row in df_w_clean.dropna(subset=[alias_s]).iterrows():
                            s_name = str(row[alias_s]).strip().lower()
                            w_val = row[alias_w]
                            if pd.isna(w_val) or w_val is None:
                                w_val = 1.0
                            else:
                                try:
                                    w_val = float(w_val)
                                except Exception:
                                    w_val = 1.0
                            weight_map[s_name] = w_val
                        return weight_map
                except Exception:
                    pass
    return weight_map

def lookup_brokerage_weight(scheme_name, weight_map):
    if not scheme_name or str(scheme_name).strip() == "Total Book":
        return None
    s_clean = str(scheme_name).strip().lower()
    if s_clean in weight_map:
        return weight_map[s_clean]
    for k, v in weight_map.items():
        if k == s_clean or k in s_clean or s_clean in k:
            return v
    return 1.0

# Authorized Users List for Book Summary & Analytics Desk
ALLOWED_ANALYTICS_USERS = ["admin", "malay", "shishir", "sahyog", "ruchi", "neelesh"]

# PRIMARY DESIGNATED SYNC ADMINISTRATOR USERS LIST
PRIMARY_SYNC_USERS = ["admin", "malay"]


def is_valid_xlsx(filepath):
    """Validates that an .xlsx file exists, is non-empty, passes ZIP CRC-32 checks, and opens in openpyxl."""
    if not filepath or not os.path.exists(filepath) or os.path.getsize(filepath) == 0:
        return False
    try:
        with zipfile.ZipFile(filepath, "r") as zf:
            if zf.testzip() is not None:
                return False
        wb = openpyxl.load_workbook(filepath, read_only=True)
        _ = wb.sheetnames
        wb.close()
        return True
    except Exception:
        return False


def repair_corrupted_xlsx(corrupt_path, repaired_path):
    """
    Repairs an .xlsx file suffering from Bad CRC-32 on metadata XMLs (e.g. docProps/core.xml)
    by copying intact ZIP entries and regenerating valid metadata XMLs.
    """
    default_core_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        b'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        b'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        b'<dc:creator>Sahyog Financials</dc:creator>'
        b'</cp:coreProperties>'
    )
    default_app_xml = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        b'<Application>Microsoft Excel</Application>'
        b'</Properties>'
    )
    try:
        with zipfile.ZipFile(corrupt_path, "r") as zin, zipfile.ZipFile(repaired_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                try:
                    data = zin.read(item.filename)
                    zout.writestr(item.filename, data)
                except zipfile.BadZipFile:
                    if item.filename == "docProps/core.xml":
                        zout.writestr(item.filename, default_core_xml)
                    elif item.filename == "docProps/app.xml":
                        zout.writestr(item.filename, default_app_xml)
                    else:
                        return False
        return is_valid_xlsx(repaired_path)
    except Exception:
        return False


def save_workbook_atomic(wb, target_path):
    """Saves an openpyxl Workbook atomically via a temporary .xlsx file to prevent ZIP/CRC corruption."""
    tmp_path = f"{target_path}.{uuid.uuid4().hex}.tmp.xlsx"
    try:
        wb.save(tmp_path)
        wb.close()
        if not is_valid_xlsx(tmp_path):
            raise zipfile.BadZipFile("Generated workbook failed ZIP/CRC integrity check.")
        os.replace(tmp_path, target_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass


def is_gdrive_configured():
    try:
        return ("gcp_service_account" in st.secrets) and ("gdrive" in st.secrets and "file_id" in st.secrets["gdrive"])
    except Exception:
        return False


def get_gdrive_service():
    from google.oauth2.service_account import Credentials
    from googleapiclient.discovery import build
    
    scopes = ["https://www.googleapis.com/auth/drive"]
    creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scopes)
    return build("drive", "v3", credentials=creds)


def sync_gdrive_to_local():
    """Downloads latest Live_Wealth_Manager_Book.xlsx from Google Drive with ZIP/CRC validation & auto-repair."""
    if is_gdrive_configured():
        tmp_dl = f"{EXCEL_FILE}.dl.{uuid.uuid4().hex}.tmp.xlsx"
        tmp_rep = f"{EXCEL_FILE}.rep.{uuid.uuid4().hex}.tmp.xlsx"
        try:
            from googleapiclient.http import MediaIoBaseDownload
            service = get_gdrive_service()
            file_id = st.secrets["gdrive"]["file_id"]
            
            request = service.files().get_media(fileId=file_id)
            fh = io.BytesIO()
            downloader = MediaIoBaseDownload(fh, request)
            done = False
            while not done:
                status, done = downloader.next_chunk()
                
            fh.seek(0)
            with open(tmp_dl, "wb") as f:
                f.write(fh.read())

            with FILE_IO_LOCK:
                if is_valid_xlsx(tmp_dl):
                    os.replace(tmp_dl, EXCEL_FILE)
                    return True
                elif repair_corrupted_xlsx(tmp_dl, tmp_rep):
                    os.replace(tmp_rep, EXCEL_FILE)
                    return True
                else:
                    st.sidebar.warning("⚠️ Downloaded Google Drive workbook failed CRC check; preserving local copy.")
                    return False
        except Exception as e:
            st.sidebar.error(f"⚠️ GDrive Sync Download Error: {e}")
            return False
        finally:
            for p in (tmp_dl, tmp_rep):
                if os.path.exists(p):
                    try:
                        os.remove(p)
                    except Exception:
                        pass
    return False


def sync_local_to_gdrive():
    """Uploads updated local Live_Wealth_Manager_Book.xlsx back to Google Drive only if ZIP/CRC valid."""
    if is_gdrive_configured():
        if not is_valid_xlsx(EXCEL_FILE):
            st.error("⚠️ Skipped Google Drive upload because local workbook failed ZIP integrity verification.")
            return False
        try:
            from googleapiclient.http import MediaFileUpload
            service = get_gdrive_service()
            file_id = st.secrets["gdrive"]["file_id"]
            
            with FILE_IO_LOCK:
                media = MediaFileUpload(
                    EXCEL_FILE,
                    mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    resumable=True
                )
                service.files().update(
                    fileId=file_id,
                    media_body=media
                ).execute()
            return True
        except Exception as e:
            st.error(f"⚠️ GDrive Sync Upload Error: {e}")
            return False
    return False


def is_gsheets_configured():
    try:
        return ("gcp_service_account" in st.secrets) and ("gsheets" in st.secrets and "spreadsheet_url" in st.secrets["gsheets"])
    except Exception:
        return False


def get_gspread_worksheet(worksheet_name="4. Transaction Ledger"):
    try:
        import gspread
        from google.oauth2.service_account import Credentials
        
        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive"
        ]
        
        creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scopes)
        client = gspread.authorize(creds)
        spreadsheet_url = st.secrets["gsheets"]["spreadsheet_url"]
        sheet = client.open_by_url(spreadsheet_url)
        
        try:
            return sheet.worksheet(worksheet_name)
        except gspread.exceptions.WorksheetNotFound:
            ws = sheet.add_worksheet(title=worksheet_name, rows=1000, cols=30)
            ws.append_row(SCHEMA_COLUMNS)
            return ws
    except Exception as e:
        st.error(f"⚠️ Google Sheets Connection Error: {e}")
        return None


def create_clean_master_workbook(target_path):
    """Creates a clean, valid master workbook containing all required worksheet tabs."""
    wb = openpyxl.Workbook()
    ws_c = wb.active
    ws_c.title = "2. Client AUM Master"
    ws_c.append(CLIENT_MASTER_SCHEMA)

    ws_s = wb.create_sheet("3. Scheme Allocation Master")
    ws_s.append(SCHEME_MASTER_SCHEMA)

    ws_l = wb.create_sheet("4. Transaction Ledger")
    ws_l.append(SCHEMA_COLUMNS)

    save_workbook_atomic(wb, target_path)


def init_excel_ledger():
    """Ensures EXCEL_FILE exists and is a valid .xlsx archive before reading/writing."""
    if not is_valid_xlsx(EXCEL_FILE):
        sync_gdrive_to_local()

    with FILE_IO_LOCK:
        if os.path.exists(EXCEL_FILE) and not is_valid_xlsx(EXCEL_FILE):
            tmp_rep = f"{EXCEL_FILE}.rep.{uuid.uuid4().hex}.tmp.xlsx"
            if repair_corrupted_xlsx(EXCEL_FILE, tmp_rep):
                os.replace(tmp_rep, EXCEL_FILE)
            else:
                if os.path.exists(tmp_rep):
                    try:
                        os.remove(tmp_rep)
                    except Exception:
                        pass
                backup_path = f"{EXCEL_FILE}.corrupt.{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}"
                try:
                    os.replace(EXCEL_FILE, backup_path)
                except Exception:
                    try:
                        os.remove(EXCEL_FILE)
                    except Exception:
                        pass

        if os.path.exists(EXCEL_FILE):
            try:
                wb = openpyxl.load_workbook(EXCEL_FILE)
                if "4. Transaction Ledger" not in wb.sheetnames:
                    ws = wb.create_sheet("4. Transaction Ledger")
                    ws.append(SCHEMA_COLUMNS)
                    save_workbook_atomic(wb, EXCEL_FILE)
                else:
                    wb.close()
            except Exception:
                create_clean_master_workbook(EXCEL_FILE)
        else:
            create_clean_master_workbook(EXCEL_FILE)


init_excel_ledger()


@st.cache_data(ttl=5)
def load_all_data():
    sync_gdrive_to_local()
    init_excel_ledger()
    try:
        df_c = pd.read_excel(EXCEL_FILE, sheet_name="2. Client AUM Master")
        df_s = pd.read_excel(EXCEL_FILE, sheet_name="3. Scheme Allocation Master")
        df_c = df_c[df_c['Code'].notna() & (df_c['Group Name'] != 'Total Book')]
        df_s = df_s[df_s['Code'].notna() & (df_s['Mutual Fund Scheme Name'] != 'Total Book')]
        
        if 'UCC' in df_c.columns:
            df_c['UCC'] = df_c['UCC'].apply(clean_int_string)
    except Exception:
        df_c = pd.DataFrame(columns=CLIENT_MASTER_SCHEMA)
        df_s = pd.DataFrame(columns=SCHEME_MASTER_SCHEMA)

    df_l = pd.DataFrame(columns=SCHEMA_COLUMNS)
    if is_gsheets_configured():
        ws = get_gspread_worksheet("4. Transaction Ledger")
        if ws:
            try:
                records = ws.get_all_records()
                df_l = pd.DataFrame(records) if records else pd.DataFrame(columns=SCHEMA_COLUMNS)
            except Exception:
                if is_valid_xlsx(EXCEL_FILE):
                    df_l = pd.read_excel(EXCEL_FILE, sheet_name="4. Transaction Ledger")
    else:
        if is_valid_xlsx(EXCEL_FILE):
            try:
                df_l = pd.read_excel(EXCEL_FILE, sheet_name="4. Transaction Ledger")
            except Exception:
                df_l = pd.DataFrame(columns=SCHEMA_COLUMNS)
                
    for col in SCHEMA_COLUMNS:
        if col not in df_l.columns:
            df_l[col] = ""
        elif col == "Ucc / APP./FOLIO NO.":
            df_l[col] = df_l[col].apply(clean_int_string)
        elif col not in ["Amount", "Date"]:
            df_l[col] = df_l[col].astype(str).replace(["nan", "NaN", "None"], "")

    return df_c, df_s, df_l


df_master_clients, df_master_schemes, df_ledger = load_all_data()

client_options = sorted(df_master_clients['Investor Name'].dropna().unique().tolist()) if not df_master_clients.empty else []
scheme_options = sorted(df_master_schemes['Mutual Fund Scheme Name'].dropna().unique().tolist()) if not df_master_schemes.empty else []


def save_transaction_records(records_list):
    """Saves single or batch transaction records atomically to GSheets and local/GDrive Excel."""
    if not records_list:
        return False
    if isinstance(records_list, dict):
        records_list = [records_list]

    saved_to_gsheets = False

    if is_gsheets_configured():
        ws = get_gspread_worksheet("4. Transaction Ledger")
        if ws:
            try:
                first_row = ws.row_values(1)
                gs_cols = first_row if (first_row and len(first_row) >= 10) else SCHEMA_COLUMNS
                all_rows = [[rec.get(col, "") for col in gs_cols] for rec in records_list]
                ws.append_rows(all_rows)
                saved_to_gsheets = True
            except Exception as e:
                st.error(f"❌ Failed to write to Google Sheets: {e}")

    try:
        init_excel_ledger()
        with FILE_IO_LOCK:
            wb = openpyxl.load_workbook(EXCEL_FILE)
            if "4. Transaction Ledger" not in wb.sheetnames:
                ws_ex = wb.create_sheet("4. Transaction Ledger")
                ws_ex.append(SCHEMA_COLUMNS)
                ex_cols = SCHEMA_COLUMNS
            else:
                ws_ex = wb["4. Transaction Ledger"]
                raw_h = [cell.value for cell in ws_ex[1]]
                ex_cols = [str(c) if c is not None else "" for c in raw_h] if (raw_h and len(raw_h) >= 10) else SCHEMA_COLUMNS

            for rec in records_list:
                ws_ex.append([rec.get(col, "") for col in ex_cols])
            save_workbook_atomic(wb, EXCEL_FILE)
        sync_local_to_gdrive()
    except Exception as e:
        st.error(f"❌ Local Excel Error: {e}")

    st.cache_data.clear()
    return saved_to_gsheets


def save_transaction_record(record):
    return save_transaction_records([record])


def overwrite_ledger_database(df_updated):
    saved_to_gsheets = False
    save_cols = [c for c in df_updated.columns if c in SCHEMA_COLUMNS or c == "Units"]
    if not save_cols:
        save_cols = SCHEMA_COLUMNS
    df_updated = df_updated[save_cols]
    
    if is_gsheets_configured():
        ws = get_gspread_worksheet("4. Transaction Ledger")
        if ws:
            try:
                ws.clear()
                ws.update([save_cols] + df_updated.fillna("").values.tolist())
                saved_to_gsheets = True
            except Exception as e:
                st.error(f"❌ Failed to update Google Sheets ledger: {e}")
                
    try:
        init_excel_ledger()
        with FILE_IO_LOCK:
            wb = openpyxl.load_workbook(EXCEL_FILE)
            if "4. Transaction Ledger" in wb.sheetnames:
                del wb["4. Transaction Ledger"]
            ws_ex = wb.create_sheet("4. Transaction Ledger")
            ws_ex.append(save_cols)
            for row in df_updated.fillna("").values.tolist():
                ws_ex.append(row)
            save_workbook_atomic(wb, EXCEL_FILE)
        sync_local_to_gdrive()
    except Exception as e:
        st.error(f"❌ Excel Update Error: {e}")
        
    st.cache_data.clear()
    return saved_to_gsheets


# -----------------------------------------------------------------------------
# 2.5 MULTI-CODE CONCATENATION & AGGREGATION LOGIC (WITH OTHERS SHEETS MERGE)
# -----------------------------------------------------------------------------
def parse_client_dataframe(df_raw, code_val):
    """
    Parses a single Client DataFrame and returns a list of dictionaries.
    """
    rows = []
    if df_raw is None or df_raw.empty:
        return rows

    c_val = float(code_val) if str(code_val).replace('.','').isdigit() else str(code_val).strip()
    df_c = df_raw.copy()

    # Exclude Total Book if present
    if 'Group' in df_c.columns:
        df_c = df_c[df_c['Group'] != 'Total Book']
    if 'Group Name' in df_c.columns:
        df_c = df_c[df_c['Group Name'] != 'Total Book']

    # Alias mapping for client master fields
    alias_map = {
        'Partner/Employee': ['partner/employee', 'partner name', 'rm name', 'employee', 'sub broker', 'partner'],
        'Group Name': ['group name', 'group', 'family group', 'family'],
        'Investor Name': ['investor name', 'investor', 'client name', 'applicant name', 'name', 'customer name'],
        'UCC': ['ucc', 'client code', 'ucc code', 'client ucc'],
        'PAN': ['pan', 'pan no', 'pan number', 'investor pan'],
        'Email Id': ['email id', 'email', 'investor e-mail id.', 'email id.', 'email address'],
        'Mobile No': ['mobile no', 'mobile', 'investor mobile no.', 'mobile number', 'phone', 'contact no'],
        'Tax Status': ['tax status', 'tax slab', 'status', 'holding nature'],
        'Invested Equity': ['invested equity', 'equity investment'],
        'Invested Debt': ['invested debt', 'debt investment'],
        'Invested Hybrid': ['invested hybrid', 'hybrid investment'],
        'Invested Total': ['invested total', 'total mf investment (₹)', 'total mf investment', 'total investment', 'invested amount'],
        'Current Equity AUM': ['current equity aum', 'equity aum (₹)', 'equity aum', 'current equity'],
        'Current Debt AUM': ['current debt aum', 'debt aum (₹)', 'debt aum', 'current debt'],
        'Current Hybrid AUM': ['current hybrid aum', 'cash aum (₹)', 'gold  aum (₹)', 'gold aum (₹)', 'hybrid aum', 'current hybrid'],
        'Current Total AUM': ['current total aum', 'total mf aum (₹)', 'total mf aum', 'total aum', 'current aum', 'total valuation'],
        'Total XIRR (%)': ['total xirr (%)', 'investor xirr - mf total', 'xirr (%)', 'xirr', 'total xirr']
    }

    col_rename = {}
    for col in df_c.columns:
        col_clean = str(col).strip().lower()
        for target_k, aliases in alias_map.items():
            if col_clean in aliases:
                col_rename[col] = target_k
                break

    df_c = df_c.rename(columns=col_rename)

    # Filter active accounts
    aum_series = df_c['Current Total AUM'] if 'Current Total AUM' in df_c.columns else pd.Series(0, index=df_c.index)
    inv_series = df_c['Invested Total'] if 'Invested Total' in df_c.columns else pd.Series(0, index=df_c.index)
    pms_series = df_c['PMS AUM (₹)'] if 'PMS AUM (₹)' in df_c.columns else pd.Series(0, index=df_c.index)

    aum_s = pd.to_numeric(aum_series, errors='coerce').fillna(0)
    inv_s = pd.to_numeric(inv_series, errors='coerce').fillna(0)
    pms_s = pd.to_numeric(pms_series, errors='coerce').fillna(0)

    df_act = df_c[(aum_s > 0) | (inv_s > 0) | (pms_s > 0)].copy()
    if df_act.empty:
        df_act = df_c.copy()

    for idx, row in df_act.iterrows():
        def clean_str(col_name):
            v = row.get(col_name, "")
            if isinstance(v, pd.Series): v = v.iloc[0]
            return "" if pd.isna(v) or str(v).strip() in ['-', 'nan', 'None'] else str(v).strip()

        def clean_num(col_name):
            v = row.get(col_name, 0)
            if isinstance(v, pd.Series): v = v.iloc[0]
            if pd.isna(v): return 0.0
            try: return float(str(v).replace(',', '').strip())
            except Exception: return 0.0

        investor_val = clean_str('Investor Name')
        if not investor_val or investor_val.lower() in ['nan', 'none', '', 'total book']:
            continue

        ucc_val = clean_str('UCC')
        if ucc_val.endswith('.0'): ucc_val = ucc_val[:-2]

        email_val = clean_str('Email Id')
        mob_val = row.get('Mobile No', '')
        if isinstance(mob_val, pd.Series): mob_val = mob_val.iloc[0]
        if pd.notna(mob_val):
            try:
                mob_float = float(mob_val)
                mob_val = mob_float if mob_float > 0 else ""
            except Exception:
                mob_val = str(mob_val)
        else:
            mob_val = ""

        pan_val = clean_str('PAN').upper()
        partner_val = clean_str('Partner/Employee')
        group_val = clean_str('Group Name') or investor_val
        tax_val = clean_str('Tax Status') or "individual"

        tot_inv = clean_num('Invested Total')
        eq_aum = clean_num('Current Equity AUM')
        debt_aum = clean_num('Current Debt AUM')
        hyb_aum = clean_num('Current Hybrid AUM')
        tot_aum = clean_num('Current Total AUM')
        xirr_val = clean_num('Total XIRR (%)')

        if tot_aum > 0:
            inv_eq = round(tot_inv * (eq_aum / tot_aum))
            inv_debt = round(tot_inv * (debt_aum / tot_aum))
            inv_hyb = round(tot_inv - inv_eq - inv_debt)
        else:
            inv_eq = tot_inv
            inv_debt = 0.0
            inv_hyb = 0.0

        rows.append({
            'Code': c_val,
            'Partner/Employee': partner_val,
            'Group Name': group_val,
            'Investor Name': investor_val,
            'UCC': ucc_val,
            'PAN': pan_val,
            'Email Id': email_val,
            'Mobile No': mob_val,
            'Tax Status': tax_val,
            'Invested Equity': inv_eq,
            'Invested Debt': inv_debt,
            'Invested Hybrid': inv_hyb,
            'Invested Total': tot_inv,
            'Current Equity AUM': eq_aum,
            'Current Debt AUM': debt_aum,
            'Current Hybrid AUM': hyb_aum,
            'Current Total AUM': tot_aum,
            'Total XIRR (%)': xirr_val
        })

    return rows


def build_sheet2_from_client_files(client_files_input):
    """
    Safely handles dict or list input, parses Client report DataFrames and extra sheets,
    concatenates code by code, and appends a single 'Total Book' summary row.
    """
    all_rows = []
    default_codes = ["31241", "19221", "43854", "72021"]
    processed_file_sheets = set()

    if isinstance(client_files_input, list):
        items = []
        for idx, item in enumerate(client_files_input):
            c_code = None
            if isinstance(item, pd.DataFrame) and 'Code' in item.columns:
                codes = item['Code'].dropna().astype(str).unique()
                if len(codes) > 0:
                    c_code = clean_int_string(codes[0])
            if not c_code or c_code.startswith("code_"):
                c_code = default_codes[idx] if idx < len(default_codes) else f"code_{idx+1}"
            items.append((c_code, item))
    elif isinstance(client_files_input, dict):
        items = list(client_files_input.items())
    else:
        items = []

    for code_str, raw_input in items:
        if isinstance(raw_input, str) and os.path.exists(raw_input):
            try:
                xls = pd.ExcelFile(raw_input)
                for sname in xls.sheet_names:
                    s_lower = sname.strip().lower()

                    if "31241" in s_lower:
                        target_code = "31241"
                    elif "43854" in s_lower:
                        target_code = "43854"
                    elif "19221" in s_lower:
                        target_code = "19221"
                    elif "72021" in s_lower:
                        target_code = "72021"
                    else:
                        target_code = code_str

                    df_sheet = pd.read_excel(raw_input, sheet_name=sname)
                    parsed_rows = parse_client_dataframe(df_sheet, target_code)
                    all_rows.extend(parsed_rows)
                    processed_file_sheets.add(f"{os.path.basename(raw_input)}::{sname}")
            except Exception as e:
                print(f"Error reading client file {raw_input}: {e}")
        elif isinstance(raw_input, pd.DataFrame) and not raw_input.empty:
            parsed_rows = parse_client_dataframe(raw_input, code_str)
            all_rows.extend(parsed_rows)

    check_dirs = [".", os.path.join(os.path.dirname(__file__), "temp_downloads")]
    additional_other_files = [
        ("31241_ot", ["client_31241_Others.xlsx", "client_31241_others.xlsx", "31241_Others.xlsx", "31241_others.xlsx"]),
        ("43854_ot", ["client_43854_Others.xlsx", "client_43854_others.xlsx", "43854_Others.xlsx", "43854_others.xlsx"])
    ]

    for target_code, fnames in additional_other_files:
        for cdir in check_dirs:
            for fn in fnames:
                fpath = os.path.join(cdir, fn)
                if os.path.exists(fpath):
                    try:
                        xls = pd.ExcelFile(fpath)
                        for sname in xls.sheet_names:
                            key = f"{os.path.basename(fpath)}::{sname}"
                            if key not in processed_file_sheets:
                                df_sheet = pd.read_excel(fpath, sheet_name=sname)
                                parsed_rows = parse_client_dataframe(df_sheet, target_code)
                                all_rows.extend(parsed_rows)
                                processed_file_sheets.add(key)
                    except Exception as e:
                        print(f"Error reading additional client file {fpath}: {e}")

    df_res = pd.DataFrame(all_rows, columns=CLIENT_MASTER_SCHEMA)

    if not df_res.empty:
        code_order = {31241.0: 1, '31241_ot': 2, 19221.0: 3, 43854.0: 4, '43854_ot': 5, 72021.0: 6}

        def get_client_sort_key(c):
            if c in code_order:
                return code_order[c]
            try:
                f_c = float(c)
                if f_c in code_order:
                    return code_order[f_c]
            except Exception:
                pass
            return 99

        df_res['Sort_Order'] = df_res['Code'].map(get_client_sort_key)
        df_res = df_res.sort_values(by=['Sort_Order']).drop(columns=['Sort_Order']).reset_index(drop=True)

    # Recalculate single Total Book row
    tot_row = {col: None for col in CLIENT_MASTER_SCHEMA}
    tot_row['Group Name'] = "Total Book"
    tot_row['Invested Equity'] = df_res['Invested Equity'].sum() if not df_res.empty else 0
    tot_row['Invested Debt'] = df_res['Invested Debt'].sum() if not df_res.empty else 0
    tot_row['Invested Hybrid'] = df_res['Invested Hybrid'].sum() if not df_res.empty else 0
    tot_row['Invested Total'] = df_res['Invested Total'].sum() if not df_res.empty else 0
    tot_row['Current Equity AUM'] = df_res['Current Equity AUM'].sum() if not df_res.empty else 0
    tot_row['Current Debt AUM'] = df_res['Current Debt AUM'].sum() if not df_res.empty else 0
    tot_row['Current Hybrid AUM'] = df_res['Current Hybrid AUM'].sum() if not df_res.empty else 0
    tot_row['Current Total AUM'] = df_res['Current Total AUM'].sum() if not df_res.empty else 0

    df_res = pd.concat([df_res, pd.DataFrame([tot_row])], ignore_index=True)
    return df_res


def parse_aum_dataframe(df_raw, code_val):
    """
    Parses a single AUM DataFrame (raw NJ export or clean layout/Others) and returns a list of dictionaries.
    """
    rows = []
    if df_raw is None or df_raw.empty:
        return rows

    c_val = float(code_val) if str(code_val).replace('.','').isdigit() else str(code_val).strip()
    weight_map = load_scheme_weight_map()

    header_row_idx = None
    is_raw_nj = False
    is_others = False

    for r_idx in range(min(5, len(df_raw))):
        row_vals = [str(x).strip() for x in df_raw.iloc[r_idx].values]
        if "Sr. No." in row_vals or ("AMC" in row_vals and "Scheme" in row_vals and "Sr. No." in row_vals):
            is_raw_nj = True
            header_row_idx = r_idx
            break
        elif "AMC Name" in row_vals or "Scheme Name" in row_vals or "Inv. Cost" in row_vals:
            is_others = True
            header_row_idx = r_idx
            break

    if is_raw_nj:
        for idx in range(header_row_idx + 1, len(df_raw)):
            sr_no = df_raw.iloc[idx, 0]
            if pd.isna(sr_no) or str(sr_no).strip().lower() == 'total':
                continue
            
            amc = df_raw.iloc[idx, 1]
            scheme = df_raw.iloc[idx, 2]
            if pd.isna(amc) or pd.isna(scheme) or str(amc).strip().lower() in ['', 'nan', 'none']:
                continue
                
            def clean_num(val):
                if pd.isna(val): return 0.0
                try: return float(str(val).replace(',', '').strip())
                except Exception: return 0.0

            nav = clean_num(df_raw.iloc[idx, 3])
            inv = clean_num(df_raw.iloc[idx, 9])
            eq_aum = clean_num(df_raw.iloc[idx, 10])
            debt_aum = clean_num(df_raw.iloc[idx, 11])
            hybrid_aum = clean_num(df_raw.iloc[idx, 12])
            total_aum = clean_num(df_raw.iloc[idx, 15])
            
            w_val = lookup_brokerage_weight(scheme, weight_map)
            
            rows.append({
                'Code': c_val,
                'AMC Name': str(amc).strip(),
                'Mutual Fund Scheme Name': str(scheme).strip(),
                'NAV (₹)': nav,
                'Invested Total (₹)': inv,
                'Current AUM Total (₹)': total_aum,
                'Equity AUM (₹)': eq_aum,
                'Debt AUM (₹)': debt_aum,
                'Hybrid AUM (₹)': hybrid_aum,
                'Brokerage Weight': w_val
            })
    elif is_others or header_row_idx is not None:
        for idx in range(header_row_idx + 1, len(df_raw)):
            amc = df_raw.iloc[idx, 0]
            scheme = df_raw.iloc[idx, 1]
            category = str(df_raw.iloc[idx, 2]).strip() if pd.notna(df_raw.iloc[idx, 2]) else ""

            if pd.isna(amc) or pd.isna(scheme) or str(amc).strip().lower() in ['', 'nan', 'none', 'amc name']:
                continue
            if str(df_raw.iloc[idx, 3]).strip().lower().startswith('total'):
                continue

            def clean_num(val):
                if pd.isna(val): return 0.0
                try: return float(str(val).replace(',', '').strip())
                except Exception: return 0.0

            nav = clean_num(df_raw.iloc[idx, 3])
            inv = clean_num(df_raw.iloc[idx, 4])
            total_aum = clean_num(df_raw.iloc[idx, 5])

            cat_lower = category.lower()
            s_lower = str(scheme).lower()

            eq_aum, debt_aum, hybrid_aum = 0.0, 0.0, 0.0
            if 'hybrid' in cat_lower or 'hybrid' in s_lower or 'silver' in cat_lower or 'gold' in cat_lower or 'fof' in cat_lower:
                if 'domestic-equity' in cat_lower or 'all cap' in s_lower:
                    eq_aum = total_aum
                elif 'domestic-hybrid' in cat_lower or 'aggressive hybrid' in s_lower or 'dynamic asset' in s_lower:
                    hybrid_aum = total_aum
                elif 'silver' in cat_lower or 'gold' in cat_lower:
                    hybrid_aum = total_aum
                else:
                    hybrid_aum = total_aum
            elif 'debt' in cat_lower or 'liquid' in cat_lower or 'bond' in cat_lower:
                debt_aum = total_aum
            else:
                eq_aum = total_aum

            w_val = lookup_brokerage_weight(scheme, weight_map)

            rows.append({
                'Code': c_val,
                'AMC Name': str(amc).strip(),
                'Mutual Fund Scheme Name': str(scheme).strip(),
                'NAV (₹)': nav,
                'Invested Total (₹)': inv,
                'Current AUM Total (₹)': total_aum,
                'Equity AUM (₹)': eq_aum,
                'Debt AUM (₹)': debt_aum,
                'Hybrid AUM (₹)': hybrid_aum,
                'Brokerage Weight': w_val
            })
    else:
        df_c = df_raw.copy()
        if 'Mutual Fund Scheme Name' in df_c.columns:
            df_c = df_c[df_c['Mutual Fund Scheme Name'] != 'Total Book']
            
        alias_map = {
            'AMC Name': ['amc name', 'amc', 'fund house', 'amc_name'],
            'Mutual Fund Scheme Name': ['mutual fund scheme name', 'scheme name', 'scheme', 'fund name', 'scheme_name'],
            'NAV (₹)': ['nav (₹)', 'nav(₹)', 'nav', 'current nav', 'latest nav'],
            'Invested Total (₹)': ['invested total (₹)', 'invested total', 'invested amount', 'purchase value', 'invested_total', 'inv. cost'],
            'Current AUM Total (₹)': ['current aum total (₹)', 'current aum total', 'current aum', 'aum(₹)', 'aum', 'total aum', 'market value', 'current value'],
            'Equity AUM (₹)': ['equity aum (₹)', 'equity aum', 'equity'],
            'Debt AUM (₹)': ['debt aum (₹)', 'debt aum', 'debt'],
            'Hybrid AUM (₹)': ['hybrid aum (₹)', 'hybrid aum', 'hybrid']
        }
        col_rename = {}
        for col in df_c.columns:
            col_clean = str(col).strip().lower()
            for target_k, aliases in alias_map.items():
                if col_clean in aliases:
                    col_rename[col] = target_k
                    break
        df_c = df_c.rename(columns=col_rename)

        for _, r in df_c.iterrows():
            scheme_name = str(r.get('Mutual Fund Scheme Name', '')).strip()
            if not scheme_name or scheme_name.lower() in ['nan', 'none', '', 'total', 'total book', 'scheme name']:
                continue
                
            amc_name = str(r.get('AMC Name', '')).strip()
            if not amc_name or amc_name.lower() in ['nan', 'none', '', 'amc name']:
                amc_name = scheme_name.split()[0] + " Mutual Fund"

            def clean_val(v):
                if pd.isna(v): return 0.0
                try: return float(str(v).replace(',', '').strip())
                except Exception: return 0.0

            nav = clean_val(r.get('NAV (₹)', 0.0))
            inv = clean_val(r.get('Invested Total (₹)', 0.0))
            aum = clean_val(r.get('Current AUM Total (₹)', 0.0))
            eq = clean_val(r.get('Equity AUM (₹)', 0.0))
            debt = clean_val(r.get('Debt AUM (₹)', 0.0))
            hyb = clean_val(r.get('Hybrid AUM (₹)', 0.0))

            if aum > 0 and (eq + debt + hyb) == 0:
                s_low = scheme_name.lower()
                if 'debt' in s_low or 'bond' in s_low or 'liquid' in s_low:
                    debt = aum
                elif 'hybrid' in s_low or 'balanced' in s_low or 'arbitrage' in s_low:
                    hyb = aum
                else:
                    eq = aum

            w_val = lookup_brokerage_weight(scheme_name, weight_map)

            rows.append({
                'Code': c_val,
                'AMC Name': amc_name,
                'Mutual Fund Scheme Name': scheme_name,
                'NAV (₹)': nav,
                'Invested Total (₹)': inv,
                'Current AUM Total (₹)': aum,
                'Equity AUM (₹)': eq,
                'Debt AUM (₹)': debt,
                'Hybrid AUM (₹)': hyb,
                'Brokerage Weight': w_val
            })

    return rows


def build_sheet3_from_aum_files(aum_files_input):
    """
    Safely handles dict or list input, parses AUM report DataFrames and extra sheets
    (aum_31241_Others -> appended under code 31241_ot, aum_43854_Others -> appended under code 43854_ot),
    and appends a single 'Total Book' summary row.
    """
    all_rows = []
    default_codes = ["31241", "19221", "43854", "72021"]
    processed_file_sheets = set()

    if isinstance(aum_files_input, list):
        items = []
        for idx, item in enumerate(aum_files_input):
            c_code = None
            if isinstance(item, pd.DataFrame) and 'Code' in item.columns:
                codes = item['Code'].dropna().astype(str).unique()
                if len(codes) > 0:
                    c_code = clean_int_string(codes[0])
            if not c_code or c_code.startswith("code_"):
                c_code = default_codes[idx] if idx < len(default_codes) else f"code_{idx+1}"
            items.append((c_code, item))
    elif isinstance(aum_files_input, dict):
        items = list(aum_files_input.items())
    else:
        items = []

    for code_str, raw_input in items:
        if isinstance(raw_input, str) and os.path.exists(raw_input):
            try:
                xls = pd.ExcelFile(raw_input)
                for sname in xls.sheet_names:
                    s_lower = sname.strip().lower()

                    if "31241_others" in s_lower or "31241_ot" in s_lower or "31241_other" in s_lower:
                        target_code = "31241_ot"
                    elif "43854_others" in s_lower or "43854_ot" in s_lower or "43854_other" in s_lower:
                        target_code = "43854_ot"
                    elif "31241" in s_lower:
                        target_code = "31241"
                    elif "43854" in s_lower:
                        target_code = "43854"
                    elif "19221" in s_lower:
                        target_code = "19221"
                    elif "72021" in s_lower:
                        target_code = "72021"
                    else:
                        target_code = code_str

                    df_sheet = pd.read_excel(raw_input, sheet_name=sname)
                    parsed_rows = parse_aum_dataframe(df_sheet, target_code)
                    all_rows.extend(parsed_rows)
                    processed_file_sheets.add(f"{os.path.basename(raw_input)}::{sname}")
            except Exception as e:
                print(f"Error reading AUM file {raw_input}: {e}")
        elif isinstance(raw_input, pd.DataFrame) and not raw_input.empty:
            parsed_rows = parse_aum_dataframe(raw_input, code_str)
            all_rows.extend(parsed_rows)

    check_dirs = [".", os.path.join(os.path.dirname(__file__), "temp_downloads")]
    additional_other_files = [
        ("31241_ot", ["aum_31241_Others.xlsx", "aum_31241_others.xlsx", "31241_Others.xlsx", "31241_others.xlsx"]),
        ("43854_ot", ["aum_43854_Others.xlsx", "aum_43854_others.xlsx", "43854_Others.xlsx", "43854_others.xlsx"])
    ]

    for target_code, fnames in additional_other_files:
        for cdir in check_dirs:
            for fn in fnames:
                fpath = os.path.join(cdir, fn)
                if os.path.exists(fpath):
                    try:
                        xls = pd.ExcelFile(fpath)
                        for sname in xls.sheet_names:
                            key = f"{os.path.basename(fpath)}::{sname}"
                            if key not in processed_file_sheets:
                                df_sheet = pd.read_excel(fpath, sheet_name=sname)
                                parsed_rows = parse_aum_dataframe(df_sheet, target_code)
                                all_rows.extend(parsed_rows)
                                processed_file_sheets.add(key)
                    except Exception as e:
                        print(f"Error reading additional file {fpath}: {e}")

    df_res = pd.DataFrame(all_rows, columns=SCHEME_MASTER_SCHEMA)

    if not df_res.empty:
        code_order = {31241.0: 1, '31241_ot': 2, 19221.0: 3, 43854.0: 4, '43854_ot': 5, 72021.0: 6}
        def get_sort_key(c):
            if c in code_order: return code_order[c]
            try:
                f_c = float(c)
                if f_c in code_order: return code_order[f_c]
            except Exception:
                pass
            return 99

        df_res['Sort_Order'] = df_res['Code'].map(get_sort_key)
        df_res = df_res.sort_values(by=['Sort_Order']).drop(columns=['Sort_Order']).reset_index(drop=True)

    # Append single Total Book summary row
    tot_row = {col: None for col in SCHEME_MASTER_SCHEMA}
    tot_row['Mutual Fund Scheme Name'] = "Total Book"
    tot_row['Invested Total (₹)'] = df_res['Invested Total (₹)'].sum() if not df_res.empty else 0
    tot_row['Current AUM Total (₹)'] = df_res['Current AUM Total (₹)'].sum() if not df_res.empty else 0
    tot_row['Equity AUM (₹)'] = df_res['Equity AUM (₹)'].sum() if not df_res.empty else 0
    tot_row['Debt AUM (₹)'] = df_res['Debt AUM (₹)'].sum() if not df_res.empty else 0
    tot_row['Hybrid AUM (₹)'] = df_res['Hybrid AUM (₹)'].sum() if not df_res.empty else 0
    tot_row['Brokerage Weight'] = None

    df_res = pd.concat([df_res, pd.DataFrame([tot_row])], ignore_index=True)
    return df_res
def purge_and_write_sheet(wb, sheet_name, df, expected_schema):
    """
    Completely deletes existing worksheet object to clear historical rows,
    re-creates the sheet at the exact tab index, and writes schema headers + fresh data.
    """
    sheet_index = None
    if sheet_name in wb.sheetnames:
        sheet_index = wb.sheetnames.index(sheet_name)
        del wb[sheet_name]

    if sheet_index is not None:
        ws = wb.create_sheet(title=sheet_name, index=sheet_index)
    else:
        ws = wb.create_sheet(title=sheet_name)

    ws.append(expected_schema)

    if not df.empty:
        df_out = df[expected_schema]
        for row in df_out.itertuples(index=False, name=None):
            clean_row = ["" if pd.isna(val) or val is None else val for val in row]
            ws.append(clean_row)


def update_master_sheets_from_all_codes(client_files_input, aum_files_input):
    """
    Only executed when feeds for all codes are ready.
    Constructs Sheet 2 and Sheet 3 and overwrites workbook.
    """
    try:
        df_clients_final = build_sheet2_from_client_files(client_files_input)
        df_schemes_final = build_sheet3_from_aum_files(aum_files_input)

        init_excel_ledger()
        with FILE_IO_LOCK:
            if is_valid_xlsx(EXCEL_FILE):
                wb = openpyxl.load_workbook(EXCEL_FILE)
            else:
                wb = openpyxl.Workbook()

            purge_and_write_sheet(wb, "2. Client AUM Master", df_clients_final, CLIENT_MASTER_SCHEMA)
            purge_and_write_sheet(wb, "3. Scheme Allocation Master", df_schemes_final, SCHEME_MASTER_SCHEMA)

            save_workbook_atomic(wb, EXCEL_FILE)
        sync_local_to_gdrive()

        st.cache_data.clear()
        return True

    except PermissionError:
        st.error("❌ **File Locked:** Close `Live_Wealth_Manager_Book.xlsx` in Excel and try again.")
        return False
    except Exception as e:
        st.error(f"❌ **Master Sheets Update Error:** {e}")
        return False


# -----------------------------------------------------------------------------
# 3. CLEAN MINIMAL SIDEBAR NAVIGATION & SYNC CONTROLS
# -----------------------------------------------------------------------------
current_user = st.session_state.get("username", "User")

st.sidebar.markdown("### Sahyog Financials")
st.sidebar.caption(f"v11.3 · {current_user}")

nav_options = ["Log Transaction", "Clients", "Ledger"]
if current_user.lower() in [u.lower() for u in ALLOWED_ANALYTICS_USERS]:
    nav_options.append("Analytics")

workspace = st.sidebar.radio("Workspace", nav_options, label_visibility="collapsed")

st.sidebar.markdown('<hr class="subtle-divider">', unsafe_allow_html=True)

if is_gdrive_configured() and is_gsheets_configured():
    st.sidebar.caption("🟢 Cloud sync: Drive + Sheets")
elif is_gdrive_configured():
    st.sidebar.caption("🟢 Cloud sync: Google Drive")
elif is_gsheets_configured():
    st.sidebar.caption("🟢 Cloud sync: Google Sheets")
else:
    st.sidebar.caption("🟡 Storage: Local Excel")

is_sync_user = current_user.lower() in [u.lower() for u in PRIMARY_SYNC_USERS]
if is_sync_user:
    try:
        from portal_scraper import (
            get_last_sync_status,
            record_sync_completed,
            fetch_all_portal_sheets,
            scan_downloaded_feed_files,
            is_playwright_available,
        )
        _portal_scraper_error = None
        _playwright_ready = is_playwright_available()
    except Exception as _ps_err:
        _portal_scraper_error = str(_ps_err)
        _playwright_ready = False

    with st.sidebar.expander("Portal Sync", expanded=False):
        if _portal_scraper_error:
            st.caption(f"Portal sync unavailable ({_portal_scraper_error}). Update portal_scraper.py to enable local merging.")
        else:
            sync_info = get_last_sync_status()
            last_sync_date_str = sync_info.get("last_sync_date")
            last_sync_time_str = sync_info.get("last_sync_time")

            already_synced_this_week = False
            days_since_sync = None

            if last_sync_date_str:
                try:
                    last_date = datetime.datetime.strptime(last_sync_date_str, "%Y-%m-%d").date()
                    days_since_sync = (datetime.date.today() - last_date).days
                    already_synced_this_week = (days_since_sync < 7)
                except Exception:
                    already_synced_this_week = False

            if already_synced_this_week:
                st.caption(f"Synced {days_since_sync}d ago · {last_sync_time_str}")
                force_sync = st.checkbox("Allow re-sync (<7 days)", value=False)
            else:
                st.caption(f"Last sync: {last_sync_time_str or 'Never'}")
                force_sync = True

            if not _playwright_ready:
                st.caption("Playwright not installed: Fetch disabled. Merge works with local files.")

            col_s1, col_s2 = st.columns(2)
            if col_s1.button(
                "Fetch",
                use_container_width=True,
                disabled=not _playwright_ready,
                help="Download latest portal sheets to temp_downloads/ (requires playwright)",
            ):
                if already_synced_this_week and not force_sync:
                    st.warning("Synced recently. Enable re-sync to fetch again.")
                else:
                    with st.spinner("Fetching reports..."):
                        try:
                            res = fetch_all_portal_sheets(headless=True)
                            ok_count = sum(1 for v in res.values() if v["client_ok"] or v["aum_ok"])
                            st.success(f"Fetched {ok_count} code(s).")
                        except Exception as e:
                            st.error(f"Fetch error: {e}")

            if col_s2.button("Merge", use_container_width=True, help="Merge temp_downloads/ & root files into Master Book"):
                with st.spinner("Merging workbook..."):
                    try:
                        c_files, a_files = scan_downloaded_feed_files()
                        if c_files or a_files:
                            if update_master_sheets_from_all_codes(c_files, a_files):
                                record_sync_completed()
                                st.success("Master sheets updated.")
                                st.rerun()
                            else:
                                st.error("Merge write failed.")
                        else:
                            st.warning("No feed files found.")
                    except Exception as e:
                        st.error(f"Merge error: {e}")

            if st.button(
                "Full Sync",
                use_container_width=True,
                disabled=not _playwright_ready,
                help="Fetch portal reports and merge into Master Book (requires playwright)",
            ):
                if already_synced_this_week and not force_sync:
                    st.warning("Updated within 7 days. Enable re-sync to overwrite.")
                else:
                    with st.spinner("Running full sync..."):
                        try:
                            fetch_all_portal_sheets(headless=True)
                            c_files, a_files = scan_downloaded_feed_files()
                            if c_files or a_files:
                                if update_master_sheets_from_all_codes(c_files, a_files):
                                    record_sync_completed()
                                    st.success("Full sync completed.")
                                    st.rerun()
                                else:
                                    st.error("Merge write failed.")
                            else:
                                st.warning("No data files found after fetch.")
                        except Exception as e:
                            st.error(f"Full sync error: {e}")

st.sidebar.markdown("")
if st.sidebar.button("Logout", use_container_width=True):
    st.session_state["authenticated"] = False
    st.session_state["username"] = None
    st.rerun()


def find_matching_code_index(raw_val, code_list):
    if pd.isna(raw_val) or not raw_val:
        return None
    val_clean = clean_int_string(raw_val)
    val_digits = "".join(filter(str.isdigit, val_clean))

    for idx, opt in enumerate(code_list):
        opt_digits = "".join(filter(str.isdigit, opt))
        if val_digits and opt_digits and val_digits == opt_digits:
            return idx
        if val_clean in opt or opt in str(raw_val):
            return idx
    return None


def validate_and_build_records(
    fund_entries,
    txn_date,
    final_name,
    ucc_folio,
    prod_code,
    stname_subbroker,
    top_up,
    payment_detail,
    bank_detail,
    remark,
    other_remarks,
    logged_by,
):
    """Validates multi-fund entries (incl. SIP Cancellation, Switch/Switch SIP, Units) and builds ledger rows."""
    if not final_name or final_name.strip() == "":
        return None, "Investor Name is required."

    records_to_save = []
    for idx, f_entry in enumerate(fund_entries, start=1):
        f_scheme = (f_entry.get("scheme") or "").strip()
        f_to_scheme = (f_entry.get("to_scheme") or "").strip()
        f_type = f_entry.get("type", "Purchase")
        f_amt = float(f_entry.get("amount") or 0.0)
        f_units = float(f_entry.get("units") or 0.0)
        f_from_date = format_date_val(f_entry.get("from_date"))
        f_to_date = format_date_val(f_entry.get("to_date"))
        f_exit = (f_entry.get("exit_load") or "").strip()

        t_upper = f_type.upper()
        is_sip_cancel = (t_upper == "SIP CANCELLATION")
        is_tenure = (not is_sip_cancel) and any(k in t_upper for k in ["SIP", "STP", "SWP", "SWITCH SIP"])
        is_switch = ("SWITCH" in t_upper)

        if not f_scheme:
            if f_amt > 0 or f_units > 0 or is_sip_cancel or is_switch or is_tenure:
                return None, f"Fund #{idx}: Select or enter a Scheme."
            continue

        if is_switch:
            if not f_to_scheme:
                return None, f"Fund #{idx} ({f_type}): To Scheme is required."
            if f_to_scheme.lower() == f_scheme.lower():
                return None, f"Fund #{idx} ({f_type}): To Scheme must differ from Source Scheme."

        if (not is_sip_cancel) and f_amt <= 0 and f_units <= 0:
            return None, f"Fund #{idx} ({f_scheme}): Enter Amount or Units greater than 0."

        if "PMS" in t_upper and "SUBSCRIPTION" in t_upper and 0 < f_amt < 5000000:
            return None, f"Fund #{idx}: Fresh PMS subscriptions must be at least ₹50,00,000."

        if is_tenure and (not f_from_date or not f_to_date):
            return None, f"Fund #{idx} ({f_type}): From and To dates are required."

        if f_from_date and f_to_date and f_to_date < f_from_date:
            return None, f"Fund #{idx} ({f_type}): To date ({f_to_date}) cannot precede From date ({f_from_date})."

        extra_tags = []
        if is_switch and f_to_scheme:
            save_scheme_val = f_to_scheme
            extra_tags.append(f"From: {f_scheme}")
        else:
            save_scheme_val = f_scheme

        if f_units > 0:
            extra_tags.append(f"Units: {f_units:.3f}")

        if (remark or "").strip():
            extra_tags.append(remark.strip())

        item_remark = " | ".join(extra_tags)

        records_to_save.append({
            "Date": str(txn_date),
            "Name": final_name.strip(),
            "Amount": f_amt,
            "Units": f_units if f_units > 0 else "",
            "Ucc / APP./FOLIO NO.": clean_int_string(ucc_folio),
            "SCHEME": save_scheme_val,
            "TYPE": f_type,
            "Top Up": top_up,
            "FROM": f_from_date,
            "TO": f_to_date,
            "PAYMENT DETAIL": payment_detail,
            "BANK DETAIL": bank_detail,
            "REMARK": item_remark,
            "Code": prod_code,
            "STNAME": stname_subbroker,
            "EXIT LOAD": f_exit,
            "Other Remarks": other_remarks,
            "Entry checked by": "",
            "Entry created by": logged_by,
            "Last edited by": "",
            "Last edit timestamp": "",
        })

    if not records_to_save:
        return None, "No valid fund entries found."

    return records_to_save, None


TRANSACTION_TYPES = [
    "Purchase",
    "Redemption",
    "SIP",
    "SIP Cancellation",
    "SWP",
    "STP",
    "Switch",
    "Switch SIP",
    "PMS Subscription",
    "PMS Top-Up",
    "PMS Redemption",
]


# -----------------------------------------------------------------------------
# TABLE FILTER & SAFE LEDGER MERGE HELPERS
# -----------------------------------------------------------------------------
def clean_filter_options(series, clean_codes=False):
    """Returns sorted unique non-empty display strings for multiselect filters."""
    if series is None or len(series) == 0:
        return []
    vals = []
    for v in series.dropna().tolist():
        s = clean_int_string(v) if clean_codes else str(v).strip()
        if s and s.lower() not in ["nan", "none"]:
            vals.append(s)
    return sorted(set(vals))


def reset_client_filters():
    for k in [
        "cf_search",
        "cf_codes",
        "cf_partners",
        "cf_tax",
        "cf_min_aum",
        "cf_max_aum",
        "cf_min_xirr",
        "cf_max_xirr",
    ]:
        if k in st.session_state:
            if k in ("cf_codes", "cf_partners", "cf_tax"):
                st.session_state[k] = []
            elif k == "cf_search":
                st.session_state[k] = ""
            else:
                st.session_state[k] = None


def reset_ledger_filters():
    for k in [
        "lf_search",
        "lf_types",
        "lf_codes",
        "lf_verified",
        "lf_date_from",
        "lf_date_to",
        "lf_min_amt",
        "lf_max_amt",
        "lf_platforms",
        "lf_payments",
        "lf_logged_by",
        "lf_checked_by",
    ]:
        if k in st.session_state:
            if k in ("lf_types", "lf_codes", "lf_platforms", "lf_payments", "lf_logged_by", "lf_checked_by"):
                st.session_state[k] = []
            elif k == "lf_search":
                st.session_state[k] = ""
            elif k == "lf_verified":
                st.session_state[k] = "All"
            else:
                st.session_state[k] = None


def filter_clients_df(
    df,
    search_text="",
    codes=None,
    partners=None,
    tax_statuses=None,
    min_aum=None,
    max_aum=None,
    min_xirr=None,
    max_xirr=None,
):
    """Applies combined search and attribute filters to the Clients master table."""
    if df is None or df.empty:
        return df.copy()

    mask = pd.Series(True, index=df.index)

    q = (search_text or "").strip().lower()
    if q:
        search_cols = [c for c in ["Investor Name", "Group Name", "PAN", "UCC", "Email Id", "Mobile No"] if c in df.columns]
        q_mask = pd.Series(False, index=df.index)
        for col in search_cols:
            col_s = df[col].apply(clean_int_string) if col in ("UCC", "Mobile No") else df[col].fillna("").astype(str)
            q_mask = q_mask | col_s.str.lower().str.contains(q, regex=False, na=False)
        mask = mask & q_mask

    if codes and "Code" in df.columns:
        code_norm = df["Code"].apply(clean_int_string)
        mask = mask & code_norm.isin(set(codes))

    if partners and "Partner/Employee" in df.columns:
        mask = mask & df["Partner/Employee"].fillna("").astype(str).str.strip().isin(set(partners))

    if tax_statuses and "Tax Status" in df.columns:
        mask = mask & df["Tax Status"].fillna("").astype(str).str.strip().isin(set(tax_statuses))

    if (min_aum is not None or max_aum is not None) and "Current Total AUM" in df.columns:
        aum_s = pd.to_numeric(df["Current Total AUM"], errors="coerce")
        if min_aum is not None:
            mask = mask & aum_s.notna() & (aum_s >= float(min_aum))
        if max_aum is not None:
            mask = mask & aum_s.notna() & (aum_s <= float(max_aum))

    if (min_xirr is not None or max_xirr is not None) and "Total XIRR (%)" in df.columns:
        xirr_s = pd.to_numeric(df["Total XIRR (%)"], errors="coerce")
        if min_xirr is not None:
            mask = mask & xirr_s.notna() & (xirr_s >= float(min_xirr))
        if max_xirr is not None:
            mask = mask & xirr_s.notna() & (xirr_s <= float(max_xirr))

    return df.loc[mask].copy()


def filter_ledger_df(
    df,
    search_text="",
    txn_types=None,
    codes=None,
    verified_state="All",
    date_from=None,
    date_to=None,
    platforms=None,
    payments=None,
    logged_by=None,
    checked_by=None,
    min_amt=None,
    max_amt=None,
):
    """Applies combined search and attribute filters to the Transaction Ledger while preserving original indices."""
    if df is None or df.empty:
        return df.copy()

    mask = pd.Series(True, index=df.index)

    q = (search_text or "").strip().lower()
    if q:
        search_cols = [c for c in ["Name", "SCHEME", "Ucc / APP./FOLIO NO.", "REMARK", "Other Remarks", "BANK DETAIL"] if c in df.columns]
        q_mask = pd.Series(False, index=df.index)
        for col in search_cols:
            col_s = df[col].apply(clean_int_string) if col == "Ucc / APP./FOLIO NO." else df[col].fillna("").astype(str)
            q_mask = q_mask | col_s.str.lower().str.contains(q, regex=False, na=False)
        mask = mask & q_mask

    if txn_types and "TYPE" in df.columns:
        mask = mask & df["TYPE"].fillna("").astype(str).str.strip().isin(set(txn_types))

    if codes and "Code" in df.columns:
        mask = mask & df["Code"].apply(clean_int_string).isin(set(codes))

    if verified_state in ("Verified", "Unverified") and "Entry checked by" in df.columns:
        is_verified = df["Entry checked by"].apply(lambda x: bool(pd.notna(x) and str(x).strip() != ""))
        mask = mask & (is_verified if verified_state == "Verified" else ~is_verified)

    if (date_from is not None or date_to is not None) and "Date" in df.columns:
        parsed_dates = pd.to_datetime(df["Date"], errors="coerce").dt.date
        if date_from is not None:
            mask = mask & parsed_dates.notna() & (parsed_dates >= date_from)
        if date_to is not None:
            mask = mask & parsed_dates.notna() & (parsed_dates <= date_to)

    if platforms and "STNAME" in df.columns:
        mask = mask & df["STNAME"].fillna("").astype(str).str.strip().isin(set(platforms))

    if payments and "PAYMENT DETAIL" in df.columns:
        mask = mask & df["PAYMENT DETAIL"].fillna("").astype(str).str.strip().isin(set(payments))

    if logged_by and "Entry created by" in df.columns:
        mask = mask & df["Entry created by"].fillna("").astype(str).str.strip().isin(set(logged_by))

    if checked_by and "Entry checked by" in df.columns:
        mask = mask & df["Entry checked by"].fillna("").astype(str).str.strip().isin(set(checked_by))

    if (min_amt is not None or max_amt is not None) and "Amount" in df.columns:
        amt_s = pd.to_numeric(df["Amount"], errors="coerce")
        if min_amt is not None:
            mask = mask & amt_s.notna() & (amt_s >= float(min_amt))
        if max_amt is not None:
            mask = mask & amt_s.notna() & (amt_s <= float(max_amt))

    return df.loc[mask].copy()


def _normalize_cell_for_compare(val, col_name):
    """Normalizes a cell value for accurate edit detection."""
    if col_name == "Amount":
        num = pd.to_numeric(val, errors="coerce")
        if pd.isna(num):
            return ""
        return f"{float(num):.6f}"
    if col_name == "Ucc / APP./FOLIO NO.":
        return clean_int_string(val)
    if pd.isna(val) or val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("nan", "none") else s


def merge_ledger_edits(df_full, edited_df, filtered_indices, current_user, current_time, is_filtered=False):
    """
    Safely applies edits and Verified checkbox changes from st.data_editor back onto df_full.
    When is_filtered=True, unfiltered rows are preserved untouched and row alignment uses positional order.
    """
    data_cols = [c for c in edited_df.columns if c != "Verified"]

    if not is_filtered:
        result_df = edited_df.copy()
        for c in result_df.columns:
            if c not in ("Amount", "Verified"):
                result_df[c] = result_df[c].astype(object)

        for idx in result_df.index:
            is_ticked = bool(result_df.loc[idx, "Verified"])
            orig_checked = df_full.loc[idx, "Entry checked by"] if idx in df_full.index else ""

            if is_ticked and (pd.isna(orig_checked) or str(orig_checked).strip() == ""):
                result_df.at[idx, "Entry checked by"] = current_user
            elif not is_ticked:
                result_df.at[idx, "Entry checked by"] = ""

            if idx in df_full.index:
                row_orig = [_normalize_cell_for_compare(df_full.loc[idx, c], c) for c in data_cols]
                row_edit = [_normalize_cell_for_compare(result_df.loc[idx, c], c) for c in data_cols]
                if row_orig != row_edit:
                    result_df.at[idx, "Last edited by"] = current_user
                    result_df.at[idx, "Last edit timestamp"] = current_time

        return result_df.drop(columns=["Verified"])

    # Filtered mode: num_rows="fixed", so edited_df aligns 1-to-1 positionally with filtered_indices
    result_df = df_full.copy()
    for c in data_cols:
        if c != "Amount":
            result_df[c] = result_df[c].astype(object)

    for pos, orig_idx in enumerate(filtered_indices):
        edit_row = edited_df.iloc[pos]
        is_ticked = bool(edit_row["Verified"])
        orig_checked = df_full.loc[orig_idx, "Entry checked by"]

        new_checked = orig_checked
        if is_ticked and (pd.isna(orig_checked) or str(orig_checked).strip() == ""):
            new_checked = current_user
        elif not is_ticked:
            new_checked = ""

        row_orig = [_normalize_cell_for_compare(df_full.loc[orig_idx, c], c) for c in data_cols]
        row_edit = [
            _normalize_cell_for_compare(new_checked if c == "Entry checked by" else edit_row[c], c)
            for c in data_cols
        ]

        for c in data_cols:
            val_to_write = new_checked if c == "Entry checked by" else edit_row[c]
            result_df.at[orig_idx, c] = val_to_write

        if row_orig != row_edit:
            result_df.at[orig_idx, "Last edited by"] = current_user
            result_df.at[orig_idx, "Last edit timestamp"] = current_time

    return result_df


# -----------------------------------------------------------------------------
# MODULE 1: LOG TRANSACTION (CLEAN, MINIMAL MULTI-FUND FORM)
# -----------------------------------------------------------------------------
if workspace == "Log Transaction":
    st.subheader("Log Transaction")

    code_list = ["NJ-31241", "NJ-19221", "NJ-43854", "NJ-72021", "ARN-274672"]
    payment_options = ["ACH", "Netbanking", "Cheque", "UPI"]

    top_c1, top_c2 = st.columns([3.5, 1])
    with top_c1:
        client_select = st.selectbox(
            "Existing Investor (optional autofill)",
            ["-- New / Custom --"] + client_options,
            key="autofill_client_selector",
        )
    with top_c2:
        num_funds = st.number_input("Funds", min_value=1, max_value=10, value=1, step=1)

    autofill_name = ""
    autofill_ucc = ""
    autofill_code_idx = 0
    autofill_bank = ""
    autofill_payment = "ACH"

    if client_select != "-- New / Custom --":
        autofill_name = client_select

        if not df_master_clients.empty:
            matches = df_master_clients[df_master_clients['Investor Name'] == client_select]
            if not matches.empty:
                c_row = matches.iloc[0]
                if 'UCC' in c_row and pd.notna(c_row['UCC']):
                    autofill_ucc = clean_int_string(c_row['UCC'])
                if 'Code' in c_row and pd.notna(c_row['Code']):
                    matched_idx = find_matching_code_index(c_row['Code'], code_list)
                    if matched_idx is not None:
                        autofill_code_idx = matched_idx

        if not df_ledger.empty:
            past_txns = df_ledger[df_ledger['Name'] == client_select]
            if not past_txns.empty:
                last_txn = past_txns.iloc[-1]
                if pd.notna(last_txn.get('BANK DETAIL')) and str(last_txn.get('BANK DETAIL')).strip():
                    autofill_bank = str(last_txn.get('BANK DETAIL'))
                if pd.notna(last_txn.get('PAYMENT DETAIL')) and str(last_txn.get('PAYMENT DETAIL')).strip() in payment_options:
                    autofill_payment = str(last_txn.get('PAYMENT DETAIL'))
                if not autofill_ucc and pd.notna(last_txn.get('Ucc / APP./FOLIO NO.')):
                    autofill_ucc = clean_int_string(last_txn.get('Ucc / APP./FOLIO NO.'))
                if autofill_code_idx == 0 and pd.notna(last_txn.get('Code')):
                    matched_idx = find_matching_code_index(last_txn.get('Code'), code_list)
                    if matched_idx is not None:
                        autofill_code_idx = matched_idx

        autofill_bits = [b for b in [f"UCC {autofill_ucc}" if autofill_ucc else "", code_list[autofill_code_idx]] if b]
        st.caption(f"Autofilled: {' · '.join(autofill_bits)}")

    with st.form("multi_fund_persistent_form", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns([1.1, 1.8, 1.1, 1.0])
        txn_date = c1.date_input("Date", datetime.date.today())
        final_name = c2.text_input("Investor Name *", value=autofill_name)
        ucc_folio = c3.text_input("UCC / Folio", value=autofill_ucc)
        prod_code = c4.selectbox("Code", code_list, index=autofill_code_idx)

        b1, b2, b3, b4 = st.columns([1.0, 1.0, 2.0, 1.0])
        stname_subbroker = b1.selectbox("Platform", ["NJ", "MFU"])
        pay_idx = payment_options.index(autofill_payment) if autofill_payment in payment_options else 0
        payment_detail = b2.selectbox("Payment", payment_options, index=pay_idx)
        bank_detail = b3.text_input("Bank Detail", value=autofill_bank)
        top_up = b4.selectbox("Top Up", ["No", "Yes"])

        st.markdown('<hr class="subtle-divider">', unsafe_allow_html=True)

        fund_entries = []
        for i in range(1, int(num_funds) + 1):
            if num_funds > 1:
                st.caption(f"Fund {i}")

            r1_c1, r1_c2, r1_c3, r1_c4 = st.columns([1.4, 2.5, 1.1, 1.0])
            txn_type = r1_c1.selectbox(
                "Type *",
                TRANSACTION_TYPES,
                key=f"type_{i}",
                help="From/To dates are required for SIP, SWP, STP, and Switch SIP (optional for SIP Cancellation).",
            )
            scheme_select = r1_c2.selectbox(
                "Scheme *",
                ["-- Select --"] + scheme_options,
                key=f"scheme_sel_{i}",
                help="Source scheme for Switch / Switch SIP; primary scheme for all other orders.",
            )
            txn_amount = r1_c3.number_input(
                "Amount (₹)",
                min_value=0.0,
                value=None,
                step=1000.0,
                placeholder="0",
                key=f"amt_{i}",
            )
            txn_units = r1_c4.number_input(
                "Units",
                min_value=0.0,
                value=None,
                step=0.001,
                format="%.3f",
                placeholder="0.000",
                key=f"units_{i}",
            )

            r2_c1, r2_c2, r2_c3 = st.columns([1.2, 1.2, 2.6])
            from_date = r2_c1.date_input(
                "From Date",
                value=None,
                key=f"from_dt_{i}",
                help="Required for SIP, SWP, STP, Switch SIP. Optional for SIP Cancellation.",
            )
            to_date = r2_c2.date_input(
                "To Date",
                value=None,
                key=f"to_dt_{i}",
                help="Required for SIP, SWP, STP, Switch SIP. Optional for SIP Cancellation.",
            )
            to_scheme_select = r2_c3.selectbox(
                "To Scheme (Switch only)",
                ["-- Select --"] + scheme_options,
                key=f"to_scheme_sel_{i}",
                help="Required only for Switch / Switch SIP. Saved in SCHEME column; source goes to REMARK.",
            )

            with st.expander("Custom scheme or exit load", expanded=False):
                ex1, ex2, ex3 = st.columns([2, 2, 1])
                scheme_custom = ex1.text_input("Custom Scheme", key=f"scheme_cust_{i}", help="Overrides Scheme dropdown if filled.")
                to_scheme_custom = ex2.text_input("Custom To Scheme", key=f"to_scheme_cust_{i}", help="Overrides To Scheme dropdown if filled.")
                exit_load_val = ex3.text_input("Exit Load", placeholder="e.g. 1%", key=f"exit_load_{i}")

            final_scheme = scheme_custom.strip() if scheme_custom.strip() else ("" if scheme_select == "-- Select --" else scheme_select)
            final_to_scheme = to_scheme_custom.strip() if to_scheme_custom.strip() else ("" if to_scheme_select == "-- Select --" else to_scheme_select)

            fund_entries.append({
                "scheme": final_scheme,
                "to_scheme": final_to_scheme,
                "type": txn_type,
                "amount": txn_amount,
                "units": txn_units,
                "from_date": from_date,
                "to_date": to_date,
                "exit_load": exit_load_val,
            })

            if i < int(num_funds):
                st.markdown('<hr class="subtle-divider">', unsafe_allow_html=True)

        m1, m2, m3 = st.columns([1.8, 1.8, 1.0])
        remark = m1.text_input("Remark")
        other_remarks = m2.text_input("Other Remarks")
        logged_by = m3.text_input("Logged by", value=current_user)

        submit_label = "Save Transaction" if int(num_funds) == 1 else f"Save {int(num_funds)} Transactions"
        submit = st.form_submit_button(
            submit_label,
            type="primary",
            use_container_width=True,
            help="Entry checked by starts blank until verified in Ledger.",
        )

        if submit:
            records_to_save, err_msg = validate_and_build_records(
                fund_entries=fund_entries,
                txn_date=txn_date,
                final_name=final_name,
                ucc_folio=ucc_folio,
                prod_code=prod_code,
                stname_subbroker=stname_subbroker,
                top_up=top_up,
                payment_detail=payment_detail,
                bank_detail=bank_detail,
                remark=remark,
                other_remarks=other_remarks,
                logged_by=logged_by,
            )
            if err_msg:
                st.error(err_msg)
            else:
                was_gs = save_transaction_records(records_to_save)
                dest = "Google Sheets & workbook" if was_gs else "workbook & Google Drive"
                st.success(f"Saved {len(records_to_save)} transaction(s) to {dest}.")
                st.rerun()


# -----------------------------------------------------------------------------
# MODULE 2: CLIENTS LOOKUP
# -----------------------------------------------------------------------------
elif workspace == "Clients":
    st.subheader("Clients")

    if df_master_clients.empty:
        st.info("No client data loaded.")
    else:
        code_opts = clean_filter_options(df_master_clients["Code"], clean_codes=True) if "Code" in df_master_clients.columns else []
        partner_opts = clean_filter_options(df_master_clients["Partner/Employee"]) if "Partner/Employee" in df_master_clients.columns else []
        tax_opts = clean_filter_options(df_master_clients["Tax Status"]) if "Tax Status" in df_master_clients.columns else []

        f1, f2, f3, f4 = st.columns([2.0, 1.0, 1.2, 1.0])
        c_search = f1.text_input("Search", placeholder="Name, group, PAN, UCC, email, mobile", key="cf_search")
        c_codes = f2.multiselect("Code", code_opts, key="cf_codes")
        c_partners = f3.multiselect("Partner / Employee", partner_opts, key="cf_partners")
        c_tax = f4.multiselect("Tax Status", tax_opts, key="cf_tax")

        with st.expander("More filters", expanded=False):
            mf1, mf2, mf3, mf4 = st.columns(4)
            c_min_aum = mf1.number_input("Min AUM (₹)", min_value=0.0, value=None, step=100000.0, placeholder="Any", key="cf_min_aum")
            c_max_aum = mf2.number_input("Max AUM (₹)", min_value=0.0, value=None, step=100000.0, placeholder="Any", key="cf_max_aum")
            c_min_xirr = mf3.number_input("Min XIRR (%)", value=None, step=1.0, placeholder="Any", key="cf_min_xirr")
            c_max_xirr = mf4.number_input("Max XIRR (%)", value=None, step=1.0, placeholder="Any", key="cf_max_xirr")

        filtered_df = filter_clients_df(
            df_master_clients,
            search_text=c_search,
            codes=c_codes,
            partners=c_partners,
            tax_statuses=c_tax,
            min_aum=c_min_aum,
            max_aum=c_max_aum,
            min_xirr=c_min_xirr,
            max_xirr=c_max_xirr,
        )

        clients_filtered = any([
            bool(c_search.strip()),
            bool(c_codes),
            bool(c_partners),
            bool(c_tax),
            c_min_aum is not None,
            c_max_aum is not None,
            c_min_xirr is not None,
            c_max_xirr is not None,
        ])

        meta_l, meta_r = st.columns([4.5, 1])
        if clients_filtered:
            meta_l.caption(f"{len(filtered_df)} of {len(df_master_clients)} client(s)")
            meta_r.button("Reset filters", on_click=reset_client_filters, use_container_width=True)
        else:
            meta_l.caption(f"{len(filtered_df)} client(s)")

        st.dataframe(filtered_df, use_container_width=True, hide_index=True)

        if len(filtered_df) == 1:
            row = filtered_df.iloc[0]
            aum_val = pd.to_numeric(row.get('Current Total AUM'), errors='coerce')
            xirr_val = pd.to_numeric(row.get('Total XIRR (%)'), errors='coerce')

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Investor", str(row['Investor Name']))
            c2.metric("Current AUM", f"₹{0 if pd.isna(aum_val) else aum_val:,.0f}")
            c3.metric("XIRR", "N/A" if pd.isna(xirr_val) else f"{xirr_val:.2f}%")
            c4.metric("Tax Status", str(row['Tax Status']))

            labels = ['Equity', 'Debt', 'Hybrid']
            vals = [
                0 if pd.isna(pd.to_numeric(row.get('Current Equity AUM'), errors='coerce')) else float(pd.to_numeric(row.get('Current Equity AUM'), errors='coerce')),
                0 if pd.isna(pd.to_numeric(row.get('Current Debt AUM'), errors='coerce')) else float(pd.to_numeric(row.get('Current Debt AUM'), errors='coerce')),
                0 if pd.isna(pd.to_numeric(row.get('Current Hybrid AUM'), errors='coerce')) else float(pd.to_numeric(row.get('Current Hybrid AUM'), errors='coerce')),
            ]
            if sum(vals) > 0:
                fig_ind = px.pie(
                    names=labels,
                    values=vals,
                    hole=0.5,
                    color_discrete_sequence=['#1F4E79', '#5B8FB9', '#CBD5E1'],
                )
                fig_ind.update_layout(height=280, margin=dict(t=10, b=10, l=10, r=10))
                st.plotly_chart(fig_ind, use_container_width=True)


# -----------------------------------------------------------------------------
# MODULE 3: TRANSACTION LEDGER
# -----------------------------------------------------------------------------
elif workspace == "Ledger":
    st.subheader("Transaction Ledger")

    if df_ledger.empty:
        st.info("No transactions logged yet.")
    else:
        df_ledger_full = df_ledger.copy().reset_index(drop=True)

        type_opts = clean_filter_options(df_ledger_full["TYPE"]) if "TYPE" in df_ledger_full.columns else []
        code_opts = clean_filter_options(df_ledger_full["Code"], clean_codes=True) if "Code" in df_ledger_full.columns else []
        platform_opts = clean_filter_options(df_ledger_full["STNAME"]) if "STNAME" in df_ledger_full.columns else []
        payment_opts = clean_filter_options(df_ledger_full["PAYMENT DETAIL"]) if "PAYMENT DETAIL" in df_ledger_full.columns else []
        logged_opts = clean_filter_options(df_ledger_full["Entry created by"]) if "Entry created by" in df_ledger_full.columns else []
        checked_opts = clean_filter_options(df_ledger_full["Entry checked by"]) if "Entry checked by" in df_ledger_full.columns else []

        lf1, lf2, lf3, lf4 = st.columns([2.0, 1.2, 1.0, 0.9])
        l_search = lf1.text_input("Search", placeholder="Investor, scheme, folio, bank, remark", key="lf_search")
        l_types = lf2.multiselect("Type", type_opts, key="lf_types")
        l_codes = lf3.multiselect("Code", code_opts, key="lf_codes")
        l_verified = lf4.selectbox("Verified", ["All", "Verified", "Unverified"], key="lf_verified")

        with st.expander("More filters", expanded=False):
            dr1, dr2, dr3, dr4 = st.columns(4)
            l_date_from = dr1.date_input("Date From", value=None, key="lf_date_from")
            l_date_to = dr2.date_input("Date To", value=None, key="lf_date_to")
            l_min_amt = dr3.number_input("Min Amount (₹)", min_value=0.0, value=None, step=1000.0, placeholder="Any", key="lf_min_amt")
            l_max_amt = dr4.number_input("Max Amount (₹)", min_value=0.0, value=None, step=1000.0, placeholder="Any", key="lf_max_amt")

            ex1, ex2, ex3, ex4 = st.columns(4)
            l_platforms = ex1.multiselect("Platform", platform_opts, key="lf_platforms")
            l_payments = ex2.multiselect("Payment", payment_opts, key="lf_payments")
            l_logged_by = ex3.multiselect("Logged by", logged_opts, key="lf_logged_by")
            l_checked_by = ex4.multiselect("Checked by", checked_opts, key="lf_checked_by")

        filtered_ledger = filter_ledger_df(
            df_ledger_full,
            search_text=l_search,
            txn_types=l_types,
            codes=l_codes,
            verified_state=l_verified,
            date_from=l_date_from,
            date_to=l_date_to,
            platforms=l_platforms,
            payments=l_payments,
            logged_by=l_logged_by,
            checked_by=l_checked_by,
            min_amt=l_min_amt,
            max_amt=l_max_amt,
        )

        ledger_is_filtered = any([
            bool(l_search.strip()),
            bool(l_types),
            bool(l_codes),
            l_verified != "All",
            l_date_from is not None,
            l_date_to is not None,
            l_min_amt is not None,
            l_max_amt is not None,
            bool(l_platforms),
            bool(l_payments),
            bool(l_logged_by),
            bool(l_checked_by),
        ])

        total_rows = len(df_ledger_full)
        filt_rows = len(filtered_ledger)
        filt_volume = pd.to_numeric(filtered_ledger["Amount"], errors="coerce").fillna(0).sum() if filt_rows > 0 else 0.0
        filt_checked = filtered_ledger["Entry checked by"].apply(lambda x: bool(pd.notna(x) and str(x).strip() != "")).sum() if filt_rows > 0 else 0

        col1, col2, col3 = st.columns(3)
        col1.metric("Entries", f"{filt_rows} / {total_rows}" if ledger_is_filtered else f"{total_rows}")
        col2.metric("Volume", f"₹{filt_volume:,.2f}")
        col3.metric("Verified", f"{filt_checked} / {filt_rows}")

        meta_l, meta_r = st.columns([4.5, 1])
        if ledger_is_filtered:
            meta_l.caption(f"Filtered view ({filt_rows} of {total_rows}). Edits & Verified ticks save safely to the full ledger; reset filters to add/delete rows.")
            meta_r.button("Reset filters", on_click=reset_ledger_filters, use_container_width=True)
        else:
            meta_l.caption(f"Tick Verified to mark checked as {current_user}, edit cells directly, then save.")

        if filtered_ledger.empty:
            st.info("No matching ledger entries for the selected filters.")
        else:
            filtered_indices = list(filtered_ledger.index)
            df_ledger_display = filtered_ledger.copy()
            for c in df_ledger_display.columns:
                if c == "Ucc / APP./FOLIO NO.":
                    df_ledger_display[c] = df_ledger_display[c].apply(clean_int_string)
                elif c not in ["Amount", "Date"]:
                    df_ledger_display[c] = df_ledger_display[c].astype(str).replace(["nan", "NaN", "None"], "")

            df_ledger_display.insert(
                0,
                "Verified",
                df_ledger_display["Entry checked by"].apply(lambda x: bool(pd.notna(x) and str(x).strip() != "")),
            )

            filter_sig = hashlib.md5(
                repr((
                    l_search.strip().lower(),
                    tuple(l_types),
                    tuple(l_codes),
                    l_verified,
                    str(l_date_from),
                    str(l_date_to),
                    str(l_min_amt),
                    str(l_max_amt),
                    tuple(l_platforms),
                    tuple(l_payments),
                    tuple(l_logged_by),
                    tuple(l_checked_by),
                )).encode("utf-8")
            ).hexdigest()[:10]

            editor_key = f"master_ledger_editor_{filter_sig}" if ledger_is_filtered else "master_ledger_editor_all"

            edited_df = st.data_editor(
                df_ledger_display,
                use_container_width=True,
                num_rows="fixed" if ledger_is_filtered else "dynamic",
                column_config={
                    "Verified": st.column_config.CheckboxColumn(
                        "Verified",
                        help="Mark entry as verified",
                        default=False,
                    )
                },
                key=editor_key,
            )

            if st.button("Save Changes", type="primary"):
                current_time = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                final_save_df = merge_ledger_edits(
                    df_full=df_ledger_full,
                    edited_df=edited_df,
                    filtered_indices=filtered_indices,
                    current_user=current_user,
                    current_time=current_time,
                    is_filtered=ledger_is_filtered,
                )
                was_gs = overwrite_ledger_database(final_save_df)
                dest = "Google Sheets" if was_gs else "workbook"
                st.success(f"Ledger saved to {dest}.")
                st.rerun()


# -----------------------------------------------------------------------------
# MODULE 4: ANALYTICS (CLEAN, DECLUTTERED LAYOUT)
# -----------------------------------------------------------------------------
elif workspace == "Analytics":
    st.subheader("Analytics")

    if df_master_clients.empty or df_master_schemes.empty:
        st.error("Master sheets are missing from the workbook.")
    else:
        tab1, tab_schemes, tab2, tab3, tab4, tab5, tab6 = st.tabs([
            "Overview",
            "Schemes",
            "Rationalization",
            "Codes",
            "Team",
            "Segments",
            "AMCs",
        ])

        total_aum_base = df_master_schemes['Current AUM Total (₹)'].sum()
        equity_base = df_master_schemes['Equity AUM (₹)'].sum()
        hybrid_base = df_master_schemes['Hybrid AUM (₹)'].sum()
        debt_base = df_master_schemes['Debt AUM (₹)'].sum()
        total_client_aum_base = df_master_clients['Current Total AUM'].sum()

        # --- TAB 1: OVERVIEW ---
        with tab1:
            c1, c2, c3, c4 = st.columns(4)
            avg_ticket = total_aum_base / len(df_master_clients) if len(df_master_clients) > 0 else 0
            c1.metric("Total AUM", f"₹{total_aum_base:,.0f}")
            c2.metric("Investors", f"{len(df_master_clients)}")
            c3.metric("Schemes", f"{len(df_master_schemes)}")
            c4.metric("Avg Ticket", f"₹{avg_ticket:,.0f}")

            ch_col1, ch_col2 = st.columns(2)
            with ch_col1:
                st.caption("Top 10 Investors by AUM")
                top10_c = df_master_clients.sort_values(by='Current Total AUM', ascending=False).head(10)
                fig1 = px.bar(top10_c, x='Current Total AUM', y='Investor Name', orientation='h', color_discrete_sequence=['#1F4E79'])
                fig1.update_layout(yaxis={'categoryorder': 'total ascending'}, height=340, margin=dict(t=10, b=20, l=10, r=10))
                st.plotly_chart(fig1, use_container_width=True)
            with ch_col2:
                st.caption("Asset Allocation")
                fig2 = px.pie(
                    names=['Equity', 'Hybrid', 'Debt'],
                    values=[equity_base, hybrid_base, debt_base],
                    hole=0.5,
                    color_discrete_sequence=['#1F4E79', '#5B8FB9', '#CBD5E1'],
                )
                fig2.update_layout(height=340, margin=dict(t=10, b=20, l=10, r=10))
                st.plotly_chart(fig2, use_container_width=True)

            def xirr_bracket(val):
                if pd.isna(val): return "N/A"
                if val >= 15: return "Above 15%"
                elif val >= 10: return "10% – 15%"
                elif val >= 5: return "5% – 10%"
                elif val >= 0: return "0% – 5%"
                else: return "Below 0%"

            df_c_copy = df_master_clients.copy()
            df_c_copy['XIRR Bracket'] = df_c_copy['Total XIRR (%)'].apply(xirr_bracket)
            xirr_dist = df_c_copy.groupby('XIRR Bracket').agg(
                Accounts=('Investor Name', 'count'),
                Combined_AUM=('Current Total AUM', 'sum'),
            ).reset_index()
            xirr_dist['AUM Share %'] = (xirr_dist['Combined_AUM'] / (total_client_aum_base if total_client_aum_base > 0 else 1)) * 100

            with st.expander("XIRR Distribution", expanded=False):
                st.dataframe(
                    xirr_dist.style.format({
                        "Combined_AUM": "₹{:,.0f}",
                        "Accounts": "{:,.0f}",
                        "AUM Share %": "{:.2f}%",
                    }),
                    use_container_width=True,
                    hide_index=True,
                )

        # --- TAB 2: SCHEMES EXPLORER ---
        with tab_schemes:
            df_s_explorer = df_master_schemes[df_master_schemes['Mutual Fund Scheme Name'] != 'Total Book'].copy()

            if 'Brokerage Weight' not in df_s_explorer.columns:
                df_s_explorer['Brokerage Weight'] = 1.0
            df_s_explorer['Brokerage Weight'] = df_s_explorer['Brokerage Weight'].fillna(1.0)

            df_s_explorer['Unrealized Gain (₹)'] = df_s_explorer['Current AUM Total (₹)'] - df_s_explorer['Invested Total (₹)']
            df_s_explorer['Absolute Return (%)'] = np.where(
                df_s_explorer['Invested Total (₹)'] > 0,
                (df_s_explorer['Unrealized Gain (₹)'] / df_s_explorer['Invested Total (₹)']) * 100,
                0.0,
            )
            df_s_explorer['Weighted AUM (₹)'] = df_s_explorer['Current AUM Total (₹)'] * df_s_explorer['Brokerage Weight']
            df_s_explorer['Code_Str'] = df_s_explorer['Code'].apply(clean_int_string)

            def detect_asset_class(r):
                eq = r.get('Equity AUM (₹)', 0)
                debt = r.get('Debt AUM (₹)', 0)
                hyb = r.get('Hybrid AUM (₹)', 0)
                if hyb > 0 and hyb >= eq and hyb >= debt: return "Hybrid"
                if debt > 0 and debt >= eq and debt >= hyb: return "Debt"
                return "Equity"

            df_s_explorer['Asset Class'] = df_s_explorer.apply(detect_asset_class, axis=1)

            def detect_quadrant(r):
                aum = r.get('Current AUM Total (₹)', 0)
                ret = r.get('Absolute Return (%)', 0)
                if aum >= 10000000 and ret >= 10: return "Core Stars"
                elif aum >= 10000000 and ret < 10: return "Underperformers"
                elif aum < 10000000 and ret >= 10: return "Growth Opportunities"
                else: return "Tail Holdings"

            df_s_explorer['Performance Quadrant'] = df_s_explorer.apply(detect_quadrant, axis=1)

            def detect_yield_band(w):
                if w < 0.70: return "Low (< 0.70x)"
                elif w < 0.90: return "Moderate (0.70x – 0.90x)"
                elif w <= 1.10: return "Benchmark (0.90x – 1.10x)"
                else: return "Premium (> 1.10x)"

            df_s_explorer['Yield Band'] = df_s_explorer['Brokerage Weight'].apply(detect_yield_band)

            max_w_val = float(df_s_explorer['Brokerage Weight'].max()) if not df_s_explorer.empty else 1.0
            slider_max = max(2.5, round(max_w_val, 1))

            with st.expander("Filters", expanded=False):
                f_col1, f_col2, f_col3, f_col4 = st.columns(4)
                selected_amcs = f_col1.multiselect("AMC", sorted(df_s_explorer['AMC Name'].dropna().unique().tolist()), default=[])
                selected_codes = f_col2.multiselect("Code", sorted(df_s_explorer['Code_Str'].dropna().unique().tolist()), default=[])
                selected_asset_class = f_col3.selectbox("Asset Class", ["All", "Equity", "Hybrid", "Debt"])
                scheme_search = f_col4.text_input("Keyword", value="", placeholder="e.g. Flexi, Midcap")

                sf_col1, sf_col2, sf_col3 = st.columns(3)
                weight_range = sf_col1.slider("Brokerage Weight", min_value=0.0, max_value=slider_max, value=(0.0, slider_max), step=0.1)
                aum_filter = sf_col2.selectbox("AUM Bracket", ["All", "≥ ₹1 Cr", "₹50L – ₹1 Cr", "₹10L – ₹50L", "< ₹10L", "< ₹2L"])
                quadrant_filter = sf_col3.selectbox("Quadrant", ["All", "Core Stars", "Underperformers", "Growth Opportunities", "Tail Holdings"])

            df_filtered = df_s_explorer.copy()
            if selected_amcs:
                df_filtered = df_filtered[df_filtered['AMC Name'].isin(selected_amcs)]
            if selected_codes:
                df_filtered = df_filtered[df_filtered['Code_Str'].isin(selected_codes)]
            if selected_asset_class != "All":
                df_filtered = df_filtered[df_filtered['Asset Class'] == selected_asset_class]
            if scheme_search.strip():
                df_filtered = df_filtered[df_filtered['Mutual Fund Scheme Name'].str.contains(scheme_search.strip(), case=False, na=False)]
            df_filtered = df_filtered[(df_filtered['Brokerage Weight'] >= weight_range[0]) & (df_filtered['Brokerage Weight'] <= weight_range[1])]

            if aum_filter == "≥ ₹1 Cr":
                df_filtered = df_filtered[df_filtered['Current AUM Total (₹)'] >= 10000000]
            elif aum_filter == "₹50L – ₹1 Cr":
                df_filtered = df_filtered[(df_filtered['Current AUM Total (₹)'] >= 5000000) & (df_filtered['Current AUM Total (₹)'] < 10000000)]
            elif aum_filter == "₹10L – ₹50L":
                df_filtered = df_filtered[(df_filtered['Current AUM Total (₹)'] >= 1000000) & (df_filtered['Current AUM Total (₹)'] < 5000000)]
            elif aum_filter == "< ₹10L":
                df_filtered = df_filtered[df_filtered['Current AUM Total (₹)'] < 1000000]
            elif aum_filter == "< ₹2L":
                df_filtered = df_filtered[df_filtered['Current AUM Total (₹)'] < 200000]

            if quadrant_filter != "All":
                df_filtered = df_filtered[df_filtered['Performance Quadrant'] == quadrant_filter]

            filt_aum = df_filtered['Current AUM Total (₹)'].sum()
            filt_inv = df_filtered['Invested Total (₹)'].sum()
            filt_gain = filt_aum - filt_inv
            filt_gain_pct = (filt_gain / filt_inv * 100) if filt_inv > 0 else 0.0
            avg_weight_factor = (df_filtered['Weighted AUM (₹)'].sum() / filt_aum) if filt_aum > 0 else 1.0

            m1, m2, m3, m4, m5 = st.columns(5)
            m1.metric("AUM", f"₹{filt_aum:,.0f}")
            m2.metric("Invested", f"₹{filt_inv:,.0f}")
            m3.metric("Gain", f"₹{filt_gain:,.0f}", f"{filt_gain_pct:+.1f}%")
            m4.metric("Avg Weight", f"{avg_weight_factor:.3f}")
            m5.metric("Schemes", f"{len(df_filtered)}")

            sub1, sub2, sub3, sub4, sub5, sub6 = st.tabs(["Quadrant", "AMC Map", "Matrix", "Yield", "Health", "Compare"])

            with sub1:
                df_plot = df_filtered[df_filtered['Current AUM Total (₹)'] > 0].copy()
                if not df_plot.empty:
                    fig_scatter = px.scatter(
                        df_plot,
                        x='Current AUM Total (₹)',
                        y='Absolute Return (%)',
                        size='Current AUM Total (₹)',
                        color='Performance Quadrant',
                        hover_name='Mutual Fund Scheme Name',
                        hover_data=['AMC Name', 'Code_Str', 'NAV (₹)', 'Invested Total (₹)', 'Brokerage Weight'],
                        color_discrete_map={
                            "Core Stars": "#16a34a",
                            "Underperformers": "#d97706",
                            "Growth Opportunities": "#2563eb",
                            "Tail Holdings": "#dc2626",
                        },
                    )
                    fig_scatter.add_vline(x=10000000, line_dash="dash", line_color="#94a3b8")
                    fig_scatter.add_hline(y=10.0, line_dash="dash", line_color="#94a3b8")
                    fig_scatter.update_layout(height=420, margin=dict(t=15, b=20, l=10, r=10))
                    st.plotly_chart(fig_scatter, use_container_width=True)
                else:
                    st.info("No matching schemes with positive AUM.")

            with sub2:
                df_plot_tm = df_filtered[df_filtered['Current AUM Total (₹)'] > 0].copy()
                if not df_plot_tm.empty:
                    fig_treemap = px.treemap(
                        df_plot_tm,
                        path=['AMC Name', 'Mutual Fund Scheme Name'],
                        values='Current AUM Total (₹)',
                        color='Current AUM Total (₹)',
                        color_continuous_scale='Blues',
                    )
                    fig_treemap.update_layout(height=420, margin=dict(t=15, b=10, l=10, r=10))
                    st.plotly_chart(fig_treemap, use_container_width=True)
                else:
                    st.info("No matching schemes with positive AUM.")

            with sub3:
                if not df_filtered.empty:
                    quad_summary = df_filtered.groupby('Performance Quadrant').agg(
                        Schemes=('Mutual Fund Scheme Name', 'count'),
                        AUM=('Current AUM Total (₹)', 'sum'),
                        Invested=('Invested Total (₹)', 'sum'),
                        Avg_Weight=('Brokerage Weight', 'mean'),
                    ).reset_index()
                    quad_summary['Gain'] = quad_summary['AUM'] - quad_summary['Invested']
                    quad_summary['Return %'] = np.where(quad_summary['Invested'] > 0, (quad_summary['Gain'] / quad_summary['Invested']) * 100, 0.0)
                    quad_summary['Share %'] = (quad_summary['AUM'] / (filt_aum if filt_aum > 0 else 1)) * 100
                    st.dataframe(
                        quad_summary.style.format({
                            "AUM": "₹{:,.0f}",
                            "Invested": "₹{:,.0f}",
                            "Gain": "₹{:,.0f}",
                            "Return %": "{:+.2f}%",
                            "Avg_Weight": "{:.4f}",
                            "Share %": "{:.2f}%",
                        }),
                        use_container_width=True,
                        hide_index=True,
                    )

            with sub4:
                if not df_filtered.empty:
                    yield_summary = df_filtered.groupby('Yield Band').agg(
                        Schemes=('Mutual Fund Scheme Name', 'count'),
                        AUM=('Current AUM Total (₹)', 'sum'),
                        Weighted_AUM=('Weighted AUM (₹)', 'sum'),
                        Avg_Return=('Absolute Return (%)', 'mean'),
                    ).reset_index()
                    yield_summary['Share %'] = (yield_summary['AUM'] / (filt_aum if filt_aum > 0 else 1)) * 100
                    yield_summary['Multiplier'] = yield_summary['Weighted_AUM'] / yield_summary['AUM'].replace(0, 1)
                    st.dataframe(
                        yield_summary[['Yield Band', 'Schemes', 'AUM', 'Share %', 'Multiplier', 'Avg_Return']].style.format({
                            "AUM": "₹{:,.0f}",
                            "Share %": "{:.2f}%",
                            "Multiplier": "{:.4f}",
                            "Avg_Return": "{:+.2f}%",
                        }),
                        use_container_width=True,
                        hide_index=True,
                    )

                    low_yield_high_aum = df_filtered[
                        (df_filtered['Current AUM Total (₹)'] >= 5000000) & (df_filtered['Brokerage Weight'] < 0.90)
                    ].sort_values(by='Current AUM Total (₹)', ascending=False)
                    if not low_yield_high_aum.empty:
                        st.caption("Low-yield watchlist (AUM ≥ ₹50L, Weight < 0.90x)")
                        st.dataframe(
                            low_yield_high_aum[['AMC Name', 'Mutual Fund Scheme Name', 'Code_Str', 'Current AUM Total (₹)', 'Absolute Return (%)', 'Brokerage Weight']]
                            .rename(columns={'Code_Str': 'Code'})
                            .style.format({"Current AUM Total (₹)": "₹{:,.0f}", "Absolute Return (%)": "{:+.2f}%", "Brokerage Weight": "{:.4f}"}),
                            use_container_width=True,
                            hide_index=True,
                        )

            with sub5:
                if not df_filtered.empty:
                    c_aum_sorted = df_filtered.sort_values(by='Current AUM Total (₹)', ascending=False)['Current AUM Total (₹)'].values
                    top10_val = c_aum_sorted[:10].sum() if len(c_aum_sorted) >= 10 else filt_aum
                    top20_val = c_aum_sorted[:20].sum() if len(c_aum_sorted) >= 20 else filt_aum
                    hhi_val = ((df_filtered['Current AUM Total (₹)'] / (filt_aum if filt_aum > 0 else 1)) ** 2).sum() * 10000
                    gainers = len(df_filtered[df_filtered['Unrealized Gain (₹)'] >= 0])
                    losers = len(df_filtered[df_filtered['Unrealized Gain (₹)'] < 0])

                    hc1, hc2, hc3, hc4 = st.columns(4)
                    hc1.metric("Top 10 Share", f"{(top10_val / filt_aum * 100) if filt_aum > 0 else 0:.1f}%")
                    hc2.metric("Top 20 Share", f"{(top20_val / filt_aum * 100) if filt_aum > 0 else 0:.1f}%")
                    hc3.metric("HHI Index", f"{hhi_val:.0f}", "Balanced" if hhi_val < 1000 else "Concentrated")
                    hc4.metric("Gain / Loss", f"{gainers} / {losers}")

                    top15 = df_filtered.sort_values(by='Current AUM Total (₹)', ascending=False).head(15)
                    fig_top15 = px.bar(
                        top15,
                        x='Current AUM Total (₹)',
                        y='Mutual Fund Scheme Name',
                        orientation='h',
                        color='Absolute Return (%)',
                        color_continuous_scale='RdYlGn',
                    )
                    fig_top15.update_layout(yaxis={'categoryorder': 'total ascending'}, height=380, margin=dict(t=15, b=20, l=10, r=10))
                    st.plotly_chart(fig_top15, use_container_width=True)

            with sub6:
                all_sch = sorted(df_s_explorer['Mutual Fund Scheme Name'].dropna().unique().tolist())
                compared = st.multiselect("Select schemes to compare", options=all_sch, default=all_sch[:3] if len(all_sch) >= 3 else all_sch)
                if compared:
                    df_comp = df_s_explorer[df_s_explorer['Mutual Fund Scheme Name'].isin(compared)].copy()
                    comp_cols = [
                        'Mutual Fund Scheme Name', 'AMC Name', 'Code_Str', 'Asset Class',
                        'NAV (₹)', 'Invested Total (₹)', 'Current AUM Total (₹)',
                        'Unrealized Gain (₹)', 'Absolute Return (%)', 'Brokerage Weight',
                        'Weighted AUM (₹)', 'Performance Quadrant',
                    ]
                    st.dataframe(
                        df_comp[comp_cols].rename(columns={'Code_Str': 'Code'}).style.format({
                            "NAV (₹)": "₹{:,.2f}",
                            "Invested Total (₹)": "₹{:,.0f}",
                            "Current AUM Total (₹)": "₹{:,.0f}",
                            "Unrealized Gain (₹)": "₹{:,.0f}",
                            "Absolute Return (%)": "{:+.2f}%",
                            "Brokerage Weight": "{:.4f}",
                            "Weighted AUM (₹)": "₹{:,.0f}",
                        }),
                        use_container_width=True,
                        hide_index=True,
                    )

            with st.expander("Scheme data table & CSV export", expanded=False):
                df_display = df_filtered[[
                    'Code_Str', 'AMC Name', 'Mutual Fund Scheme Name', 'NAV (₹)',
                    'Invested Total (₹)', 'Current AUM Total (₹)', 'Unrealized Gain (₹)',
                    'Absolute Return (%)', 'Brokerage Weight', 'Weighted AUM (₹)',
                    'Asset Class', 'Performance Quadrant',
                ]].rename(columns={'Code_Str': 'Code'})
                st.dataframe(
                    df_display.style.format({
                        "NAV (₹)": "₹{:,.2f}",
                        "Invested Total (₹)": "₹{:,.0f}",
                        "Current AUM Total (₹)": "₹{:,.0f}",
                        "Unrealized Gain (₹)": "₹{:,.0f}",
                        "Absolute Return (%)": "{:+.2f}%",
                        "Brokerage Weight": "{:.4f}",
                        "Weighted AUM (₹)": "₹{:,.0f}",
                    }),
                    use_container_width=True,
                    hide_index=True,
                )
                st.download_button(
                    label="Download CSV",
                    data=df_display.to_csv(index=False).encode('utf-8'),
                    file_name=f"Sahyog_Filtered_Schemes_{datetime.date.today()}.csv",
                    mime="text/csv",
                )

        # --- TAB 3: RATIONALIZATION ---
        with tab2:
            df_s_calc = df_master_schemes.copy()
            df_s_calc['Unrealized Gain (₹)'] = df_s_calc['Current AUM Total (₹)'] - df_s_calc['Invested Total (₹)']
            df_s_calc['Absolute Return (%)'] = (df_s_calc['Unrealized Gain (₹)'] / df_s_calc['Invested Total (₹)'].replace(0, 1)) * 100

            def categorize_scheme_tier(row):
                aum = row['Current AUM Total (₹)']
                ret = row['Absolute Return (%)']
                if aum >= 10000000 and ret >= 10: return "Tier 1: Core (≥ ₹1 Cr & ≥ 10%)"
                elif aum >= 5000000: return "Tier 2: Maintain (₹50L – ₹1 Cr)"
                elif aum >= 1000000: return "Tier 3: Review (₹10L – ₹50L)"
                else: return "Tier 4: Exit (< ₹10L)"

            df_s_calc['Tier'] = df_s_calc.apply(categorize_scheme_tier, axis=1)

            t1_t2 = df_s_calc[df_s_calc['Tier'].str.contains('Tier 1|Tier 2')]
            t1_t2_aum = t1_t2['Current AUM Total (₹)'].sum()
            t4_count = len(df_s_calc[df_s_calc['Tier'].str.contains('Tier 4')])

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Core Schemes", f"{len(t1_t2)}")
            m2.metric("Core Share", f"{(t1_t2_aum / total_aum_base * 100) if total_aum_base > 0 else 0:.1f}%")
            m3.metric("Core AUM", f"₹{t1_t2_aum:,.0f}")
            m4.metric("Exit Candidates", f"{t4_count}")

            tier_summary = df_s_calc.groupby('Tier').agg(
                Schemes=('Mutual Fund Scheme Name', 'count'),
                AUM=('Current AUM Total (₹)', 'sum'),
                Invested=('Invested Total (₹)', 'sum'),
            ).reset_index()
            tier_summary['Share %'] = (tier_summary['AUM'] / (total_aum_base if total_aum_base > 0 else 1)) * 100
            tier_summary['Avg Gain %'] = ((tier_summary['AUM'] - tier_summary['Invested']) / tier_summary['Invested'].replace(0, 1)) * 100

            st.dataframe(
                tier_summary.style.format({"AUM": "₹{:,.0f}", "Invested": "₹{:,.0f}", "Share %": "{:.2f}%", "Avg Gain %": "{:+.2f}%"}),
                use_container_width=True,
                hide_index=True,
            )

            col_t1, col_t4 = st.columns(2)
            with col_t1:
                st.caption("Core List (Top 25)")
                core_list = df_s_calc[df_s_calc['Tier'].str.contains('Tier 1')].sort_values(by='Current AUM Total (₹)', ascending=False)
                st.dataframe(
                    core_list[['AMC Name', 'Mutual Fund Scheme Name', 'Current AUM Total (₹)', 'Absolute Return (%)']].head(25)
                    .style.format({"Current AUM Total (₹)": "₹{:,.0f}", "Absolute Return (%)": "{:+.2f}%"}),
                    use_container_width=True,
                    hide_index=True,
                )
            with col_t4:
                st.caption("Exit Candidates (Bottom 25)")
                exit_list = df_s_calc[df_s_calc['Tier'].str.contains('Tier 4')].sort_values(by='Current AUM Total (₹)', ascending=True)
                st.dataframe(
                    exit_list[['AMC Name', 'Mutual Fund Scheme Name', 'Current AUM Total (₹)', 'Absolute Return (%)']].head(25)
                    .style.format({"Current AUM Total (₹)": "₹{:,.0f}", "Absolute Return (%)": "{:+.2f}%"}),
                    use_container_width=True,
                    hide_index=True,
                )

        # --- TAB 4: DISTRIBUTION CODES ---
        with tab3:
            df_s_act = df_master_schemes[df_master_schemes['Code'].notna() & (df_master_schemes['Mutual Fund Scheme Name'] != 'Total Book')].copy()
            df_s_act['Code_Str'] = df_s_act['Code'].apply(clean_int_string)
            tot_sch_aum = df_s_act['Current AUM Total (₹)'].sum()

            code_summary = df_s_act.groupby('Code_Str').agg(
                Schemes=('Mutual Fund Scheme Name', 'count'),
                AUM=('Current AUM Total (₹)', 'sum'),
                Invested=('Invested Total (₹)', 'sum'),
                Equity=('Equity AUM (₹)', 'sum'),
                Debt=('Debt AUM (₹)', 'sum'),
                Hybrid=('Hybrid AUM (₹)', 'sum'),
            ).reset_index()
            code_summary['Share %'] = (code_summary['AUM'] / (tot_sch_aum if tot_sch_aum > 0 else 1)) * 100

            order_map = {'31241': 1, '31241_ot': 2, '19221': 3, '43854': 4, '43854_ot': 5, '72021': 6}
            code_summary['Sort_Order'] = code_summary['Code_Str'].map(lambda x: order_map.get(str(x), 99))
            code_summary = code_summary.sort_values(by='Sort_Order').drop(columns=['Sort_Order']).reset_index(drop=True)

            st.dataframe(
                code_summary.rename(columns={'Code_Str': 'Code'}).style.format({
                    "AUM": "₹{:,.0f}",
                    "Invested": "₹{:,.0f}",
                    "Equity": "₹{:,.0f}",
                    "Debt": "₹{:,.0f}",
                    "Hybrid": "₹{:,.0f}",
                    "Share %": "{:.2f}%",
                }),
                use_container_width=True,
                hide_index=True,
            )

            cc1, cc2 = st.columns(2)
            with cc1:
                fig_pie = px.pie(code_summary, names='Code_Str', values='AUM', hole=0.5, color_discrete_sequence=px.colors.sequential.Blues_r)
                fig_pie.update_layout(height=320, margin=dict(t=15, b=15, l=10, r=10))
                st.plotly_chart(fig_pie, use_container_width=True)
            with cc2:
                df_melt = code_summary.melt(id_vars=['Code_Str'], value_vars=['Equity', 'Hybrid', 'Debt'], var_name='Asset Class', value_name='AUM')
                fig_stack = px.bar(df_melt, x='Code_Str', y='AUM', color='Asset Class', barmode='stack', color_discrete_sequence=['#1F4E79', '#5B8FB9', '#CBD5E1'])
                fig_stack.update_layout(height=320, margin=dict(t=15, b=15, l=10, r=10), xaxis_title="Code")
                st.plotly_chart(fig_stack, use_container_width=True)

        # --- TAB 5: TEAM ---
        with tab4:
            partner_perf = df_master_clients.groupby('Partner/Employee').agg(
                AUM=('Current Total AUM', 'sum'),
                Clients=('Investor Name', 'count'),
                Avg_Ticket=('Current Total AUM', 'mean'),
            ).reset_index().sort_values(by='AUM', ascending=False)
            st.dataframe(
                partner_perf.style.format({"AUM": "₹{:,.0f}", "Avg_Ticket": "₹{:,.0f}"}),
                use_container_width=True,
                hide_index=True,
            )

        # --- TAB 6: SEGMENTS ---
        with tab5:
            def categorize_client(val):
                if val >= 50000000: return "Ultra HNI (> ₹5 Cr)"
                elif val >= 10000000: return "HNI (₹1 Cr – ₹5 Cr)"
                elif val >= 2500000: return "Affluent (₹25L – ₹1 Cr)"
                else: return "Retail (< ₹25L)"

            df_c_seg = df_master_clients.copy()
            df_c_seg['Tier'] = df_c_seg['Current Total AUM'].apply(categorize_client)
            tier_perf = df_c_seg.groupby('Tier').agg(
                AUM=('Current Total AUM', 'sum'),
                Accounts=('Investor Name', 'count'),
            ).reset_index()
            tier_perf['Share %'] = (tier_perf['AUM'] / (total_client_aum_base if total_client_aum_base > 0 else 1)) * 100
            st.dataframe(
                tier_perf.style.format({"AUM": "₹{:,.0f}", "Share %": "{:.2f}%"}),
                use_container_width=True,
                hide_index=True,
            )

        # --- TAB 7: AMCs ---
        with tab6:
            amc_grouped = df_master_schemes.groupby('AMC Name')['Current AUM Total (₹)'].sum().reset_index().sort_values(by='Current AUM Total (₹)', ascending=False).head(10)
            amc_grouped['Share %'] = (amc_grouped['Current AUM Total (₹)'] / (total_aum_base if total_aum_base > 0 else 1)) * 100
            st.dataframe(
                amc_grouped.rename(columns={'Current AUM Total (₹)': 'AUM'}).style.format({"AUM": "₹{:,.0f}", "Share %": "{:.2f}%"}),
                use_container_width=True,
                hide_index=True,
            )
