# Full upgraded script: repository dedupe fixed (including Assets), Stats, Reports, Host/IP and User normalization
# FIXED: Software and Hardware data filtering issues - now uses 'contains' instead of 'startswith' for vessel matching
# FIXED: split_host_ip_column function - proper string replacement for Series
# FIXED: Vulnerable Status mapping to all CSVs/JSONs from repository
# Assets sheet ONLY in master repository (no group/vessel placeholders)
# Save as script_updated_full_fixed.py

import pandas as pd
import json
import sys
from pathlib import Path
from datetime import datetime
import warnings
import os
import glob
import re

warnings.simplefilter(action='ignore', category=pd.errors.SettingWithCopyWarning)

# -------------------------
# Utility / logging
# -------------------------
def log_progress(message, level="INFO"):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    icons = {
        "INFO": "ℹ️",
        "SUCCESS": "✅",
        "WARNING": "⚠️",
        "ERROR": "❌",
        "PROCESS": "🔄"
    }
    icon = icons.get(level, "")
    print(f"[{ts}] {icon} {message}")

def safe_str(x):
    if pd.isna(x):
        return ""
    return str(x)

def ensure_dir(path: Path):
    path.mkdir(parents=True, exist_ok=True)
    return path

# -------------------------
# Host normalization helpers
# -------------------------
HOST_GUID_SUFFIX_PATTERN = re.compile(r"_[\[\(]?[0-9A-Fa-f\-]{8,}[\)\]]?$")

def clean_host_display(name) -> str:
    base = str(name).strip()
    if not base or base.lower() in ("na", "n/a", "none", "unknown"):
        return ''
    base = HOST_GUID_SUFFIX_PATTERN.sub('', base)
    base = re.sub(r"\[[^\]]+\]", "", base)
    if '_' in base:
        base = base.split('_', 1)[0]
    return base

def normalize_host_key(value) -> str:
    disp = clean_host_display(value)
    if not disp:
        return ''
    disp = disp.replace('\\', '/').strip().lower()
    parts = [p for p in disp.replace('.', '/').split('/') if p]
    if parts:
        disp = parts[-1]
    return re.sub(r"[^a-z0-9\-_.]", '', disp)

def fix_unnamed_headers(df: pd.DataFrame) -> pd.DataFrame:
    """If dataframe has many Unnamed columns, treat first row as header."""
    if df is None or df.empty:
        return df
    unnamed = [c for c in df.columns if str(c).lower().startswith('unnamed') or str(c).strip() == '']
    if unnamed and len(unnamed) >= len(df.columns) / 2:
        df = df.copy()
        new_cols = df.iloc[0].astype(str).tolist()
        df = df.iloc[1:].reset_index(drop=True)
        df.columns = [str(c).strip() if str(c).strip() else f"Column_{i}" for i, c in enumerate(new_cols)]
    return df

# -------------------------
# Robust Excel reader
# -------------------------
def read_excel_all_sheets_with_fallback(path: Path):
    """Read all sheets from an Excel file with engine fallbacks based on extension."""
    p = Path(path)
    suffix = p.suffix.lower()
    errors = []
    if suffix in ('.xlsx', '.xlsm'):
        engine_order = ['openpyxl']
    elif suffix == '.xls':
        engine_order = ['xlrd']
    elif suffix in ('.ods', '.odf', '.odt'):
        engine_order = ['odf']
    else:
        engine_order = [None]
    for eng in engine_order + [None]:
        try:
            kwargs = {'sheet_name': None}
            if eng is not None:
                kwargs['engine'] = eng
            return pd.read_excel(p, **kwargs)
        except Exception as e:
            errors.append(f"engine={eng}: {e}")
            continue
    raise RuntimeError(
        "Could not read Excel file. Tried: " + ", ".join(errors) + ". "
        "For .xls, install 'xlrd==1.2.0'. For .xlsx, install 'openpyxl'."
    )

# -------------------------
# Column transforms
# -------------------------
def normalize_columns(df):
    if df is None or df.empty:
        return df
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df

def pick_column(df, candidates):
    if df is None or df.empty:
        return None
    for cand in candidates:
        for c in df.columns:
            cstr = str(c)
            if cand.lower() == cstr.lower() or cand.lower() in cstr.lower():
                return c
    return None

def build_host_group_mapping(all_sheets: dict) -> dict:
    """Scan all sheets to build a mapping from host/computer/machine name to Group/GroupPath."""
    mapping = {}
    if not all_sheets:
        return mapping
    host_candidates = [
        'Host Name', 'Host', 'Host Name/IP Address', 'Computer Name', 'Machine Name', 'Device Name', 'Name'
    ]
    group_candidates = [
        'Group', 'GroupPath', 'Group Path', 'Path', 'GroupName', 'Group Name'
    ]
    for sheet_name, df in all_sheets.items():
        if df is None or df.empty:
            continue
        df = normalize_columns(df)
        host_col = pick_column(df, host_candidates)
        group_col = pick_column(df, group_candidates)
        # Fallback: if this looks like a hardware sheet with group in column B (index 1)
        if not group_col and len(df.columns) >= 2:
            # Avoid reusing the same column as host
            candidate_b = df.columns[1]
            if candidate_b != host_col:
                group_col = candidate_b
        if not host_col or not group_col:
            continue
        try:
            hosts = df[host_col].dropna().astype(str)
            groups = df[group_col].dropna().astype(str)
            sub = df.loc[hosts.index.intersection(groups.index), [host_col, group_col]].dropna()
            for h, g in zip(sub[host_col], sub[group_col]):
                h_key = str(h).strip().lower()
                g_val = str(g).strip()
                # Only accept valid group strings containing owner\vessel pattern
                if h_key and g_val and ('\\' in g_val) and h_key not in mapping:
                    mapping[h_key] = g_val
        except Exception:
            continue
    return mapping

def extract_flat_software(df: pd.DataFrame) -> pd.DataFrame:
    """Handle flat software tables (e.g., from logsept.xlsx) and return unified columns.
    Expected output columns: Software Name, Software Version, Installed Date, GroupPath, Host Name/IP Address
    """
    if df is None or df.empty:
        return pd.DataFrame()
    df = normalize_columns(df)
    name_c = pick_column(df, ['Software Name','Name','Product','Application'])
    ver_c = pick_column(df, ['Software Version','Version','Installed Version'])
    date_c = pick_column(df, ['Installed Date','Install Date','Date','Last Seen'])
    host_c = pick_column(df, ['Host Name/IP Address','Host Name','Host','Machine Name','Computer Name','Device Name'])
    grp_c = pick_column(df, ['GroupPath','Group','Group Path','Path'])
    if not name_c:
        return pd.DataFrame()
    out = pd.DataFrame()
    out['Software Name'] = df[name_c].astype(str)
    out['Software Version'] = df[ver_c].astype(str) if ver_c in df.columns else ''
    out['Installed Date'] = df[date_c] if date_c in df.columns else ''
    if host_c and 'Host Name/IP Address' != host_c:
        out['Host Name/IP Address'] = df[host_c].astype(str)
    else:
        out['Host Name/IP Address'] = df.get('Host Name/IP Address', '')
    if grp_c and 'GroupPath' != grp_c:
        out['GroupPath'] = df[grp_c].astype(str)
    else:
        out['GroupPath'] = df.get('GroupPath', '')
    return out

# -------------------------
# Machine map loader (machinemap.xlsx)
# -------------------------
def load_machine_map(base_dir: Path) -> pd.DataFrame:
    """Attempt to read machinemap.xlsx from base_dir; return normalized DataFrame or empty."""
    try:
        mm_path = (base_dir / 'machinemap.xlsx')
        if not mm_path.exists():
            mm_path = Path('machinemap.xlsx')
        if not mm_path.exists():
            return pd.DataFrame()
        sheets = read_excel_all_sheets_with_fallback(mm_path)
        if not sheets:
            return pd.DataFrame()
        # use the first sheet
        name = list(sheets.keys())[0]
        df = normalize_columns(sheets[name].copy())
        return df
    except Exception:
        return pd.DataFrame()

def build_machine_map_indexes(mm_df: pd.DataFrame):
    """Build lookup dicts from machine map: host->group, ip->group, canonical host mapping."""
    if mm_df is None or mm_df.empty:
        return {}, {}, {}
    df = mm_df.copy()
    # Identify columns
    owner_col = pick_column(df, ['Group Owner','Owner','GroupOwner','Company','Client'])
    vessel_col = pick_column(df, ['Vessel','Ship','Vessel Name','Ship Name'])
    group_col = pick_column(df, ['Group','GroupPath','Group Path','Path'])
    host_col = pick_column(df, ['Machine Name','Host Name','Computer Name','Device Name','Name','Hostname'])
    ip_col = pick_column(df, ['IP Address','IPv4','IPv4 Address','IP','Address'])
    # Compose group if needed
    if not group_col and owner_col and vessel_col:
        df['__Group'] = df[owner_col].astype(str).str.strip() + '\\' + df[vessel_col].astype(str).str.strip()
        group_col = '__Group'
    host_to_group = {}
    ip_to_group = {}
    host_canonical = {}
    def norm_host(v):
        return str(v).strip().lower()
    if host_col and group_col:
        for _, r in df[[host_col, group_col]].dropna().iterrows():
            h = norm_host(r[host_col])
            g = str(r[group_col]).strip()
            if h and g and h not in host_to_group:
                host_to_group[h] = g
                host_canonical[h] = str(r[host_col]).strip()
    if ip_col and group_col:
        for _, r in df[[ip_col, group_col]].dropna().iterrows():
            ip = str(r[ip_col]).strip()
            g = str(r[group_col]).strip()
            if ip and g and ip not in ip_to_group:
                ip_to_group[ip] = g
    return host_to_group, ip_to_group, host_canonical
def split_host_ip_column(df):
    """Split 'Host Name/IP Address' into Host Name and IP Address (vectorized)."""
    if df is None or df.empty:
        return df
    df = df.copy()
    if 'Host Name/IP Address' in df.columns:
        # FIXED: Proper string replacement for each value in Series
        host_ip_series = df['Host Name/IP Address'].astype(str).fillna("")
        host_col = host_ip_series.str.split('/', n=1, expand=True)[0].str.strip()
        ip_col = host_ip_series.str.split('/', n=1, expand=True)[1].fillna('').str.strip()
        df['Host Name'] = host_col
        df['IP Address'] = ip_col
        df = df.drop(columns=['Host Name/IP Address'])
    if 'Host Name' not in df.columns:
        df['Host Name'] = ''
    if 'IP Address' not in df.columns:
        df['IP Address'] = ''
    return df

def extract_user_name(df, column_name="User's name"):
    """
    Extract the user portion from values like 'HOST/DOMAIN\\user' or 'host/user'.
    Uses vectorized operations where possible.
    """
    if df is None or df.empty:
        return df
    df = df.copy()
    candidates = [column_name, "User", "User Name", "Username", "User's Name"]
    found = None
    for c in candidates:
        if c in df.columns:
            found = c
            break
    if not found:
        return df

    col = df[found].astype(str).fillna('')
    col = col.str.replace('\\', '/', regex=False)
    # take last segment after slash
    extracted = col.str.split('/', expand=True).apply(lambda row: next((v.strip() for v in reversed(row) if v and v != 'nan'), ''), axis=1)
    df[found] = extracted
    return df

# -------------------------
# Key generation / JSON helpers
# -------------------------
KEY_DEFS = {
    'software': ['Software Name', 'Software Version'],
    'incident': ['Event Id', 'Module Name', 'Description', 'Client Action'],
    'hardware': ['Operating System', 'Service Pack', 'OS Version', 'BitLocker Status']
}

def create_composite_key_series(df, key_cols):
    """Create a Series of composite keys (vectorized)."""
    if df is None or df.empty:
        return pd.Series([], dtype=str)
    parts = []
    for c in key_cols:
        if c in df.columns:
            parts.append(df[c].astype(str).fillna('').str.strip())
        else:
            parts.append(pd.Series([''] * len(df)))
    result = parts[0].astype(str)
    for p in parts[1:]:
        result = result + '_' + p
    return result

def add_key_column(df, sheet_type):
    if df is None or df.empty:
        return df
    key_cols = KEY_DEFS.get(sheet_type, [])
    if not key_cols:
        return df
    df = df.copy()
    df['key'] = create_composite_key_series(df, key_cols).str.lower().str.strip()
    return df

def make_json_serializable(df):
    """Convert DataFrame rows into JSON-serializable dicts (preserve datetimes)."""
    if df is None or df.empty:
        return []
    out = []
    for _, r in df.iterrows():
        row = {}
        for c, v in r.items():
            if pd.isna(v):
                row[c] = None
            elif isinstance(v, pd.Timestamp):
                row[c] = v.strftime('%Y-%m-%d %H:%M:%S')
            else:
                row[c] = v if isinstance(v, (str, int, float, bool)) else str(v)
        out.append(row)
    return out

# -------------------------
# Data quality checks
# -------------------------
def troubleshoot_data_quality(df, sheet_name):
    if df is None or df.empty:
        log_progress(f"{sheet_name} sheet is empty or None", "WARNING")
        return
    issues = []
    empty_rows = df.isnull().all(axis=1).sum()
    if empty_rows:
        issues.append(f"{empty_rows} completely empty rows")
    duplicates = df.duplicated().sum()
    if duplicates:
        issues.append(f"{duplicates} duplicate rows")
    empty_cols = df.columns[df.isnull().all()].tolist()
    if empty_cols:
        issues.append(f"completely empty columns: {', '.join(empty_cols)}")
    high_missing = []
    for col in df.columns:
        pct = (df[col].isnull().sum() / len(df)) * 100
        if pct > 50:
            high_missing.append(f"{col} ({pct:.1f}% missing)")
    if high_missing:
        issues.append(f"columns with >50% missing data: {', '.join(high_missing)}")
    if issues:
        log_progress(f"{sheet_name} data quality issues found:", "WARNING")
        for i in issues:
            print("   •", i)
    else:
        log_progress(f"{sheet_name} data quality checks passed", "SUCCESS")

# -------------------------
# Assets / Vulnerable checks
# -------------------------
ASSET_REQUIRED = ['Criticality', 'Vessel Type', 'Vessel IMO', 'Backup Status']

def check_assets_fields_filled(df):
    if df is None or df.empty:
        return True
    for f in ASSET_REQUIRED:
        if f not in df.columns:
            return False
        if (df[f].isna() | (df[f].astype(str).str.strip() == '')).any():
            return False
    return True

def check_vulnerable_status_filled(df):
    if df is None or df.empty:
        return True
    if 'Vulnerable Status' not in df.columns:
        return False
    empty = df['Vulnerable Status'].isna() | (df['Vulnerable Status'].astype(str).str.strip() == '')
    return not empty.any()

def prompt_update_until_valid(repo_excel_path: Path, sheet_name: str, validator_fn):
    """Generic prompt loop to re-read an xlsx sheet until validator returns True."""
    while True:
        try:
            df = pd.read_excel(repo_excel_path, sheet_name=sheet_name)
        except Exception as e:
            print(f"Error reading {sheet_name} sheet from repository: {e}")
            return False
        if validator_fn(df):
            print(f"✓ All {sheet_name} entries validated.")
            return True
        if sheet_name == 'Assets':
            for f in ASSET_REQUIRED:
                if f in df.columns:
                    empty_count = (df[f].isna() | (df[f].astype(str).str.strip() == '')).sum()
                    if empty_count:
                        print(f"Assets repository has {empty_count} entries without {f} filled.")
                else:
                    print(f"Assets repository missing required column: {f}")
        else:
            if 'Vulnerable Status' in df.columns:
                empty_count = (df['Vulnerable Status'].isna() | (df['Vulnerable Status'].astype(str).str.strip() == '')).sum()
                print(f"{sheet_name} repository has {empty_count} entries without Vulnerable Status.")
            else:
                print(f"{sheet_name} repository missing 'Vulnerable Status' column entirely.")
            print("Acceptable values: 'Vulnerable', 'Not Vulnerable', 'Under Review', 'Unknown'")

        while True:
            r = input(f"\nHave you updated all required fields in {sheet_name}? (yes/no): ").strip().lower()
            if r in ('yes', 'y'):
                break
            if r in ('no', 'n'):
                print("Please update the repository file first.")
            else:
                print("Please answer 'yes' or 'no'.")

# -------------------------
# Repository creation / update (dedupe safe)
# -------------------------
def _parse_group_vessel_from_path(path):
    p = safe_str(path)
    # normalize whitespace and slashes
    p = str(p).replace('\r', ' ').replace('\n', ' ').replace('\t', ' ')
    p = ' '.join(p.split())
    p = p.replace('/', '\\')
    parts = [s.strip() for s in p.split('\\') if str(s).strip() != '']
    owner = parts[0] if len(parts) > 0 else ''
    vessel = parts[1] if len(parts) > 1 else ''
    # remove suffixes like _123456 from vessel
    if vessel:
        vessel = vessel.split('_', 1)[0].strip()
    if not owner:
        owner = "Unknown"
    if not vessel:
        vessel = "Unknown"
    return owner, vessel

def normalize_key_series(s):
    return s.astype(str).fillna('').str.lower().str.strip()

def deduplicate_repo(existing_df, new_df, key_field='key'):
    """Ensure no duplicates across merges using normalized keys."""
    if existing_df is None:
        existing_df = pd.DataFrame()
    if new_df is None or new_df.empty:
        return existing_df.copy()
    existing_df = existing_df.copy()
    new_df = new_df.copy()

    if key_field not in existing_df.columns:
        existing_df[key_field] = ''
    if key_field not in new_df.columns:
        new_df[key_field] = ''

    new_df = new_df[new_df[key_field] != '']

    existing_keys = set(existing_df[key_field].dropna().unique())
    new_unique = new_df.loc[~new_df[key_field].isin(existing_keys)].copy()

    merged = pd.concat([existing_df, new_unique], ignore_index=True)
    merged = merged.drop_duplicates(subset=[key_field], keep='first').reset_index(drop=True)
    return merged

def update_repository_excel(processed_sheets: dict, repo_dir: Path, skip_update=False):
    """
    Update or create repository.xlsx in repo_dir based on processed_sheets.
    Deduplication-safe and enforces asset required fields.
    Returns (success: bool, repo_path: Path)
    """
    import pandas as pd

    log_progress("Updating repository Excel file", "PROCESS")
    repo_excel_path = repo_dir / "repository.xlsx"

    # --- PATCH: ensure processed_sheets and its frames are valid ---
    if processed_sheets is None or not isinstance(processed_sheets, dict):
        log_progress("Processed sheets data is missing or invalid, initializing empty dict", "WARN")
        processed_sheets = {}

    software_df = processed_sheets.get("software")
    incident_df = processed_sheets.get("incident")
    hardware_df = processed_sheets.get("hardware")

    # Replace any None with empty DataFrame
    if software_df is None:
        log_progress("Software dataframe missing → initialized empty DataFrame", "WARN")
        software_df = pd.DataFrame()
    if incident_df is None:
        log_progress("Incident dataframe missing → initialized empty DataFrame", "WARN")
        incident_df = pd.DataFrame()
    if hardware_df is None:
        log_progress("Hardware dataframe missing → initialized empty DataFrame", "WARN")
        hardware_df = pd.DataFrame()
    # --- END PATCH ---

    # Safe length reporting
    try:
        sw_len = software_df.shape[0]
        in_len = incident_df.shape[0]
        hw_len = hardware_df.shape[0]
    except Exception:
        sw_len = in_len = hw_len = 0

    log_progress(
        f"Initial data - Software: {sw_len}, Incident: {in_len}, Hardware: {hw_len}",
        "INFO"
    )

    # Check if repository file exists and load it if allowed
    repo_exists = repo_excel_path.exists() and not skip_update
    if repo_exists:
        try:
            existing = pd.read_excel(repo_excel_path, sheet_name=None)
            existing_software = existing.get("Software", pd.DataFrame())
            existing_incident = existing.get("Incident", pd.DataFrame())
            existing_hardware = existing.get("Hardware", pd.DataFrame())
            existing_assets = existing.get("Assets", pd.DataFrame())
            log_progress("Found existing repository file", "INFO")
        except Exception as e:
            log_progress(f"Error reading existing repo: {e}", "ERROR")
            existing_software = pd.DataFrame()
            existing_incident = pd.DataFrame()
            existing_hardware = pd.DataFrame()
            existing_assets = pd.DataFrame()
            repo_exists = False
    else:
        existing_software = pd.DataFrame()
        existing_incident = pd.DataFrame()
        existing_hardware = pd.DataFrame()
        existing_assets = pd.DataFrame()
        log_progress("No existing repository file found", "INFO")

    combined_updated = False
    repo_sheets = {}


    # --- SOFTWARE ---
    if software_df is not None and {'Software Name', 'Software Version'}.issubset(set(software_df.columns)):
        temp = software_df[['Software Name', 'Software Version']].drop_duplicates().copy()
        temp = add_key_column(temp, 'software')
        if 'key' not in existing_software.columns:
            existing_software = add_key_column(existing_software, 'software') if not existing_software.empty else existing_software
        if 'Vulnerable Status' not in existing_software.columns:
            existing_software = existing_software.copy()
            existing_software['Vulnerable Status'] = ''
        temp['Vulnerable Status'] = temp.get('Vulnerable Status', '')
        merged_software = deduplicate_repo(existing_software, temp, key_field='key')
        repo_sheets['Software'] = merged_software
        if len(merged_software) != len(existing_software):
            combined_updated = True
        log_progress(f"Software repository rows: {len(merged_software)}", "INFO")
    else:
        repo_sheets['Software'] = existing_software

    # --- INCIDENT ---
    if incident_df is not None and {'Event Id', 'Module Name', 'Description', 'Client Action'}.issubset(set(incident_df.columns)):
        temp = incident_df[['Event Id', 'Module Name', 'Description', 'Client Action']].drop_duplicates().copy()
        temp = add_key_column(temp, 'incident')
        if 'key' not in existing_incident.columns:
            existing_incident = add_key_column(existing_incident, 'incident') if not existing_incident.empty else existing_incident
        if 'Vulnerable Status' not in existing_incident.columns:
            existing_incident = existing_incident.copy()
            existing_incident['Vulnerable Status'] = ''
        temp['Vulnerable Status'] = temp.get('Vulnerable Status', '')
        merged_incident = deduplicate_repo(existing_incident, temp, key_field='key')
        repo_sheets['Incident'] = merged_incident
        if len(merged_incident) != len(existing_incident):
            combined_updated = True
        log_progress(f"Incident repository rows: {len(merged_incident)}", "INFO")
    else:
        repo_sheets['Incident'] = existing_incident

    # --- HARDWARE ---
    if hardware_df is not None and {'Operating System', 'Service Pack', 'OS Version', 'BitLocker Status'}.issubset(set(hardware_df.columns)):
        temp = hardware_df[['Operating System', 'Service Pack', 'OS Version', 'BitLocker Status']].drop_duplicates().copy()
        temp = add_key_column(temp, 'hardware')
        if 'key' not in existing_hardware.columns:
            existing_hardware = add_key_column(existing_hardware, 'hardware') if not existing_hardware.empty else existing_hardware
        if 'Vulnerable Status' not in existing_hardware.columns:
            existing_hardware = existing_hardware.copy()
            existing_hardware['Vulnerable Status'] = ''
        temp['Vulnerable Status'] = temp.get('Vulnerable Status', '')
        merged_hardware = deduplicate_repo(existing_hardware, temp, key_field='key')
        repo_sheets['Hardware'] = merged_hardware
        if len(merged_hardware) != len(existing_hardware):
            combined_updated = True
        log_progress(f"Hardware repository rows: {len(merged_hardware)}", "INFO")
    else:
        repo_sheets['Hardware'] = existing_hardware

    # --- ASSETS (fixed deduplication) ---
    host_group_rows = []
    def collect_assets(df, group_col, host_col):
        if df is None or df.empty:
            return
        # Resolve available columns robustly
        g_candidates = [group_col, 'Group', 'GroupPath', 'Group Path', 'Path']
        h_candidates = [host_col, 'Host Name', 'Computer Name', 'Machine Name', 'Host', 'Device Name', 'Name']
        gcol = next((c for c in g_candidates if c in df.columns), None)
        hcol = next((c for c in h_candidates if c in df.columns), None)
        if not gcol or not hcol:
            return
        try:
            subset = df[[gcol, hcol]].dropna().drop_duplicates()
        except Exception:
            return
        for gp, hn in subset.itertuples(index=False):
            gp_str = str(gp).strip()
            # Skip invalid groups that don't look like owner\vessel
            if '\\' not in gp_str:
                continue
            o, v = _parse_group_vessel_from_path(gp_str)
            if hn and str(hn).strip():
                host_group_rows.append({'Group Owner': str(o).strip(), 'Vessel': str(v).strip(), 'Host Name': str(hn).strip()})

    collect_assets(software_df, 'GroupPath', 'Host Name')
    collect_assets(incident_df, 'Group', 'Machine Name')
    collect_assets(hardware_df, 'Group', 'Computer Name')

    if host_group_rows:
        host_group_df = pd.DataFrame(host_group_rows).drop_duplicates().reset_index(drop=True)
        for col in ASSET_REQUIRED:
            if col not in host_group_df.columns:
                host_group_df[col] = ''
        if existing_assets.empty:
            repo_sheets['Assets'] = host_group_df
            combined_updated = True
            log_progress(f"Created assets repository with {len(host_group_df)} entries", "INFO")
        else:
            existing_assets = existing_assets.copy()
            # normalize for comparison
            for df in (existing_assets, host_group_df):
                for c in ['Group Owner', 'Vessel', 'Host Name']:
                    df[c] = df[c].astype(str).str.lower().str.strip()
            existing_assets['merge_key'] = existing_assets['Group Owner'] + '|' + existing_assets['Vessel'] + '|' + existing_assets['Host Name']
            host_group_df['merge_key'] = host_group_df['Group Owner'] + '|' + host_group_df['Vessel'] + '|' + host_group_df['Host Name']
            host_group_df = host_group_df[host_group_df['Host Name'] != '']
            existing_keys = set(existing_assets['merge_key'].unique())
            new_entries = host_group_df.loc[~host_group_df['merge_key'].isin(existing_keys)].copy()
            if not new_entries.empty:
                new_entries.drop(columns=['merge_key'], inplace=True)
                for col in ASSET_REQUIRED:
                    if col not in new_entries.columns:
                        new_entries[col] = ''
                combined_assets = pd.concat([existing_assets.drop(columns=['merge_key']), new_entries], ignore_index=True)
                combined_assets.drop_duplicates(subset=['Group Owner', 'Vessel', 'Host Name'], keep='first', inplace=True)
                repo_sheets['Assets'] = combined_assets
                combined_updated = True
                log_progress(f"Added {len(new_entries)} new asset entries", "INFO")
            else:
                log_progress("No new asset entries detected — all existing hosts are already present.", "INFO")
                repo_sheets['Assets'] = existing_assets
    else:
        repo_sheets['Assets'] = existing_assets

    # Save repository if we created/updated entries (non-interactive)
    if combined_updated:
        try:
            with pd.ExcelWriter(repo_excel_path, engine='openpyxl') as writer:
                for name, df in repo_sheets.items():
                    df = df if isinstance(df, pd.DataFrame) else pd.DataFrame()
                    df.to_excel(writer, sheet_name=name, index=False)
            log_progress("Repository file updated with new entries (non-interactive).", "SUCCESS")
        except Exception as e:
            log_progress(f"Error saving repository file: {e}", "ERROR")
            return False, None
    else:
        log_progress("No new repository entries to update.", "INFO")

    return True, repo_excel_path

# -------------------------
# Vulnerable status merge
# -------------------------
def merge_vulnerable_status(df, repo_sheet):
    """Merge 'Vulnerable Status' from repo_sheet into df on 'key' column."""
    if df is None or df.empty:
        return df
    
    df = df.copy()
    df['Vulnerable Status'] = ''
    if 'key' not in df.columns:
        return df

    if repo_sheet is None or repo_sheet.empty or 'key' not in repo_sheet.columns or 'Vulnerable Status' not in repo_sheet.columns:
        return df
    
    repo_sheet = repo_sheet.copy()
    
    # Normalize keys for merge
    df['key'] = df['key'].astype(str).str.lower().str.strip()
    repo_sheet['key'] = repo_sheet['key'].astype(str).str.lower().str.strip()
    
    # Merge on key, keep existing if no match
    df_merged = df.merge(repo_sheet[['key', 'Vulnerable Status']], on='key', how='left', suffixes=('', '_repo'))
    
    # Use repo status if available, else keep default empty
    df_merged['Vulnerable Status'] = df_merged['Vulnerable Status_repo'].fillna(df_merged['Vulnerable Status'])
    df_merged = df_merged.drop(columns=['Vulnerable Status_repo'])
    
    return df_merged

# -------------------------
# Load repository (for lookup)
# -------------------------
def load_repository_data(repo_dir: Path):
    master = repo_dir / "repository.xlsx"
    repo_data = {'software': pd.DataFrame(), 'incident': pd.DataFrame(), 'hardware': pd.DataFrame(), 'assets': pd.DataFrame()}
    if master.exists():
        try:
            sheets = pd.read_excel(master, sheet_name=None)
            repo_data['software'] = sheets.get('Software', pd.DataFrame())
            repo_data['incident'] = sheets.get('Incident', pd.DataFrame())
            repo_data['hardware'] = sheets.get('Hardware', pd.DataFrame())
            repo_data['assets'] = sheets.get('Assets', pd.DataFrame())
            log_progress("📊 Loaded repository data for vulnerable status lookup", "INFO")
        except Exception as e:
            log_progress(f"Warning: Could not load repository for vulnerable status lookup: {e}", "WARNING")
    else:
        log_progress("Warning: Repository file not found for vulnerable status lookup", "WARNING")
    return repo_data

def add_vulnerable_status(data_df, repo_df):
    if data_df is None or data_df.empty:
        return data_df
    df = data_df.copy()
    if repo_df is None or repo_df.empty or 'key' not in repo_df.columns:
        df['Vulnerable Status'] = ''
        return df
    mapping = dict(zip(normalize_key_series(repo_df['key']), repo_df['Vulnerable Status']))
    if 'key' not in df.columns:
        # best-effort: create keys depending on sheet content
        if 'Software Name' in df.columns:
            df['key'] = create_composite_key_series(df, KEY_DEFS['software'])
        elif 'Event Id' in df.columns:
            df['key'] = create_composite_key_series(df, KEY_DEFS['incident'])
        elif 'Operating System' in df.columns:
            df['key'] = create_composite_key_series(df, KEY_DEFS['hardware'])
        else:
            df['key'] = ''
    df['key'] = normalize_key_series(df['key'])
    df['Vulnerable Status'] = df['key'].map(mapping).fillna('')
    return df

# -------------------------
# Statistics & reports
# -------------------------
def generate_stats_data(software_df, incident_df, hardware_df, repo_data):
    """Produce stats DataFrame using normalized host/owner keys for fast lookup."""
    def extract_ip_val(x):
        m = re.search(r"\b((?:\d{1,3}\.){3}\d{1,3})\b", str(x))
        return m.group(1) if m else ''

    def normalize_owner_vessel(df, col):
        if df is None or df.empty or col not in df.columns:
            return df
        df = df.copy()
        ov = df[col].astype(str).apply(_parse_group_vessel_from_path)
        df['__owner_disp'] = [o for o, _ in ov]
        df['__vessel_disp'] = [v for _, v in ov]
        df['__owner_norm'] = df['__owner_disp'].astype(str).str.strip().str.casefold()
        df['__vessel_norm'] = df['__vessel_disp'].astype(str).str.strip().str.casefold()
        return df

    # Merge vulnerable status from repo sheets
    incident_df = merge_vulnerable_status(incident_df, repo_data.get('incident', pd.DataFrame()))
    software_df = merge_vulnerable_status(software_df, repo_data.get('software', pd.DataFrame()))
    hardware_df = merge_vulnerable_status(hardware_df, repo_data.get('hardware', pd.DataFrame()))

    software_df = normalize_owner_vessel(software_df, 'GroupPath')
    incident_df = normalize_owner_vessel(incident_df, 'Group')
    hardware_df = normalize_owner_vessel(hardware_df, 'Group')

    if incident_df is not None and not incident_df.empty:
        incident_df = incident_df.copy()
        if "User's name" in incident_df.columns:
            incident_df["User's name"] = incident_df["User's name"].astype(str)
        incident_df['__host_norm'] = incident_df.get('Machine Name', '').astype(str).map(normalize_host_key)
        inc_ip_cols = [c for c in incident_df.columns if any(k in c.lower() for k in ['ip address','ip','ipv4','local ip','remote ip','src ip','dst ip'])]
        incident_df['__user_norm'] = incident_df.get("User's name", '').astype(str).str.strip().str.casefold()
    if hardware_df is not None and not hardware_df.empty:
        hardware_df = hardware_df.copy()
        if "User's name" in hardware_df.columns:
            hardware_df["User's name"] = hardware_df["User's name"].astype(str)
        hardware_df['__host_norm'] = hardware_df.get('Computer Name', '').astype(str).map(normalize_host_key)
        hardware_df['__user_norm'] = hardware_df.get("User's name", '').astype(str).str.strip().str.casefold()
        # Build host->OS and IP->host maps from hardware
        host_os_map = {}
        ip_to_host = {}
        if 'Operating System' in hardware_df.columns:
            for _, row in hardware_df[['__host_norm', 'Operating System']].dropna().iterrows():
                key = row['__host_norm']
                if key and key not in host_os_map:
                    host_os_map[key] = str(row['Operating System']).strip()
        ip_cols = [c for c in hardware_df.columns if any(k in c.lower() for k in ['ip address','ip','ipv4','local ip'])]
        if ip_cols:
            for _, row in hardware_df[ip_cols + ['__host_norm']].dropna(subset=['__host_norm']).iterrows():
                key = row['__host_norm']
                for c in ip_cols:
                    ip_norm = extract_ip_val(row.get(c))
                    if ip_norm and ip_norm not in ip_to_host:
                        ip_to_host[ip_norm] = key
    else:
        host_os_map = {}
        ip_to_host = {}

    # Fill missing incident host keys using IP map
    if incident_df is not None and not incident_df.empty and inc_ip_cols:
        blank_mask = incident_df['__host_norm'] == ''
        if blank_mask.any():
            for c in inc_ip_cols:
                ip_series = incident_df.loc[blank_mask, c].astype(str).map(extract_ip_val)
                incident_df.loc[blank_mask, '__host_norm'] = incident_df.loc[blank_mask, '__host_norm'].where(incident_df.loc[blank_mask, '__host_norm'] != '', ip_series.map(ip_to_host).fillna(''))
            incident_df['__host_norm'] = incident_df['__host_norm'].fillna('').astype(str)

    # Prepare software host norms
    if software_df is not None and not software_df.empty and 'Host Name' in software_df.columns:
        software_df = software_df.copy()
        software_df['__host_norm'] = software_df['Host Name'].astype(str).map(normalize_host_key)

    # Aggregate software counts
    software_counts = {}
    if software_df is not None and not software_df.empty and {'__owner_norm','__vessel_norm','__host_norm'}.issubset(software_df.columns):
        group_cols = ['__owner_norm','__vessel_norm','__host_norm']
        counts = software_df.groupby(group_cols, dropna=False).size()
        software_counts = counts.to_dict()

    # Aggregate incident metrics
    incident_metrics = {}
    if incident_df is not None and not incident_df.empty and {'__owner_norm','__vessel_norm','__host_norm','__user_norm'}.issubset(incident_df.columns):
        def norm_action(val: str) -> str:
            v = str(val).strip().lower()
            mapping = {
                'blocked': 'Blocked',
                'block': 'Blocked',
                'deleted': 'Deleted',
                'delete': 'Deleted',
                'quarantined': 'Quarantined',
                'quarantine': 'Quarantined',
                'disinfected': 'Disinfected',
                'disinfect': 'Disinfected',
                'terminated': 'Terminated',
                'terminate': 'Terminated'
            }
            return mapping.get(v, '')

        incident_df['__action_norm'] = incident_df.get('Client Action', '').astype(str).map(norm_action)
        incident_df['__action_raw'] = incident_df.get('Client Action', '').astype(str).str.strip()
        group_cols = ['__owner_norm','__vessel_norm','__host_norm','__user_norm']
        for key, grp in incident_df.groupby(group_cols, dropna=False):
            metrics = {
                'Incident Count': int(len(grp)),
                'Log': 'Yes' if len(grp) > 0 else 'No',
                'Mitigated': 0,
                'Tamper': 0,
                'OS': 0,
                'Blocked': 0,
                'Deleted': 0,
                'Quarantined': 0,
                'Disinfected': 0,
                'Terminated': 0
            }
            if 'Vulnerable Status' in grp.columns:
                vc = grp['Vulnerable Status'].value_counts()
                metrics['Mitigated'] = int(vc.get('Mitigated', 0))
                metrics['Tamper'] = int(vc.get('Tamper', 0))
                metrics['OS'] = int(vc.get('OS', 0))
            action_counts = grp['__action_norm'].value_counts()
            metrics['Blocked'] = int(action_counts.get('Blocked', 0))
            metrics['Deleted'] = int(action_counts.get('Deleted', 0))
            metrics['Quarantined'] = int(action_counts.get('Quarantined', 0))
            metrics['Disinfected'] = int(action_counts.get('Disinfected', 0))
            metrics['Terminated'] = int(action_counts.get('Terminated', 0))
            raw_counts = grp['__action_raw'].replace('', pd.NA).dropna().value_counts().to_dict()
            metrics['raw_actions'] = raw_counts
            incident_metrics[key] = metrics

    # Aggregate hardware counts
    hardware_counts = {}
    if hardware_df is not None and not hardware_df.empty and {'__owner_norm','__vessel_norm','__host_norm'}.issubset(hardware_df.columns):
        group_cols = ['__owner_norm','__vessel_norm','__host_norm']
        hardware_counts = hardware_df.groupby(group_cols, dropna=False).size().to_dict()

    # Build combination keys primarily from incidents (ensuring user is present)
    combos = []
    if incident_df is not None and not incident_df.empty and {'Group','Machine Name','__host_norm','__user_norm'}.issubset(incident_df.columns):
        for _, row in incident_df[['Group','Machine Name','__host_norm',"User's name","__user_norm"]].dropna(subset=['Group','Machine Name']).iterrows():
            user_display = safe_str(row.get("User's name", '')).strip()
            if not user_display:
                continue
            owner_disp, vessel_disp = _parse_group_vessel_from_path(row['Group'])
            combos.append((owner_disp, vessel_disp, row['Machine Name'], user_display))

    # Also include hardware combos that have a user attached
    if hardware_df is not None and not hardware_df.empty and {'Group','Computer Name','__host_norm','__user_norm'}.issubset(hardware_df.columns):
        for _, row in hardware_df[['Group','Computer Name','__host_norm',"User's name","__user_norm"]].dropna(subset=['Group','Computer Name']).iterrows():
            user_display = safe_str(row.get("User's name", '')).strip()
            if not user_display:
                continue
            owner_disp, vessel_disp = _parse_group_vessel_from_path(row['Group'])
            combos.append((owner_disp, vessel_disp, row['Computer Name'], user_display))

    combo_set = sorted(set(combos))
    records = []
    for owner_disp, vessel_disp, host_disp, user_disp in combo_set:
        owner_norm = owner_disp.strip().casefold()
        vessel_norm = vessel_disp.strip().casefold()
        host_norm = normalize_host_key(host_disp)
        user_norm = user_disp.strip().casefold()
        key_sw = (owner_norm, vessel_norm, host_norm)
        key_inc = (owner_norm, vessel_norm, host_norm, user_norm)

        stats = {
            'Group Owner': owner_disp,
            'Vessel': vessel_disp,
            'Host Name': clean_host_display(host_disp),
            'User': user_disp,
            'Incident Count': 0,
            'Software Count': software_counts.get(key_sw, 0),
            'Hardware Count': int(hardware_counts.get(key_sw, 0)),
            'Mitigated': 0,
            'Tamper': 0,
            'OS': 0,
            'Log': 'No',
            'Blocked': 0,
            'Deleted': 0,
            'Quarantined': 0,
            'Disinfected': 0,
            'Terminated': 0,
            'Actions Recorded': ''
        }

        inc_metrics = incident_metrics.get(key_inc)
        if inc_metrics:
            stats.update({k: inc_metrics[k] for k in ['Incident Count','Mitigated','Tamper','OS','Blocked','Deleted','Quarantined','Disinfected','Terminated']})
            stats['Log'] = inc_metrics['Log']
            actions = []
            raw_actions = inc_metrics.get('raw_actions', {})
            for label, count in raw_actions.items():
                if not count:
                    continue
                label_norm = str(label).strip().lower()
                if any(stop in label_norm for stop in ['none', 'no action', 'escan configured', 'denying', 'deny rename', 'denying rename']):
                    continue
                actions.append(f"{label} = {count}")
            stats['Actions Recorded'] = '; '.join(actions)

        records.append(stats)

    if records:
        df_out = pd.DataFrame(records)
        df_out = df_out.sort_values(['Group Owner', 'Vessel', 'Host Name', 'User']).reset_index(drop=True)
        return df_out
    return pd.DataFrame(columns=[
        'Group Owner', 'Vessel', 'Host Name', 'User', 'Incident Count', 'Software Count',
        'Hardware Count', 'Mitigated', 'Tamper', 'OS', 'Log', 'Blocked', 'Deleted',
        'Quarantined', 'Disinfected', 'Terminated', 'Actions Recorded'
    ])

# -------------------------
# Reports generation (Assets only at master repo level)
# -------------------------
def generate_reports(output_dir: Path, processed_sheets: dict, repo_data: dict, assets_df: pd.DataFrame, group_vessel_mapping: dict, current_date: str = "2025-10-17"):
    log_progress("Generating reports...", "PROCESS")
    software_df = processed_sheets.get('software', pd.DataFrame())
    incident_df = processed_sheets.get('incident', pd.DataFrame())
    hardware_df = processed_sheets.get('hardware', pd.DataFrame())

    log_progress(f"Initial data - Software: {len(software_df)}, Incident: {len(incident_df)}, Hardware: {len(hardware_df)}", "INFO")

    # Merge vulnerable status into dfs for mapping to outputs
    incident_repo = repo_data.get('incident', pd.DataFrame())
    incident_df = merge_vulnerable_status(incident_df, incident_repo)
    
    software_repo = repo_data.get('software', pd.DataFrame())
    software_df = merge_vulnerable_status(software_df, software_repo)
    
    hardware_repo = repo_data.get('hardware', pd.DataFrame())
    hardware_df = merge_vulnerable_status(hardware_df, hardware_repo)

    if software_df is not None and not software_df.empty:
        software_df = split_host_ip_column(software_df)
        if 'Host Name' in software_df.columns:
            software_df['__host_norm'] = software_df['Host Name'].astype(str).map(normalize_host_key)
        log_progress(f"After split_host_ip - Software: {len(software_df)}", "INFO")
    if incident_df is not None and not incident_df.empty:
        incident_df = extract_user_name(incident_df, "User's name")
        if 'Machine Name' in incident_df.columns:
            incident_df['__host_norm'] = incident_df['Machine Name'].astype(str).map(normalize_host_key)
        log_progress(f"After extract_user - Incident: {len(incident_df)}", "INFO")
        # Filter: use only incidents with a non-empty Client Action
        if 'Client Action' in incident_df.columns:
            before = len(incident_df)
            incident_df = incident_df[incident_df['Client Action'].astype(str).str.strip() != '']
            log_progress(f"Filtered incidents without action: {before - len(incident_df)} removed", "INFO")
    if hardware_df is not None and not hardware_df.empty:
        hardware_df = extract_user_name(hardware_df, "User's name")
        if 'Computer Name' in hardware_df.columns:
            hardware_df['__host_norm'] = hardware_df['Computer Name'].astype(str).map(normalize_host_key)
        log_progress(f"After extract_user - Hardware: {len(hardware_df)}", "INFO")

    stats_df = generate_stats_data(software_df, incident_df, hardware_df, repo_data)
    log_progress(f"Generated statistics for {len(stats_df)} unique combinations", "INFO")

    group_owner_groups = {}
    if group_vessel_mapping:
        group_owner_groups = {g: {v: {} for v in vs} for g, vs in group_vessel_mapping.items()}
    else:
        combos = set()
        def add_from_df(df, group_col, host_col):
            if df is None or df.empty:
                return
            for gp, hn in df[[group_col, host_col]].dropna().drop_duplicates().itertuples(index=False):
                owner, vessel = _parse_group_vessel_from_path(gp)
                combos.add((owner, vessel))
        add_from_df(software_df, 'GroupPath', 'Host Name') if software_df is not None else None
        add_from_df(incident_df, 'Group', 'Machine Name') if incident_df is not None else None
        add_from_df(hardware_df, 'Group', 'Computer Name') if hardware_df is not None else None
        for owner, vessel in combos:
            group_owner_groups.setdefault(owner, {})[vessel] = {}

    ensure_dir(output_dir)
    directory_mapping = []
    vessel_count = 0
    total_vessels = sum(len(v) for v in group_owner_groups.values())

    # Prepare normalized owner/vessel columns to make matching exact and resilient
    def add_owner_vessel_cols(df, group_col_name):
        if df is None or df.empty or group_col_name not in df.columns:
            return df
        df = df.copy()
        def parse_ov(val):
            o, v = _parse_group_vessel_from_path(val)
            return pd.Series({'__owner_norm': str(o).strip().casefold(), '__vessel_norm': str(v).strip().casefold()})
        ov = df[group_col_name].apply(parse_ov)
        df['__owner_norm'] = ov['__owner_norm']
        df['__vessel_norm'] = ov['__vessel_norm']
        return df

    software_df = add_owner_vessel_cols(software_df, 'GroupPath')
    incident_df = add_owner_vessel_cols(incident_df, 'Group')
    hardware_df = add_owner_vessel_cols(hardware_df, 'Group')

    for group_owner, vessels in group_owner_groups.items():
        group_dir = ensure_dir(output_dir / group_owner)
        cons_sw = []
        cons_inc = []
        cons_hw = []
        cons_stats = []
        # DO NOT create per-vessel/group Assets placeholders
        for vessel in vessels:
            vessel_count += 1
            log_progress(f"Processing vessel {vessel_count}/{total_vessels}: {group_owner}/{vessel}", "PROCESS")
            gpv = f"{group_owner}\\{vessel}"
            
            # Match by normalized parsed owner/vessel for exactness
            owner_norm = str(group_owner).strip().casefold()
            vessel_norm = str(vessel).strip().casefold()
            vessel_software = software_df[(software_df.get('__owner_norm','') == owner_norm) & (software_df.get('__vessel_norm','') == vessel_norm)] if software_df is not None and not software_df.empty else pd.DataFrame()
            vessel_incident = incident_df[(incident_df.get('__owner_norm','') == owner_norm) & (incident_df.get('__vessel_norm','') == vessel_norm)] if incident_df is not None and not incident_df.empty else pd.DataFrame()
            vessel_hardware = hardware_df[(hardware_df.get('__owner_norm','') == owner_norm) & (hardware_df.get('__vessel_norm','') == vessel_norm)] if hardware_df is not None and not hardware_df.empty else pd.DataFrame()

            # Fallback to substring contains on raw group strings if exact match yields empty
            if vessel_software.empty and software_df is not None and not software_df.empty and 'GroupPath' in software_df.columns:
                vessel_software = software_df[software_df['GroupPath'].astype(str).str.contains(f"{group_owner}\\{vessel}", na=False, case=False, regex=False)]
            if vessel_incident.empty and incident_df is not None and not incident_df.empty and 'Group' in incident_df.columns:
                vessel_incident = incident_df[incident_df['Group'].astype(str).str.contains(f"{group_owner}\\{vessel}", na=False, case=False, regex=False)]
            if vessel_hardware.empty and hardware_df is not None and not hardware_df.empty and 'Group' in hardware_df.columns:
                vessel_hardware = hardware_df[hardware_df['Group'].astype(str).str.contains(f"{group_owner}\\{vessel}", na=False, case=False, regex=False)]
            vessel_stats = stats_df[(stats_df['Group Owner'] == group_owner) & (stats_df['Vessel'] == vessel)] if not stats_df.empty else pd.DataFrame()

            log_progress(f"Vessel {vessel} data - Software: {len(vessel_software)}, Incident: {len(vessel_incident)}, Hardware: {len(vessel_hardware)}, Stats: {len(vessel_stats)}", "INFO")

            vessel_software = split_host_ip_column(vessel_software) if not vessel_software.empty else vessel_software
            vessel_incident = extract_user_name(vessel_incident, "User's name") if not vessel_incident.empty else vessel_incident
            vessel_hardware = extract_user_name(vessel_hardware, "User's name") if not vessel_hardware.empty else vessel_hardware

            vessel_dir = ensure_dir(group_dir / vessel)
            vessel_excel = vessel_dir / "report_data.xlsx"
            try:
                with pd.ExcelWriter(vessel_excel, engine='openpyxl') as writer:
                    # Drop rows where all cells are NA and replace remaining NaNs with blanks
                    vsw = vessel_software.dropna(how='all').fillna('') if not vessel_software.empty else vessel_software
                    vin = vessel_incident.dropna(how='all').fillna('') if not vessel_incident.empty else vessel_incident
                    vhw = vessel_hardware.dropna(how='all').fillna('') if not vessel_hardware.empty else vessel_hardware
                    vst = vessel_stats.dropna(how='all').fillna('') if not vessel_stats.empty else vessel_stats
                    vsw.to_excel(writer, sheet_name='Software', index=False)
                    vin.to_excel(writer, sheet_name='Incident', index=False)
                    vhw.to_excel(writer, sheet_name='Hardware', index=False)
                    vst.to_excel(writer, sheet_name='Stats', index=False)
                    # intentionally skip writing Assets here
                log_progress(f"Saved Excel: {vessel_excel}", "SUCCESS")
            except Exception as e:
                log_progress(f"Error saving vessel Excel {vessel_excel}: {e}", "ERROR")

            vessel_json = vessel_dir / "report_data.json"
            try:
                with open(vessel_json, 'w') as fh:
                    json.dump({
                        'Software': make_json_serializable(vessel_software.fillna('') if not vessel_software.empty else vessel_software),
                        'Incident': make_json_serializable(vessel_incident.fillna('') if not vessel_incident.empty else vessel_incident),
                        'Hardware': make_json_serializable(vessel_hardware.fillna('') if not vessel_hardware.empty else vessel_hardware),
                        'Stats': make_json_serializable(vessel_stats.fillna('') if not vessel_stats.empty else vessel_stats)
                        # intentionally skip Assets here
                    }, fh, indent=2)
                log_progress(f"Saved JSON: {vessel_json}", "SUCCESS")

                # Generate Parser1_out.json for this vessel
                try:
                    parser_json = generate_parser1_json(vessel, group_owner, vessel_software, vessel_incident, vessel_hardware, vessel_stats, assets_df, current_date)
                    parser_path = vessel_dir / "Parser1_out.json"
                    with open(parser_path, 'w') as f:
                        json.dump(parser_json, f, indent=2, default=str)
                    log_progress(f"Generated Parser1_out.json for {vessel}", "SUCCESS")
                except Exception as e:
                    log_progress(f"Error generating Parser1_out.json for {vessel}: {e}", "ERROR")
            except Exception as e:
                log_progress(f"Error saving vessel JSON {vessel_json}: {e}", "ERROR")
            # Update TR/MR placeholders in any .docx in the vessel folder using Spire.Doc (if available)
            try:
                tr_val = 0
                mr_val = 0
                if not vessel_stats.empty:
                    tr_val = int(vessel_stats.get('Tamper', pd.Series(dtype=int)).fillna(0).sum()) if 'Tamper' in vessel_stats.columns else 0
                    if 'Incident Count' in vessel_stats.columns:
                        mr_val = int(vessel_stats['Incident Count'].fillna(0).sum()) - tr_val
                from spire.doc import Document  # type: ignore
                for docx_path in glob.glob(str(vessel_dir / "*.docx")):
                    try:
                        doc = Document()
                        doc.LoadFromFile(docx_path)
                        doc.Replace("{{TR}}", str(tr_val), False, True)
                        doc.Replace("{{MR}}", str(mr_val), False, True)
                        doc.SaveToFile(docx_path)
                        doc.Close()
                        log_progress(f"Updated TR/MR placeholders in {docx_path}", "INFO")
                    except Exception as e:
                        log_progress(f"Spire.Doc update failed for {docx_path}: {e}", "WARNING")
            except Exception as e:
                log_progress(f"Spire.Doc not available or skipped: {e}", "WARNING")

            cons_sw.append(vessel_software)
            cons_inc.append(vessel_incident)
            cons_hw.append(vessel_hardware)
            cons_stats.append(vessel_stats)

            directory_mapping.append({
                'Group Owner': group_owner,
                'Vessel': vessel,
                'Report Path': str(vessel_excel),
                'JSON Path': str(vessel_json),
                'Software Count': len(vessel_software),
                'Incident Count': len(vessel_incident),
                'Hardware Count': len(vessel_hardware)
            })

        consolidated_software = pd.concat(cons_sw, ignore_index=True) if cons_sw else pd.DataFrame()
        consolidated_incident = pd.concat(cons_inc, ignore_index=True) if cons_inc else pd.DataFrame()
        consolidated_hardware = pd.concat(cons_hw, ignore_index=True) if cons_hw else pd.DataFrame()
        consolidated_stats = pd.concat(cons_stats, ignore_index=True) if cons_stats else pd.DataFrame()
        # DO NOT create consolidated Assets sheet at group level
        consolidated_assets = pd.DataFrame()  # placeholder but not written to files

        consolidated_software = split_host_ip_column(consolidated_software) if not consolidated_software.empty else consolidated_software
        consolidated_incident = extract_user_name(consolidated_incident, "User's name") if not consolidated_incident.empty else consolidated_incident
        consolidated_hardware = extract_user_name(consolidated_hardware, "User's name") if not consolidated_hardware.empty else consolidated_hardware

        cons_excel = group_dir / "consolidated_report_data.xlsx"
        try:
            with pd.ExcelWriter(cons_excel, engine='openpyxl') as writer:
                csw = consolidated_software.dropna(how='all').fillna('') if not consolidated_software.empty else consolidated_software
                cin = consolidated_incident.dropna(how='all').fillna('') if not consolidated_incident.empty else consolidated_incident
                chw = consolidated_hardware.dropna(how='all').fillna('') if not consolidated_hardware.empty else consolidated_hardware
                cst = consolidated_stats.dropna(how='all').fillna('') if not consolidated_stats.empty else consolidated_stats
                csw.to_excel(writer, sheet_name='Software', index=False)
                cin.to_excel(writer, sheet_name='Incident', index=False)
                chw.to_excel(writer, sheet_name='Hardware', index=False)
                cst.to_excel(writer, sheet_name='Stats', index=False)
                # intentionally skip Assets here
            log_progress(f"Saved consolidated Excel: {cons_excel}", "SUCCESS")
        except Exception as e:
            log_progress(f"Error saving consolidated Excel {cons_excel}: {e}", "ERROR")

        cons_json = group_dir / "consolidated_report_data.json"
        try:
            with open(cons_json, 'w') as fh:
                json.dump({
                    'Software': make_json_serializable(consolidated_software),
                    'Incident': make_json_serializable(consolidated_incident),
                    'Hardware': make_json_serializable(consolidated_hardware),
                    'Stats': make_json_serializable(consolidated_stats)
                    # intentionally skip Assets here
                }, fh, indent=2)
            log_progress(f"Saved consolidated JSON: {cons_json}", "SUCCESS")
        except Exception as e:
            log_progress(f"Error saving consolidated JSON {cons_json}: {e}", "ERROR")

    processed_software = split_host_ip_column(software_df.copy()) if software_df is not None and not software_df.empty else pd.DataFrame()
    processed_incident = extract_user_name(incident_df.copy(), "User's name") if incident_df is not None and not incident_df.empty else pd.DataFrame()
    processed_hardware = extract_user_name(hardware_df.copy(), "User's name") if hardware_df is not None and not hardware_df.empty else pd.DataFrame()

    try:
        with pd.ExcelWriter(output_dir / "processed_data.xlsx", engine='openpyxl') as writer:
            psw = processed_software.dropna(how='all').fillna('') if not processed_software.empty else processed_software
            pin = processed_incident.dropna(how='all').fillna('') if not processed_incident.empty else processed_incident
            phw = processed_hardware.dropna(how='all').fillna('') if not processed_hardware.empty else processed_hardware
            pst = stats_df.dropna(how='all').fillna('') if not stats_df.empty else stats_df
            psw.to_excel(writer, sheet_name='Software', index=False)
            pin.to_excel(writer, sheet_name='Incident', index=False)
            phw.to_excel(writer, sheet_name='Hardware', index=False)
            pst.to_excel(writer, sheet_name='Stats', index=False)
        log_progress("Saved processed_data.xlsx", "SUCCESS")
    except Exception as e:
        log_progress(f"Error saving processed_data.xlsx: {e}", "ERROR")

    try:
        with open(output_dir / "processed_data.json", 'w') as fh:
            json.dump({
                'Software': make_json_serializable(processed_software.fillna('') if not processed_software.empty else processed_software),
                'Incident': make_json_serializable(processed_incident.fillna('') if not processed_incident.empty else processed_incident),
                'Hardware': make_json_serializable(processed_hardware.fillna('') if not processed_hardware.empty else processed_hardware),
                'Stats': make_json_serializable(stats_df.fillna('') if not stats_df.empty else stats_df)
            }, fh, indent=2)
        log_progress("Saved processed_data.json", "SUCCESS")
    except Exception as e:
        log_progress(f"Error saving processed_data.json: {e}", "ERROR")

    directory_rows = []
    for gm, vs in group_vessel_mapping.items():
        for v in vs:
            directory_rows.append({
                'Group Owner': gm,
                'Vessel': v,
                'Report Type': 'Individual Vessel Report',
                'Path': f"{gm}/{v}",
                'Excel File': 'report_data.xlsx',
                'JSON File': 'report_data.json',
                'Sheets': 'Software, Incident, Hardware, Stats'
            })
        directory_rows.append({
            'Group Owner': gm,
            'Vessel': 'Consolidated',
            'Report Type': 'Group Consolidated Report',
            'Path': gm,
            'Excel File': 'consolidated_report_data.xlsx',
            'JSON File': 'consolidated_report_data.json',
            'Sheets': 'Software, Incident, Hardware, Stats'
        })
    directory_rows.append({
        'Group Owner': 'All',
        'Vessel': 'All',
        'Report Type': 'Statistics Summary',
        'Path': 'root',
        'Excel File': 'processed_data.xlsx',
        'JSON File': 'processed_data.json',
        'Sheets': 'Stats'
    })
    directory_df = pd.DataFrame(directory_rows)
    try:
        directory_df.to_csv(output_dir / "directory_structure.csv", index=False)
        with open(output_dir / "directory_structure.json", 'w') as fh:
            json.dump(make_json_serializable(directory_df), fh, indent=2)
        log_progress("Saved directory structure files", "SUCCESS")
    except Exception as e:
        log_progress(f"Error writing directory structure: {e}", "ERROR")

    # Also save JSON for full processed sheets with vulnerable status
    full_json_dir = ensure_dir(output_dir / "full_data_json")
    if not software_df.empty:
        sw_json = full_json_dir / "software_full.json"
        with open(sw_json, 'w') as f:
            json.dump(make_json_serializable(software_df), f, indent=2)
        log_progress(f"Saved software_full.json with vulnerable status", "SUCCESS")
    if not incident_df.empty:
        inc_json = full_json_dir / "incident_full.json"
        with open(inc_json, 'w') as f:
            json.dump(make_json_serializable(incident_df), f, indent=2)
        log_progress(f"Saved incident_full.json with vulnerable status", "SUCCESS")
    if not hardware_df.empty:
        hw_json = full_json_dir / "hardware_full.json"
        with open(hw_json, 'w') as f:
            json.dump(make_json_serializable(hardware_df), f, indent=2)
        log_progress(f"Saved hardware_full.json with vulnerable status", "SUCCESS")

    try:
        stats_cols = ['Group Owner', 'Vessel', 'Host Name', 'User', 'Incident Count',
                      'Software Count', 'Hardware Count', 'Mitigated', 'Tamper', 'OS',
                      'Log', 'Blocked', 'Deleted', 'Quarantined', 'Disinfected', 'Terminated', 'Actions Recorded']
        stats_export = stats_df.copy()
        for c in stats_cols:
            if c not in stats_export.columns:
                stats_export[c] = '' if c in ('Log', 'Actions Recorded') else 0
        stats_export = stats_export[stats_cols]
        stats_export.to_csv(output_dir / "directory_stats.csv", index=False)
        with open(output_dir / "directory_stats.json", 'w') as fh:
            json.dump(make_json_serializable(stats_export), fh, indent=2)
        log_progress("Saved directory stats (Stats subsheet) as CSV and JSON", "SUCCESS")
    except Exception as e:
        log_progress(f"Error writing directory stats: {e}", "ERROR")

    log_progress(f"All reports generated in {output_dir}; vessels processed: {vessel_count}", "SUCCESS")
    return directory_df

# -------------------------
# process_software_sheet (merged-cells to flat)
# -------------------------
def process_software_sheet(df):
    """Convert merged-cell-style software sheet into flat records (keeps original logic)."""
    if df is None or df.empty:
        return pd.DataFrame()
    df = df.copy()
    processed = []
    current_hostname = ''
    current_group_path = ''
    for i, row in df.iterrows():
        first = row.iloc[0]
        if pd.notna(first) and isinstance(first, str) and first.startswith('Host Name/IP Address'):
            host_info = str(first).replace('Host Name/IP Address : ', '').strip()
            current_hostname = host_info
            current_group_path = ''
            continue
        if isinstance(first, str) and first.strip() == 'Software Name':
            continue
        cols = [row.iloc[i] if i < len(row) else None for i in range(4)]
        if all(pd.isna(c) for c in cols):
            continue
        software_name = row.iloc[0] if not pd.isna(row.iloc[0]) else ''
        software_version = row.iloc[1] if not pd.isna(row.iloc[1]) else ''
        installed_date = row.iloc[2] if not pd.isna(row.iloc[2]) else ''
        if not pd.isna(row.iloc[3]) and str(row.iloc[3]).strip() != '':
            current_group_path = str(row.iloc[3]).strip()
        if software_name and str(software_name).strip() != '':
            processed.append({
                'Software Name': str(software_name),
                'Software Version': str(software_version) if software_version is not None else '',
                'Installed Date': str(installed_date) if installed_date is not None else '',
                'GroupPath': current_group_path if current_group_path else '',
                'Host Name/IP Address': current_hostname if current_hostname else ''
            })
    return pd.DataFrame(processed)

# -------------------------
# Generate Parser1_out.json
# -------------------------
def generate_parser1_json(vessel, group_owner, vessel_software, vessel_incident, vessel_hardware, vessel_stats, assets_df, current_date):
    """Generate Parser1_out.json for a vessel with flat software data and other processed data."""
    # Filter assets for this vessel
    vessel_assets = assets_df[(assets_df['Group Owner'].str.lower() == group_owner.lower()) & (assets_df['Vessel'].str.lower() == vessel.lower())] if not assets_df.empty else pd.DataFrame()
    
    return {
        "vessel": vessel,
        "group_owner": group_owner,
        "current_date": current_date,
        "software": make_json_serializable(vessel_software),
        "incident": make_json_serializable(vessel_incident),
        "hardware": make_json_serializable(vessel_hardware),
        "stats": make_json_serializable(vessel_stats),
        "assets": make_json_serializable(vessel_assets)
    }

# -------------------------
# main()
# -------------------------
def print_help():
    help_text = """
Automated Report Processing Script

Usage:
    python script.py <input_excel_file_path> [--repo-path=./repo] [--no-repo-update]

Options:
    -h, --help              Show this help
    --repo-path=<path>      Custom repository directory
    --no-repo-update        Skip repository update (only use existing repo/master_repo.xlsx for statuses)
"""
    print(help_text)

def main():
    start = datetime.now()
    log_progress("Marine Automation - Excel Data Processing Script Started", "INFO")
    if len(sys.argv) < 2:
        log_progress("Input Excel file path is required", "ERROR")
        print_help()
        sys.exit(1)

    repo_path = None
    skip_repo_update = False
    input_file = None

    for a in sys.argv[1:]:
        if a in ('-h', '--help'):
            print_help(); sys.exit(0)
        elif a.startswith('--repo-path='):
            repo_path = Path(a.split('=', 1)[1])
        elif a == '--no-repo-update':
            skip_repo_update = True
        else:
            input_file = a

    if input_file is None:
        log_progress("Input Excel file path is required", "ERROR")
        print_help()
        sys.exit(1)
    input_path = Path(input_file)
    if not input_path.exists():
        log_progress(f"Input file '{input_file}' does not exist", "ERROR")
        sys.exit(1)

    repo_dir = Path("./repo") if repo_path is None else repo_path
    ensure_dir(repo_dir)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    current_date = "2025-10-17"
    output_dir = ensure_dir(Path(f"./Automated_reports_{timestamp}"))

    log_progress(f"Reading input Excel file: {input_file}", "PROCESS")
    try:
        sheets = read_excel_all_sheets_with_fallback(input_path)
    except Exception as e:
        log_progress(f"Error reading input file: {e}", "ERROR")
        sys.exit(1)
    log_progress(f"Found sheets: {list(sheets.keys())}", "INFO")

    # Build a normalized lookup for sheet names (strip/casefold)
    def norm_name(n: str) -> str:
        return str(n).strip().casefold()
    sheet_key_map = {norm_name(k): k for k in sheets.keys()}

    def find_sheet(candidates):
        for cand in candidates:
            key = sheet_key_map.get(norm_name(cand))
            if key in sheets:
                return key
        # fallback: prefix/contains search
        for k_norm, orig in sheet_key_map.items():
            for cand in candidates:
                cn = norm_name(cand)
                if k_norm.startswith(cn) or cn in k_norm:
                    return orig
        return None

    for name, df in sheets.items():
        troubleshoot_data_quality(df, name)

    processed_sheets = {}
    software_sheet_name = find_sheet((
        'software list', 'software', 'installed software', 'applications', 'installed applications', 'logsept software', 'Software'
    ))
    if software_sheet_name:
        log_progress(f"Processing software sheet: {software_sheet_name}", "PROCESS")
        raw_sw = fix_unnamed_headers(sheets[software_sheet_name])
        p_sw = process_software_sheet(raw_sw)
        if p_sw is None or p_sw.empty:
            p_sw = extract_flat_software(raw_sw)
        log_progress(f"Software sheet processed: {len(p_sw)} raw/flat entries", "INFO")
        p_sw = split_host_ip_column(p_sw)
        p_sw = add_key_column(p_sw, 'software')
        processed_sheets['software'] = p_sw
        log_progress(f"Processed {len(p_sw)} software entries", "SUCCESS")

    incident_sheet_name = find_sheet((
        'incident', 'incidents', 'oft incidents', 'oft incidents.xls', 'logs', 'events', 'security logs', 'Incident'
    ))
    if incident_sheet_name:
        log_progress(f"Processing incident sheet: {incident_sheet_name}", "PROCESS")
        inc_raw = normalize_columns(fix_unnamed_headers(sheets[incident_sheet_name].copy()))
        # Detect/rename expected columns from variants
        col_map = {}
        # Machine/Host
        mc = pick_column(inc_raw, ['Machine Name','Machine','Host Name','Host'])
        if mc and mc != 'Machine Name':
            col_map[mc] = 'Machine Name'
        # Group
        gc = pick_column(inc_raw, ['Group','GroupPath','Group Path','Path'])
        if gc and gc != 'Group':
            col_map[gc] = 'Group'
        # Event Id
        eid = pick_column(inc_raw, ['Event Id','EventId','Event'])
        if eid and eid != 'Event Id':
            col_map[eid] = 'Event Id'
        # Module Name / Programme
        mn = pick_column(inc_raw, ['Module Name','Module','Site_Programme_Name','Programme','Process'])
        if mn and mn != 'Module Name':
            col_map[mn] = 'Module Name'
        # Description
        desc = pick_column(inc_raw, ['Description','Desc'])
        if desc and desc != 'Description':
            col_map[desc] = 'Description'
        # Client Action
        act = pick_column(inc_raw, ['Client Action','Action'])
        if act and act != 'Client Action':
            col_map[act] = 'Client Action'
        # User
        userc = pick_column(inc_raw, ["User's name","User","User Name","Username","User's Name"]) 
        if userc and userc != "User's name":
            col_map[userc] = "User's name"
        if col_map:
            inc_raw = inc_raw.rename(columns=col_map)

        # Enrich/fill Group from other sheets if missing
        host_to_group = build_host_group_mapping(sheets)
        if 'Group' not in inc_raw.columns:
            inc_raw['Group'] = ''
        if 'Machine Name' in inc_raw.columns:
            mn_series = inc_raw['Machine Name'].astype(str).fillna('')
            inc_raw['__mn_norm'] = mn_series.str.strip().str.lower()
            inc_raw['Group'] = inc_raw['Group'].astype(str)
            missing_mask = (inc_raw['Group'].astype(str).str.strip() == '')
            inc_raw.loc[missing_mask, 'Group'] = inc_raw.loc[missing_mask, '__mn_norm'].map(host_to_group).fillna(inc_raw.loc[missing_mask, 'Group'])
            inc_raw.drop(columns=['__mn_norm'], inplace=True)

        # Clean/sanitize Group strings
        if 'Group' in inc_raw.columns:
            inc_raw['Group'] = (
                inc_raw['Group']
                .astype(str)
                .str.replace(r'\r|\n|\t', ' ', regex=True)
                .str.replace(r'\s+', ' ', regex=True)
                .str.strip()
            )

        # Merge MachineMap lookups to fill Group and canonical hostnames
        mm_df = load_machine_map(Path.cwd())
        host_to_group_mm, ip_to_group_mm, host_canon = build_machine_map_indexes(mm_df)
        if 'Machine Name' in inc_raw.columns and host_to_group_mm:
            nm = inc_raw['Machine Name'].astype(str).str.strip().str.lower()
            fill = nm.map(host_to_group_mm)
            inc_raw['Group'] = inc_raw['Group'].mask(inc_raw['Group'].astype(str).str.strip() == '', fill)
        # Try by incident IP columns
        inc_ip_cols = [c for c in inc_raw.columns if any(k in c.lower() for k in ['ip address','ip','ipv4','local ip','remote ip','src ip','dst ip'])]
        if inc_ip_cols and ip_to_group_mm:
            for c in inc_ip_cols:
                ip_series = inc_raw[c].astype(str).str.strip()
                mapped = ip_series.map(ip_to_group_mm)
                inc_raw['Group'] = inc_raw['Group'].mask(inc_raw['Group'].astype(str).str.strip() == '', mapped)

        inc = extract_user_name(inc_raw, "User's name")
        inc = add_key_column(inc, 'incident')
        processed_sheets['incident'] = inc
        log_progress(f"Processed {len(inc)} incident entries (enhanced parsing)", "SUCCESS")

    hardware_sheet_name = find_sheet((
        'hardware', 'system info', 'hardware inventory', 'assets hardware', 'logsept hardware', 'Hardware'
    ))
    if hardware_sheet_name:
        log_progress(f"Processing hardware sheet: {hardware_sheet_name}", "PROCESS")
        hw_raw = normalize_columns(fix_unnamed_headers(sheets[hardware_sheet_name].copy()))
        # Normalize common columns
        h_col = pick_column(hw_raw, ['Computer Name','Host Name','Machine Name','Device Name','Name'])
        if h_col and h_col != 'Computer Name':
            hw_raw = hw_raw.rename(columns={h_col: 'Computer Name'})
        g_col = pick_column(hw_raw, ['Group','GroupPath','Group Path','Path'])
        # If no recognizable header, use column B as fallback (index 1)
        if not g_col and len(hw_raw.columns) >= 2:
            g_col = hw_raw.columns[1]
        if g_col and g_col != 'Group':
            hw_raw = hw_raw.rename(columns={g_col: 'Group'})
        if 'Group' in hw_raw.columns:
            hw_raw['Group'] = (
                hw_raw['Group']
                .astype(str)
                .str.replace(r'\r|\n|\t', ' ', regex=True)
                .str.replace(r'\s+', ' ', regex=True)
                .str.strip()
            )
        os_col = pick_column(hw_raw, ['Operating System','Operating System Name','OS','OS Name','OS Version','Caption','Platform'])
        if os_col and os_col != 'Operating System':
            hw_raw = hw_raw.rename(columns={os_col: 'Operating System'})
        if 'Operating System' in hw_raw.columns:
            hw_raw['Operating System'] = (
                hw_raw['Operating System']
                .replace(['NA','N/A','na','nan','None','NONE'], '')
                .astype(str)
                .str.strip()
            )
        # User column
        u_col = pick_column(hw_raw, ["User's name","User","User Name","Username","User's Name"]) 
        if u_col and u_col != "User's name":
            hw_raw = hw_raw.rename(columns={u_col: "User's name"})
        hw = extract_user_name(hw_raw, "User's name")
        hw = add_key_column(hw, 'hardware')
        processed_sheets['hardware'] = hw
        log_progress(f"Processed {len(hw)} hardware entries", "SUCCESS")

    # Do not block on repository updates; operate in non-interactive mode by default
    ok, repo_path_out = update_repository_excel(processed_sheets, repo_dir, skip_update=True)
    if not ok:
        log_progress("Repository update skipped/non-critical failure; continuing with current data", "WARNING")

    repo_data = load_repository_data(repo_dir)

    group_vessel_mapping = {}
    def collect_from_df(df, group_col, host_col):
        if df is None or df.empty:
            return
        # Resolve columns robustly
        g_candidates = [group_col, 'Group', 'GroupPath', 'Group Path', 'Path']
        h_candidates = [host_col, 'Host Name', 'Computer Name', 'Machine Name', 'Host', 'Device Name', 'Name']
        gcol = next((c for c in g_candidates if c in df.columns), None)
        if not gcol and len(df.columns) >= 2:
            gcol = df.columns[1]  # fallback to column B
        hcol = next((c for c in h_candidates if c in df.columns), None)
        if not gcol or not hcol:
            return
        try:
            subset = df[[gcol, hcol]].dropna().drop_duplicates()
        except Exception:
            return
        for gp, hn in subset.itertuples(index=False):
            gp_str = str(gp).strip()
            if '\\' not in gp_str:
                continue
            owner, vessel = _parse_group_vessel_from_path(gp_str)
            group_vessel_mapping.setdefault(owner, [])
            if vessel not in group_vessel_mapping[owner]:
                group_vessel_mapping[owner].append(vessel)
    if 'software' in processed_sheets and 'GroupPath' in processed_sheets['software'].columns:
        collect_from_df(processed_sheets['software'], 'GroupPath', 'Host Name')
    if 'incident' in processed_sheets and 'Group' in processed_sheets['incident'].columns:
        collect_from_df(processed_sheets['incident'], 'Group', 'Machine Name')
    if 'hardware' in processed_sheets and 'Group' in processed_sheets['hardware'].columns:
        collect_from_df(processed_sheets['hardware'], 'Group', 'Computer Name')

    assets_df = repo_data.get('assets', pd.DataFrame())
    directory_df = generate_reports(output_dir, processed_sheets, repo_data, assets_df, group_vessel_mapping, current_date)

    log_progress("Processing completed successfully!", "SUCCESS")
    total_groups = len(directory_df['Group Owner'].unique()) if not directory_df.empty else 0
    total_vessels = len(directory_df) if not directory_df.empty else 0
    total_software = processed_sheets.get('software', pd.DataFrame()).shape[0]
    total_incidents = processed_sheets.get('incident', pd.DataFrame()).shape[0]
    total_hardware = processed_sheets.get('hardware', pd.DataFrame()).shape[0]
    print("-" * 60)
    log_progress(f"Summary - Groups: {total_groups}, Vessels: {total_vessels}, Software: {total_software}, Incidents: {total_incidents}, Hardware: {total_hardware}", "INFO")
    log_progress(f"Total processing time: {datetime.now() - start}", "SUCCESS")

if __name__ == "__main__":
    main()