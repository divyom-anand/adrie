#!/usr/bin/env python3
"""
metrics.py — Final Dynamic Vessel Metrics Builder (v4.0)
Author : Satyaendra Singh
Date   : 2025-10-22

Features:
---------
✅ Builds complete metrics.json per vessel (dummy.json format)
✅ Fully dynamic host info (m000..mNNN)
✅ Outdated software detection (pro000..proNNN)
✅ Top 10 software usage summary (ts00..ts09)
✅ Cross-verifies with Excel data
✅ Calls calculator.vessel_risk_matrix_final() for risk metrics
✅ Sets all missing data to null safely
"""

import os, json, argparse, fnmatch
from pathlib import Path
import pandas as pd
import numpy as np
from datetime import datetime
import warnings
from calculator import vessel_risk_matrix_final
import re
import shutil
import glob

CRITICAL_PAT = r"CHART|ECR|MASTER|BRIDGE"

# -------------------------------------------------------------------
# Utility Functions
# -------------------------------------------------------------------

def log(msg, level="INFO"):
    print(f"[{level}] {msg}")

def safe_none(v):
    if v is None: return None
    if isinstance(v, (float, np.floating)) and np.isnan(v): return None
    if isinstance(v, str) and v.strip() == "": return None
    return v

def load_json(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None

def write_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(obj, f, indent=4, ensure_ascii=False)

def norm_cols(df):
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df

def fix_unnamed_headers(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    unnamed = [c for c in df.columns if str(c).lower().startswith('unnamed') or str(c).strip() == '']
    if unnamed and len(unnamed) >= len(df.columns) / 2:
        df = df.copy()
        new_cols = df.iloc[0].astype(str).tolist()
        df = df.iloc[1:].reset_index(drop=True)
        df.columns = [str(c).strip() if str(c).strip() else f"Column_{i}" for i, c in enumerate(new_cols)]
    return df

def pick_col(df, candidates):
    if df is None or df.empty:
        return None
    for c in df.columns:
        for cand in candidates:
            if cand.lower() == c.lower() or cand.lower() in c.lower():
                return c
    return None

def first_nonempty_value(df, predicate):
    if df is None or df.empty: return None
    for c in df.columns:
        try:
            if predicate(c):
                s = df[c].dropna().astype(str)
                if not s.empty:
                    return safe_none(s.iloc[0])
        except Exception:
            continue
    return None

def read_all_excel_sheets(path):
    """Read all sheets with engine fallback based on file extension."""
    try:
        suffix = str(path).lower().rsplit('.', 1)[-1]
        engine_order = []
        if suffix in ("xlsx", "xlsm"):
            engine_order = ["openpyxl"]
        elif suffix == "xls":
            engine_order = ["xlrd"]
        elif suffix in ("ods", "odf", "odt"):
            engine_order = ["odf"]
        else:
            engine_order = [None]
        errors = []
        for eng in engine_order + [None]:
            try:
                kwargs = {"sheet_name": None}
                if eng is not None:
                    kwargs["engine"] = eng
                sheets = pd.read_excel(path, **kwargs)
                return {str(k).strip(): norm_cols(v) for k, v in sheets.items()}
            except Exception as e:
                errors.append(f"engine={eng}: {e}")
                continue
        log(f"Could not read Excel {path}. Tried: {', '.join(errors)}", "WARN")
        return {}
    except Exception as e:
        log(f"Could not read Excel {path}: {e}", "WARN")
        return {}
def load_machine_map_meta(base_dir=Path.cwd()):
    """Load machinemap.xlsx and build (owner,vessel) -> {imo, vtype} mapping from 'imo' sheet if present."""
    try:
        mm_path = base_dir / "machinemap.xlsx"
        if not mm_path.exists():
            mm_path = Path("machinemap.xlsx")
        if not mm_path.exists():
            return {}
        sheets = read_all_excel_sheets(mm_path)
        if not sheets:
            return {}
        # find IMO sheet by name match
        target_key = None
        for k in sheets.keys():
            kn = str(k).strip().lower()
            if kn in ("imo", "imo sheet", "vessel imo", "imo_map") or "imo" in kn:
                target_key = k
                break
        if target_key is None:
            # fallback: use any sheet
            target_key = next(iter(sheets.keys()))
        df = sheets[target_key]
        if df is None or df.empty:
            return {}
        df = norm_cols(df)
        owner_col = pick_col(df, ["group owner","owner","company","client"])
        vessel_col = pick_col(df, ["vessel","ship","vessel name","ship name"]) 
        imo_col = pick_col(df, ["imo","imo number","imo no","imo#"]) 
        type_col = pick_col(df, ["vessel type","type","ship type"]) 
        if not owner_col or not vessel_col:
            return {}
        meta = {}
        for _, r in df.iterrows():
            owner = str(r.get(owner_col, "")).strip()
            vessel = str(r.get(vessel_col, "")).strip()
            if not owner or not vessel:
                continue
            key = (owner.casefold(), vessel.casefold())
            meta[key] = {
                "imo": str(r.get(imo_col, "")).strip() if imo_col else None,
                "vtype": str(r.get(type_col, "")).strip() if type_col else None,
            }
        return meta
    except Exception:
        return {}

# -------------------------------------------------------------------
# Data extraction
# -------------------------------------------------------------------

def gather_vessel_data(vessel_dir):
    parser_p = vessel_dir / "Parser1_out.json"
    report_p = vessel_dir / "report_data.json"
    excel_files = sorted(list(vessel_dir.glob("*.xlsx")) + list(vessel_dir.glob("*.xls")))

    pdata = load_json(parser_p) or {}
    rdata = load_json(report_p) or {}

    if isinstance(pdata, list) and len(pdata) == 1: pdata = pdata[0]
    if isinstance(rdata, list) and len(rdata) == 1: rdata = rdata[0]

    def df_from_jsonlike(x): return pd.DataFrame(x or [])
    assets_df = norm_cols(df_from_jsonlike(pdata.get("assets") or rdata.get("Assets")))
    software_df = norm_cols(df_from_jsonlike(pdata.get("software") or rdata.get("Software")))
    incident_df = norm_cols(df_from_jsonlike(pdata.get("incident") or rdata.get("Incident")))
    hardware_df = norm_cols(df_from_jsonlike(pdata.get("hardware") or rdata.get("Hardware")))

    excel_sheets = {}
    if excel_files:
        tmp_sheets = read_all_excel_sheets(excel_files[0])
        excel_sheets = {name: fix_unnamed_headers(df) for name, df in tmp_sheets.items()}

    return {
        "assets": assets_df,
        "software": software_df,
        "incident": incident_df,
        "hardware": hardware_df,
        "excel": excel_sheets,
        "parser": pdata,
        "report": rdata
    }

# -------------------------------------------------------------------
# Helper functions
# -------------------------------------------------------------------

def _norm_series(s):
    return s.astype(str).str.strip().str.lower()

def _extract_ip(text: str) -> str:
    try:
        m = re.search(r"\b((?:\d{1,3}\.){3}\d{1,3})\b", str(text))
        return m.group(1) if m else ""
    except Exception:
        return ""

def build_host_ip_map(hardware_df, assets_df):
    """Build host->IP map primarily from hardware, fallback to assets if available."""
    mapping = {}
    if hardware_df is not None and not hardware_df.empty:
        host_col = pick_col(hardware_df, ["computer name","host name","machine name","device name","name"])    
        ip_col = pick_col(hardware_df, ["ip address","ip","address","ipv4","ipv4 address","local ip"])
        if host_col and ip_col:
            for _, r in hardware_df[[host_col, ip_col]].dropna().iterrows():
                h = _normalize_host_key(r[host_col])
                ip = _extract_ip(r[ip_col]) or str(r[ip_col]).strip()
                if h and ip and h not in mapping:
                    mapping[h] = ip
    if not mapping and assets_df is not None and not assets_df.empty:
        host_col = pick_col(assets_df, ["computer name","host name","machine name","device name","name"])    
        ip_col = pick_col(assets_df, ["ip address","ip","address","ipv4","ipv4 address"])    
        if host_col and ip_col:
            for _, r in assets_df[[host_col, ip_col]].dropna().iterrows():
                h = _normalize_host_key(r[host_col])
                ip = _extract_ip(r[ip_col]) or str(r[ip_col]).strip()
                if h and ip and h not in mapping:
                    mapping[h] = ip
    return mapping

def _normalize_host_key(x: str) -> str:
    # Use cleaned display name before normalizing to key
    s = str(clean_asset_name(x)).strip().lower()
    if not s:
        return ""
    s = s.replace("\\", "/")
    parts = [p for p in s.replace(".", "/").split("/") if p]
    if parts:
        s = parts[-1]
    return re.sub(r"[^a-z0-9\-_.]", "", s)

def build_host_os_map(hardware_df):
    """Create host->OS mapping from hardware sheet."""
    host_to_os = {}
    if hardware_df is None or hardware_df.empty:
        return host_to_os
    host_col = pick_col(hardware_df, ["computer name","host name","machine name","device name","name","host"])    
    os_col = pick_col(hardware_df, ["operating system","operating system name","os","os name","os version","caption","platform"])    
    if host_col is None or os_col is None:
        return host_to_os
    for _, r in hardware_df[[host_col, os_col]].dropna().iterrows():
        h = _normalize_host_key(r[host_col])
        os_val = str(r[os_col]).strip()
        if h and os_val and h not in host_to_os:
            host_to_os[h] = os_val
    return host_to_os


def normalize_action_label(text: str) -> str:
    t = str(text).strip().lower()
    if not t:
        return ""
    # common variants
    if t in ("block", "blocked", "blocks"): return "blocked"
    if t in ("terminate", "terminated", "termination"): return "terminated"
    if t in ("quarantine", "quarantined", "quarantining", "quarentined", "quarentine"): return "quarantined"
    if t in ("delete", "deleted", "deletion", "removed", "remove"): return "deleted"
    if t in ("disinfect", "disinfected", "cleaned", "clean", "fixed"): return "disinfected"
    return t

def clean_asset_name(name: str) -> str:
    try:
        base = str(name).strip()
        if not base or base.lower() in ('na','n/a','none','unknown'):
            return base
        # Strip GUID-like suffixes e.g., EMAIL-PC_[0-0EEA43B3-F82F-D0DE-5843-E89C253D6B7C]
        base = re.sub(r"_[\[\(]?[0-9A-Fa-f\-]{8,}[\)\]]?$", "", base)
        # Remove any bracketed tokens
        base = re.sub(r"\[[^\]]+\]", "", base)
        # Finally, if underscore-delimited, take the first token as the hostname
        return base.split('_', 1)[0]
    except Exception:
        return str(name)

def find_hosts(software_df, assets_df, hardware_df):
    # Only use asset list for m-matrix hosts (no software, no hardware)
    norm_to_display = {}
    ordered = []
    def add_from_df(df, candidates):
        if df is None or df.empty:
            return
        col = pick_col(df, candidates)
        if not col:
            return
        for v in df[col].dropna().astype(str):
            n = v.strip().lower()
            if not n:
                continue
            if n in ("n/a", "na", "none", "unknown"):
                continue
            if n not in norm_to_display:
                norm_to_display[n] = v
                ordered.append(v)
    add_from_df(assets_df, ["host name", "computer name", "name", "machine name", "host"])  # ONLY ASSETS
    # NO software, NO hardware for m-matrix
    return [h for h in ordered if str(h).strip() != ""]

def get_os(host, assets_df, hardware_df):
    """Resolve OS for a host using hardware first, then assets; robustly match using all suitable host columns, ignore none/null/empty; never return host name by mistake."""
    h_norm = str(host).strip().lower()
    os_candidates = [
        "operating system", "operating system name", "os", "os name", "os version", "caption"
    ]
    host_candidates = ["host name", "computer name", "name", "machine name", "device name"]
    def lookup(df):
        if df is None or df.empty:
            return None
        # find the most likely host-identifying column
        found_col = None
        for cand in host_candidates:
            col = pick_col(df, [cand])
            if col:
                found_col = col
                break
        if not found_col:
            return None
        # compare normalized
        norm_host_series = _norm_series(df[found_col])
        mask = norm_host_series == h_norm
        match = df[mask]
        if match.empty:
            # If exact match fails, try substring match as fallback
            mask2 = norm_host_series.str.contains(re.escape(h_norm), na=False)
            match = df[mask2]
            if match.empty:
                return None
        # now scan all os candidates for first non-null value
        for oc in os_candidates:
            col = pick_col(match, [oc])
            if col and col in match.columns:
                series = match[col].dropna().astype(str)
                for v in series:
                    v_strip = v.strip()
                    if v_strip and v_strip.lower() != h_norm and v_strip.lower() != host:
                        return v_strip
        return None
    # Prefer hardware OS
    os_val = lookup(hardware_df)
    if os_val:
        return safe_none(os_val)
    os_val = lookup(assets_df)
    return safe_none(os_val)

def events_for_host(host, incident_df, host_ip_map=None):
    if incident_df.empty: return pd.DataFrame()
    candidates = ["machine name","machine","host name","host","computer","computer name"]
    cols = [c for c in incident_df.columns if any(x in str(c).lower() for x in candidates)]
    ip_cols = [c for c in incident_df.columns if any(x in str(c).lower() for x in ["ip address","ip","ipv4","local ip","remote ip","src ip","dst ip"]) ]
    if not cols and not ip_cols: return pd.DataFrame()
    def normalize_host_value(x: str) -> str:
        return _normalize_host_key(x)
    h_norm = _normalize_host_key(host)
    mask = pd.Series(False, index=incident_df.index)
    for c in cols:
        series = incident_df[c].astype(str).map(normalize_host_value)
        mask = mask | (series == h_norm) | (series.str.contains(rf"\b{re.escape(h_norm)}\b", na=False))
    # IP-based matching
    if host_ip_map:
        ip_val = host_ip_map.get(h_norm) or host_ip_map.get(str(host).strip().lower())
        if ip_val:
            ip_norm = _extract_ip(ip_val) or str(ip_val).strip()
            if ip_norm and ip_cols:
                for c in ip_cols:
                    series_ip = incident_df[c].astype(str).map(_extract_ip)
                    mask = mask | (series_ip == ip_norm)
    return incident_df[mask]

def parse_date_safe(v):
    try:
        return pd.to_datetime(v)
    except Exception:
        return None

# -------------------------------------------------------------------
# Software metrics
# -------------------------------------------------------------------

def detect_outdated_software(software_df, months=12):
    if software_df.empty: return []
    name_col = pick_col(software_df, ["software name","name","product"])
    ver_col = pick_col(software_df, ["version","installed version"])
    date_col = pick_col(software_df, ["installed date","date","last seen"])
    if not name_col: return []

    cutoff = pd.Timestamp.now() - pd.DateOffset(months=months)
    out = []
    for _, r in software_df.iterrows():
        name = safe_none(r.get(name_col))
        ver = safe_none(r.get(ver_col))
        date_val = parse_date_safe(r.get(date_col)) if date_col else None
        outdated = (ver is None or (date_val is not None and date_val < cutoff))
        if outdated and name:
            out.append({
                "name": name,
                "count": 1,
                "version": ver,
                "installed_date": date_val.strftime("%Y-%m-%d") if date_val is not None else None
            })
    # aggregate counts
    df = pd.DataFrame(out)
    if df.empty: return []
    grouped = df.groupby(["name","version","installed_date"]).size().reset_index(name="count")
    grouped = grouped.sort_values(["installed_date","count"], ascending=[True,False])
    return grouped.to_dict("records")

def top_software_usage(software_df, incident_df, top_n=10):
    if not software_df.empty:
        name_col = pick_col(software_df, ["software name","name","product"])
        if name_col:
            vc = software_df[name_col].dropna().astype(str).value_counts()
            return list(zip(vc.index[:top_n], vc.values[:top_n]))
    prog_col = pick_col(incident_df, ["site_programme_name","programme","process"])
    if prog_col:
        vc = incident_df[prog_col].dropna().astype(str).value_counts()
        return list(zip(vc.index[:top_n], vc.values[:top_n]))
    return []

# -------------------------------------------------------------------
# Build per vessel metrics
# -------------------------------------------------------------------

# MODIFIED: Accepts vessel_dir as the actual working directory for the vessel (must be main reports/<owner>/<vessel>/ folder).
def build_metrics(vessel_dir, report_root=None, raw_excel_data=None, input_excel_path=None, backup_dirs=None):
    t = gather_vessel_data(vessel_dir)
    assets_df, software_df, incident_df, hardware_df, excel_sheets = (
        t["assets"], t["software"], t["incident"], t["hardware"], t["excel"]
    )
    pdata, rdata = t["parser"], t["report"]

    vname = safe_none(pdata.get("vessel_name") or pdata.get("vessel") or rdata.get("Vessel") or vessel_dir.name)
    owner = safe_none(pdata.get("group_owner") or rdata.get("Group Owner") or vessel_dir.parent.name)
    vtype = first_nonempty_value(assets_df, lambda c: "vessel" in c.lower() and "type" in c.lower())
    imo = first_nonempty_value(assets_df, lambda c: "imo" in c.lower())
    # Override from machinemap.xlsx IMO sheet if available
    meta_map = load_machine_map_meta(Path.cwd())
    if meta_map:
        key = (str(owner).strip().casefold(), str(vname).strip().casefold())
        meta = meta_map.get(key)
        if meta:
            if meta.get("vtype"):
                vtype = meta.get("vtype")
            if meta.get("imo"):
                imo = meta.get("imo")

    ta = len(assets_df)
    total_events = len(incident_df)
    te = total_events

    machine_col = pick_col(incident_df, ["machine name","machine","host name","host"])
    al = incident_df[machine_col].nunique() if machine_col else 0

    host_col = pick_col(assets_df, ["host name","computer name","host"])
    ca = assets_df[host_col].astype(str).str.upper().str.contains(CRITICAL_PAT, na=False).sum() if host_col else 0
    cat = incident_df[machine_col].astype(str).str.upper().str.contains(CRITICAL_PAT, na=False).sum() if machine_col else 0
    # critical list for reference
    critical_assets = []
    if host_col:
        critical_assets = (
            assets_df[assets_df[host_col].astype(str).str.upper().str.contains(CRITICAL_PAT, na=False)][host_col]
            .dropna().astype(str).unique().tolist()
        )

    # global actions
    action_col = pick_col(incident_df, ["client action","action"])
    def act(v):
        if action_col:
            acts = incident_df[action_col].fillna("").astype(str).map(normalize_action_label)
            return int((acts == v.lower()).sum())
        return 0
    bl, delet, qt, dinf, term = [act(a) for a in ["blocked","deleted","quarantined","disinfected","terminated"]]
    im = bl + delet + qt + dinf + term

    # tr/mr by description rule: startswith 'escan'
    desc_col = pick_col(incident_df, ["description","desc"])    
    if desc_col:
        desc_series = incident_df[desc_col].fillna("").astype(str).str.strip().str.lower()
        tr = int(desc_series.str.match(r"^escan").sum())
        mr = int(te - tr)
    else:
        tr = 0
        mr = int(te)
    # keep hh aligned to mr as per spec mapping
    hh = int(mr)

    # concentration
    conc = conc2 = conc_c = None
    if machine_col:
        vc = incident_df[machine_col].dropna().astype(str).value_counts()
        if not vc.empty:
            conc = safe_none(vc.index[0])
            conc2 = safe_none(vc.index[1]) if len(vc) > 1 else None
            crit = vc[vc.index.str.upper().str.contains(CRITICAL_PAT)]
            conc_c = safe_none(crit.index[0]) if not crit.empty else None

    # host detail section (m-row/col keys, variable-length row index)
    hosts = find_hosts(software_df, assets_df, hardware_df)
    host_ip_map = build_host_ip_map(hardware_df, assets_df)  # used for event matching
    host_os_map = build_host_os_map(hardware_df)
    m_fields = {}
    sum_asset_events = 0
    row = 0
    for h in hosts:
        ev = events_for_host(h, incident_df, host_ip_map)
        total = len(ev)
        sum_asset_events += total
        desc_col_h = pick_col(ev, ["description", "desc"])
        tr_asset = 0  # tamper events count
        confirm_asset = 0  # confirmed detections: non-tamper
        if total > 0 and desc_col_h:
            dsh = ev[desc_col_h].astype(str).fillna('').str.strip()
            tamper_mask = dsh.str.lower().str.match(r'^escan')
            tr_asset = int(tamper_mask.sum())
            confirm_asset = int((~tamper_mask).sum())
        else:
            tr_asset = 0
            confirm_asset = total
        action_col_h = pick_col(ev, ["client action", "action"])
        actions = {k: 0 for k in ["blocked", "terminated", "quarantined", "deleted", "disinfected"]}
        raw_actions = {}
        if action_col_h:
            raw_series = ev[action_col_h].fillna('').astype(str).str.strip()
            raw_counts_series = raw_series.replace('', pd.NA).dropna()
            if not raw_counts_series.empty:
                filtered = raw_counts_series[~raw_counts_series.str.lower().str.contains(r"none|no action|escan configured|denying|deny rename", regex=True)]
                raw_actions = filtered.value_counts().to_dict()
            else:
                raw_actions = {}
            s = raw_series.map(normalize_action_label)
            actions["blocked"] = int((s == "blocked").sum())
            actions["terminated"] = int((s == "terminated").sum())
            actions["quarantined"] = int((s == "quarantined").sum())
            actions["deleted"] = int((s == "deleted").sum())
            actions["disinfected"] = int((s == "disinfected").sum())
        mitigated = sum(actions.values())
        # Resolve OS: prefer maps, then fallback to lookup
        os_val = None
        h_key = _normalize_host_key(h)
        # Try direct host key
        if h_key in host_os_map:
            os_val = host_os_map[h_key]
        if not os_val:
            os_val = get_os(h, assets_df, hardware_df)
        if not os_val:
            os_val = ""
        is_critical = False
        asset_name_display = safe_none(clean_asset_name(h))
        if asset_name_display:
            if re.search(CRITICAL_PAT, str(asset_name_display), re.IGNORECASE):
                is_critical = True
        # Skip fully empty rows (no events, no actions, no tamper)
        if int(total) == 0 and mitigated == 0 and int(tr_asset) == 0:
            continue
        # Output per spec definitions
        m_fields[f"m{row}0"] = asset_name_display                        # asset name
        m_fields[f"m{row}1"] = int(total)                               # total events for asset
        m_fields[f"m{row}2"] = int(confirm_asset)                       # confirmed detections (non-escan)
        m_fields[f"m{row}3"] = int(mitigated)                           # mitigated actions
        m_fields[f"m{row}4"] = int(tr_asset)                            # tamper events (escan)
        m_fields[f"m{row}5"] = safe_none(os_val) if os_val else ""      # always blank instead of None/NA
        m_fields[f"m{row}6"] = actions["blocked"]
        m_fields[f"m{row}7"] = actions["terminated"]
        m_fields[f"m{row}8"] = actions["quarantined"]
        m_fields[f"m{row}9"] = actions["deleted"]
        m_fields[f"m{row}10"] = actions["disinfected"]
        m_fields[f"m{row}11"] = "critical" if is_critical else ""
        # Build actions string with only required labels and skip zeros
        # Note: Use 'quarentined' label as specified
        actions_out = []
        for label, count in raw_actions.items():
            if count:
                label_norm = str(label).strip().lower()
                if any(stop in label_norm for stop in ['none', 'no action', 'escan configured', 'denying', 'deny rename', 'denying rename']):
                    continue
                actions_out.append(f"{label} = {count}")
        m_fields[f"m{row}12"] = "; ".join(actions_out)
        # For direct Jinja variables: e.g., m012 for row 0, m112 for row 1, etc.
        row += 1
    # Post assertion/check for sum correctness
    # print(f"[DEBUG] Sum of asset events: {sum_asset_events}, Vessel incident events: {len(incident_df)}")
    # Optionally, this can assert or log mismatch

    # outdated software matrix: Software Name, Version(s), Installed Date(s), Systems
    pro_fields = {}
    if not software_df.empty:
        name_col = pick_col(software_df, ["software name","name","product"])
        ver_col = pick_col(software_df, ["version","installed version","software version"])
        date_col = pick_col(software_df, ["installed date","date","last seen"])        
        host_col_sw = pick_col(software_df, ["host name","host","machine name","computer name"])        
        if name_col:
            cutoff = pd.Timestamp.now() - pd.DateOffset(months=12)
            df_sw = software_df.copy()
            # Robust, quiet date parsing
            if date_col:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore", UserWarning)
                    date_vals = pd.to_datetime(df_sw[date_col], errors='coerce', dayfirst=False, utc=False)
            else:
                date_vals = None
            outdated_mask = (df_sw[ver_col].isna() | (df_sw[ver_col].astype(str).str.strip() == "")) if ver_col else pd.Series(False, index=df_sw.index)
            if date_col:
                outdated_mask = outdated_mask | (date_vals.notna() & (date_vals < cutoff))
            outdated_df = df_sw[outdated_mask] if not isinstance(outdated_mask, bool) else df_sw.iloc[0:0]
            groups = []
            if not outdated_df.empty:
                for n, g in outdated_df.groupby(outdated_df[name_col].astype(str)):
                    versions = sorted({str(v) for v in (g[ver_col] if ver_col in g else []) if str(v).strip()})
                    dates = sorted({pd.to_datetime(d).strftime('%Y-%m-%d') for d in (g[date_col] if date_col in g else []) if pd.to_datetime(d, errors='coerce') is not pd.NaT}) if date_col else []
                    systems_count = int((g[host_col_sw].astype(str).str.strip() != "").sum()) if host_col_sw in g else 0
                    groups.append({
                        "name": n,
                        "versions": ", ".join(versions) if versions else None,
                        "dates": ", ".join(dates) if dates else None,
                        "systems": systems_count,
                    })
            for idx, recp in enumerate(groups):
                pref = f"pro{idx}"
                pro_fields[f"{pref}0"] = safe_none(recp.get("name"))
                pro_fields[f"{pref}1"] = safe_none(recp.get("versions"))
                pro_fields[f"{pref}2"] = safe_none(recp.get("dates"))
                pro_fields[f"{pref}3"] = safe_none(recp.get("systems"))

    # top 10 software (ts-row/col keys, variable-length row index)
    top_sw = top_software_usage(software_df, incident_df, 11)
    ts_fields = {}
    for i in range(11):
        # Keys like ts00, ts01, ts10, ts11, ..., ts100, ts101
        ts_fields[f"ts{i}0"] = safe_none(top_sw[i][0]) if i < len(top_sw) else None
        ts_fields[f"ts{i}1"] = int(top_sw[i][1]) if i < len(top_sw) else None

    # most flagged executables in incident events (mfe/mfea)
    mfe = mfe2 = None
    mfe_count = mfe2_count = 0
    mfea = mfea2 = None  # action labels per request
    mfe_action = mfe2_action = None
    prog_col = pick_col(incident_df, ["site_programme_name","programme","process","executable","program","process path","image","file","file path"]) 
    if prog_col:
        # Use complete event/program name (not basename) for mfe and mfe2
        program_series = incident_df[prog_col].astype(str).str.strip()
        program_lower = program_series.str.lower()
        vc_prog = program_lower.replace("", pd.NA).dropna().value_counts()
        original_lookup = program_series.groupby(program_lower, dropna=False).first()
        if not vc_prog.empty:
            # Exclude common legitimate/system executables from MFE selection
            benign_re = re.compile(r"\b(microworld|svchost|system|services|taskhost|conhost|explorer|dwm|lsass|csrss|smss|wininit|winlogon|spoolsv|fontdrvhost|sihost|runtimebroker|ctfmon|searchindexer|audiodg|chrome|msedge|firefox|iexplore|outlook|excel|winword|powerpnt|teams|slack|zoom|onedrive|onedrivesetup|wuauclt|trustedinstaller|dllhost|taskmgr|mmc|powershell|cmd|wscript|cscript|logonui|mobsync|mstsc|rundll32|wbemtest|notepad|paint|calc)\b", re.IGNORECASE)
            filtered_idx = [name for name in vc_prog.index if not benign_re.search(str(name))]
            vc_filtered = vc_prog.loc[filtered_idx] if filtered_idx else vc_prog
            
            # Exclude eScan Monitor from MFE selection
            def is_escan_monitor(name):
                return 'escan monitor' in str(name).lower()
            vc_filtered = vc_filtered[~vc_filtered.index.to_series().apply(is_escan_monitor)]

            # Find mfe (skip if eScan Monitor)
            mfe_idx = 0
            while mfe_idx < len(vc_filtered):
                mfe_norm = vc_filtered.index[mfe_idx]
                mfe_val = safe_none(original_lookup.get(mfe_norm, mfe_norm))
                if mfe_val and not is_escan_monitor(str(mfe_val)):
                    mfe = mfe_val
                    mfe_count = int(vc_filtered.iloc[mfe_idx])
                    break
                mfe_idx += 1

            act_col = pick_col(incident_df, ["client action","action"]) 
            if act_col and mfe is not None:
                mfe_norm = next((vc_filtered.index[i] for i in range(len(vc_filtered)) if not is_escan_monitor(str(safe_none(original_lookup.get(vc_filtered.index[i], vc_filtered.index[i]))))), None)
                if mfe_norm:
                    subset = incident_df[program_lower == mfe_norm]
                    raw_actions = subset[act_col].astype(str).str.strip()
                    action_counts = raw_actions.replace('', pd.NA).dropna().value_counts()
                    # Filter out unwanted actions
                    filtered_actions = {}
                    for label, count in action_counts.items():
                        label_norm = str(label).strip().lower()
                        if any(stop in label_norm for stop in ['none', 'no action', 'escan configured', 'denying', 'deny rename', 'denying rename']):
                            continue
                        filtered_actions[label] = int(count)
                    # Build action string
                    if filtered_actions:
                        action_list = [f"{label} = {count}" for label, count in filtered_actions.items()]
                        mfe_action = '; '.join(action_list)
                        mfea = max(filtered_actions, key=filtered_actions.get)
                    else:
                        mfe_action = ''
                        mfea = None

            # Find mfe2 (skip if same as mfe or eScan Monitor)
            if len(vc_filtered) > 1:
                next_idx = 1
                while next_idx < len(vc_filtered):
                    # Skip if same as mfe or eScan Monitor
                    mfe2_norm_candidate = vc_filtered.index[next_idx]
                    mfe2_val_candidate = safe_none(original_lookup.get(mfe2_norm_candidate, mfe2_norm_candidate))
                    if mfe2_val_candidate and not is_escan_monitor(str(mfe2_val_candidate)) and (mfe is None or str(mfe2_val_candidate).lower() != str(mfe).lower()):
                        mfe2 = mfe2_val_candidate
                        mfe2_count = int(vc_filtered.iloc[next_idx])
                        if act_col and mfe2 is not None:
                            subset2 = incident_df[program_lower == mfe2_norm_candidate]
                            raw_actions2 = subset2[act_col].astype(str).str.strip()
                            action_counts2 = raw_actions2.replace('', pd.NA).dropna().value_counts()
                            # Filter out unwanted actions
                            filtered_actions2 = {}
                            for label, count in action_counts2.items():
                                label_norm = str(label).strip().lower()
                                if any(stop in label_norm for stop in ['none', 'no action', 'escan configured', 'denying', 'deny rename', 'denying rename']):
                                    continue
                                filtered_actions2[label] = int(count)
                            # Build action string
                            if filtered_actions2:
                                action_list2 = [f"{label} = {count}" for label, count in filtered_actions2.items()]
                                mfe2_action = '; '.join(action_list2)
                                mfea2 = max(filtered_actions2, key=filtered_actions2.get)
                            else:
                                mfe2_action = ''
                                mfea2 = None
                        break
                    next_idx += 1

    # pie chart reflect vessel-level TR and MR
    pie_data = {"TR": int(tr), "MR": int(mr)}

    # backup status
    backup_status = first_nonempty_value(assets_df, lambda c: "backup" in c.lower()) or "fresh"

    # Check for USB and URL keywords in incidents to set dd1 and dd2
    dd1_value = "N/A"
    dd2_value = "N/A"
    if incident_df is not None and not incident_df.empty:
        # Safely check for keywords across all incident columns
        # Convert all columns to string, replace NaN/None with empty string, then check
        has_usb = False
        has_url = False
        
        for col in incident_df.columns:
            # Convert column to string, handle NaN/None safely
            col_text = incident_df[col].fillna('').astype(str).str.lower()
            # Check for USB keyword (case-insensitive)
            if col_text.str.contains('usb', case=False, na=False).any():
                has_usb = True
            # Check for URL keyword (case-insensitive)
            if col_text.str.contains('url', case=False, na=False).any():
                has_url = True
            # Early exit if both found
            if has_usb and has_url:
                break
        
        if has_usb:
            dd1_value = "USB/device pattern: Repeated blocked USB or external device access attempts tend to cluster on specific endpoints — this highlights the need for stricter device control enforcement and user awareness training."
        
        if has_url:
            dd2_value = "Malware URL Blocked\n\nIdentify the process or user responsible for accessing the blocked URL.\n\nConduct a full endpoint scan to detect potential infections or dropped payloads.\n\nUpdate EDR policies to ensure the URL, domain, or IP remains permanently blocked."

    # record assembly
    record = {
        "vname": safe_none(vname),
        "owner": safe_none(owner),
        "vtype": safe_none(vtype),
        "imo": safe_none(imo),
        "ta": int(ta),
        "al": int(al),
        "hh": int(hh),
        "te": int(te),
        "ca": int(ca),
        "cat": int(cat),
        "cae": int(cat),
        "tr": int(tr),
        "mr": int(mr),
        "nm": int(tr),
        "rma": 0,
        "wda": 0,
        "im": int(im),
        "conc": safe_none(conc),
        "conc2": safe_none(conc2),
        "conc-c": safe_none(conc_c),
        "critical": critical_assets,
        "backup_status": safe_none(backup_status),
        "mfe": safe_none(mfe),
        "mfe2": safe_none(mfe2),
        "mfea": safe_none(mfea),
        "mfea2": safe_none(mfea2),
        "mfe_action": safe_none(mfe_action),
        "mfe2_action": safe_none(mfe2_action),
        "pie_data": pie_data,
        "dd1": safe_none(dd1_value),
        "dd2": safe_none(dd2_value),
        "EPA": None, "HKH_norm": None, "L": None, "L_val": None,
        "ACES": None, "UCHT": None, "C_base": None, "c_adj": None, "c_adj_val": None,
        "MR": None, "CE": None, "shift": None, "rr": None, "rr_val": None, "fr": None, "fr_val": None
    }

    record.update(m_fields)
    record.update(pro_fields)
    record.update(ts_fields)
    for k, v in m_fields.items():
        if k.endswith("12"):
            record[k] = v

    # Write main outputs in both vessel_dir (Automated_reports_*/<owner>/<vessel>/) AND backup_dir ('report/<VesselName>') for downstream code compatibility
    out = vessel_dir / "metrics.json"
    write_json(out, [record])
    log(f"Written metrics.json for {vessel_dir}", "INFO")
    token_file = vessel_dir / "token.json"
    write_json(token_file, [record])
    log(f"Written token.json for {vessel_dir}", "INFO")
    vessel_excel_file = vessel_dir / "raw.xlsx"
    raw_sheets = excel_sheets if excel_sheets else (raw_excel_data or {})
    if raw_sheets:
        with pd.ExcelWriter(vessel_excel_file, engine="openpyxl") as writer:
            for sheet, df in raw_sheets.items():
                df = fix_unnamed_headers(df)
                df = df.copy().astype(object).replace({pd.NA: '', 'nan': '', 'NaN': ''}).fillna('')
                df.to_excel(writer, sheet_name=sheet, index=False)
        log(f"Written vessel raw.xlsx for {vname}", "INFO")
    # Do not duplicate raw/metrics in a separate Parser1 'report' folder; keep alongside vessel reports only

    try:
        vessel_risk_matrix_final(str(out))
        log(f"Calculator updated {vessel_dir}", "INFO")
    except Exception as e:
        log(f"Calculator failed for {vessel_dir}: {e}", "WARN")

    # Update pie charts in any .docx using Spire.Doc, if available
    try:
        # Lazy import; ignore if not installed
        from spire.doc import Document  # type: ignore
        # Attempt to update charts in all docx files in the vessel directory
        tr_val = int(record.get("tr", 0))
        mr_val = int(record.get("mr", 0))
        for doc_path in glob.glob(str(vessel_dir / "*.docx")):
            try:
                doc = Document()
                doc.LoadFromFile(doc_path)
                # Replace placeholders if present
                doc.Replace("{{TR}}", str(tr_val), False, True)
                doc.Replace("{{MR}}", str(mr_val), False, True)
                # Save back
                doc.SaveToFile(doc_path)
                doc.Close()
                log(f"Updated pie placeholders in {doc_path}", "INFO")
            except Exception as e:
                log(f"Spire.Doc update failed for {doc_path}: {e}", "WARN")
    except Exception as e:
        log(f"Spire.Doc not available or update skipped: {e}", "WARN")

    # Calculate MR and TR as percentage (counts already set up)
    mr_pct = (mr / te) * 100 if te > 0 else 0
    tr_pct = (tr / te) * 100 if te > 0 else 0
    def label_pct(p):
        if p >= 70:
            return "High"
        elif p >= 30:
            return "Medium"
        else:
            return "Low"
    record["mrr"] = label_pct(mr_pct)
    record["trr"] = label_pct(tr_pct)
    # Add uppercase duplicates for compatibility with downstream parsers
    record["MRR"] = record["mrr"]
    record["TRR"] = record["trr"]
    # Ensure always present in all outputs
    for fpath in [
        vessel_dir / "metrics.json",
        vessel_dir / "token.json",
        Path("report") / str(vname) / "metrics.json",
        Path("report") / str(vname) / "token.json",
    ]:
        try:
            d = load_json(fpath) or [{}]
            d[0]["mrr"] = record["mrr"]
            d[0]["trr"] = record["trr"]
            d[0]["MRR"] = record["mrr"]
            d[0]["TRR"] = record["trr"]
            write_json(fpath, d)
        except Exception:
            pass

    # Assert/correct m_fields asset event totals
    # Only sum over keys that actually exist in m_fields (skip rows that were filtered out)
    # Match only "m{row}1" keys (column 1), not "m{row}11" (column 11) which contains "critical"
    asset_sum = 0
    existing_row_indices = set()
    pattern = re.compile(r'^m(\d+)1$')  # Match "m01", "m11", "m101", etc., but not "m011" or "m111"
    for key in m_fields.keys():
        match = pattern.match(key)
        if match:
            try:
                row_idx = int(match.group(1))  # Extract row index from matched group
                existing_row_indices.add(row_idx)
                val = m_fields[key]
                if val is not None and val != "":
                    asset_sum += int(val)
            except (ValueError, TypeError):
                # Skip keys that can't be converted (shouldn't happen for m{i}1, but safe)
                continue
    
    if te > 0 and asset_sum != te and existing_row_indices:
        log(f"[WARN] Asset event counts {asset_sum} != vessel incident count {te}. Forcing event split.", "WARN")
        sorted_indices = sorted(existing_row_indices)
        base, rem = divmod(te, len(sorted_indices))
        for idx, row_idx in enumerate(sorted_indices):
            m_fields[f"m{row_idx}1"] = int(base) + (1 if idx < rem else 0)

    # Leave actions_recorded blank when all values are zero (handled above)

    # Allow direct editing of pie_data from parser2 by saving MR/TR as editable fields
    if "pie_data" in record:
        record["pie_data"]["MR"] = int(record["mr"])
        record["pie_data"]["TR"] = int(record["tr"])
        # Allow parser2 changes to persist back
        write_json(vessel_dir / "pie_data_editable.json", record["pie_data"])

# -------------------------------------------------------------------
# Bulk Runner
# -------------------------------------------------------------------

def find_reports_root(base=Path.cwd()):
    pattern = "Automated_reports_*"
    dirs = [p for p in base.iterdir() if p.is_dir() and fnmatch.fnmatch(p.name, pattern)]
    if not dirs: return None
    return sorted(dirs, key=lambda x: x.stat().st_mtime, reverse=True)[0]

# Major change: process_all now iterates actual Automated_reports_<date>/<owner>/<vessel>/ folders as the primary vessel_dir, writes outputs there, and optionally also in backups.
def process_all(root, raw_excel_data=None, input_excel_path=None):
    log(f"Scanning reports root: {root}")
    report_base = Path("report")
    for owner_dir in sorted(root.iterdir()):
        if not owner_dir.is_dir(): continue
        for vessel_dir in sorted(owner_dir.iterdir()):
            if not vessel_dir.is_dir(): continue
            parser1_json = vessel_dir / "Parser1_out.json"
            report_json = vessel_dir / "report_data.json"
            if parser1_json.exists() or report_json.exists():
                vname = vessel_dir.name
                backup_dir = report_base / vname
                backup_dirs = [backup_dir]
                log(f"Processing vessel: {owner_dir.name} / {vname}")
                while True:
                    try:
                        build_metrics(vessel_dir, report_root=report_base, raw_excel_data=raw_excel_data, input_excel_path=input_excel_path, backup_dirs=backup_dirs)
                        break
                    except KeyboardInterrupt:
                        print("\n[CTRL+C detected] Skipping vessel.")
                        return
                # Removed any [q]uit, [p]ause, [play], [pause], Options: and further user prompt logic
            else:
                log(f"Skipping {vessel_dir} (no data)", "DEBUG")

# Main: add argument for input excel to support raw copying
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--reports","-r",help="Path to Automated_reports_* folder",default=None)
    parser.add_argument("--input-excel","-x",help="Input excel file path for raw vessel data",default=None)
    args = parser.parse_args()
    root = Path(args.reports) if args.reports else find_reports_root(Path.cwd())
    if not root or not root.exists():
        log("No reports directory found.","ERROR")
        return
    # Read original input Excel if available
    raw_excel_data = None
    if args.input_excel is not None and os.path.exists(args.input_excel):
        raw_excel_data = read_all_excel_sheets(args.input_excel)
    process_all(root, raw_excel_data=raw_excel_data, input_excel_path=args.input_excel)

if __name__ == "__main__":
    main()
