#!/usr/bin/env python3
"""
================================================================================
VESSEL RISK MATRIX CALCULATOR
================================================================================
Author : Satyaendra Singh (GMR Group)
Version: 2.0
Date   : 2025-10-21

DESCRIPTION:
-------------
This script calculates vessel-level cybersecurity risk metrics from JSON data 
exported by the metrics collector (`metrics.py`). It reads vessel-level data,
computes likelihood, consequence, mitigation, and overall risk ratings.

--------------------------------------------------------------------------------
CALCULATION LOGIC & CRITERIA
--------------------------------------------------------------------------------
Inputs expected from metrics.json:
    ta   = Total number of assets
    al   = Assets with logs/events
    hh   = Total hostile hits (events)
    te   = Total event denominator (defaults to ta)
    ca   = Total critical assets
    cae  = Critical assets exposed (optional)
    cat  = Critical assets touched
    backup_status = "fresh" or other string
    bl, del, qt, dinf, term = Event action counts (blocked, deleted, etc.)

Derived values:
---------------
1. **IM (Incidents Mitigated)** = bl + del + qt + dinf + term

2. **EPA (Event per Asset)** = te / al
3. **HKH_norm (Hostile Hits per Asset)** = hh / ta

4. **Likelihood (L)**:
       HKH_norm >= 15  → High (L_val=3)
       HKH_norm >= 5   → Medium (L_val=2)
       else            → Low (L_val=1)

5. **ACES (Asset Critical Exposure Score)** = cae / ta
   **UCHT (User Critical Host Touch ratio)** = cat / ca

6. **Consequence Base (C_base)**:
       ACES ≥ 0.5 or UCHT ≥ 0.5 → High (3)
       ACES ≥ 0.2 or UCHT ≥ 0.2 → Medium (2)
       else                      → Low (1)

7. **Backup Adjustment (c_adj_val)**:
       If backup_status == "fresh" → same as C_base
       else                        → C_base + 1 (max 3)

8. **Mitigation Ratio (MR)** = IM / HH
   **Control Effectiveness (CE)**:
       MR ≥ 0.75 → High (shift=+1)
       MR ≥ 0.3  → Medium (shift=0)
       else       → Low (shift=-1)

   Adjusted consequence after control (shifted_C) = clamp(C_adj_val + shift, 1–3)

9. **Raw Risk (rr)** = L_val * C_adj_val
   **Final (Residual) Risk (fr)** = L_val * shifted_C

   Risk level bands:
       ≤2 → Low
       ≤4 → Medium
       >4 → High

All results are written back into the same metrics.json file.

--------------------------------------------------------------------------------
ERROR HANDLING:
---------------
- Missing or None values are defaulted to safe values (0 or "fresh").
- Calculator will log incomplete records instead of failing.
- Output file is always updated, even if partial data is found.

--------------------------------------------------------------------------------
"""

import json
import math

def vessel_risk_matrix_final(json_path):
    # Load JSON safely
    try:
        with open(json_path, 'r', encoding='utf-8') as f:
            data = json.load(f)
    except Exception as e:
        print(f"❌ Failed to read JSON file {json_path}: {e}")
        return []

    if not isinstance(data, list):
        data = [data]

    updated_records = []

    for idx, rec in enumerate(data, start=1):
        # Graceful defaults for missing fields
        ta = rec.get("ta") or 0
        al = rec.get("al") or 0
        hh = rec.get("hh") or 0
        te = rec.get("te") or ta
        ca = rec.get("ca") or 0
        cae = rec.get("cae") or 0
        cat = rec.get("cat") or 0
        backup_status = rec.get("backup_status") or "fresh"

        bl = rec.get("bl") or 0
        delete = rec.get("del") or 0
        qt = rec.get("qt") or 0
        dinf = rec.get("dinf") or 0
        term = rec.get("term") or 0

        # --- Computed Inputs ---
        im = bl + delete + qt + dinf + term
        EPA = te / al if al > 0 else 0
        HKH_norm = hh / ta if ta > 0 else 0

        # --- Likelihood band ---
        if HKH_norm >= 15:
            L_val, L = 3, "High"
        elif HKH_norm >= 5:
            L_val, L = 2, "Medium"
        else:
            L_val, L = 1, "Low"

        # --- ACES & UCHT ---
        ACES = cae / ta if ta > 0 else 0
        UCHT = cat / ca if ca > 0 else 0

        # --- Consequence base ---
        if ACES >= 0.5 or UCHT >= 0.5:
            C_base = 3
        elif ACES >= 0.2 or UCHT >= 0.2:
            C_base = 2
        else:
            C_base = 1

        # --- Consequence after backups ---
        if isinstance(backup_status, str) and backup_status.lower() == "fresh":
            c_adj_val = C_base
        else:
            c_adj_val = min(C_base + 1, 3)

        if c_adj_val == 3:
            c_adj = "High"
        elif c_adj_val == 2:
            c_adj = "Medium"
        else:
            c_adj = "Low"

        # --- Mitigation ratio & Control Effectiveness ---
        MR = im / hh if hh > 0 else 0
        if MR >= 0.75:
            CE, shift = "High", 1
        elif MR >= 0.3:
            CE, shift = "Medium", 0
        else:
            CE, shift = "Low", -1

        shifted_C = max(1, min(3, c_adj_val + shift))

        # --- Risk values ---
        rr_val = L_val * c_adj_val
        fr_val = L_val * shifted_C

        def risk_label(v):
            if v <= 2:
                return "Low"
            elif v <= 4:
                return "Medium"
            else:
                return "High"

        rr = risk_label(rr_val)
        fr = risk_label(fr_val)

        # --- Log missing/invalid data (only None/blank considered missing, 0 is valid) ---
        missing = []
        for key in ["ta", "al", "hh", "ca", "cat", "cae"]:
            val = rec.get(key)
            if val is None or (isinstance(val, str) and val.strip() in ("", "NA", "N/A")):
                missing.append(key)
        if missing:
            print(f"⚠️  Vessel {rec.get('vname','Unknown')} missing fields: {', '.join(missing)}")

        # --- Append updated metrics ---
        rec.update({
            "im": im,
            "EPA": round(EPA, 8),
            "HKH_norm": round(HKH_norm, 8),

            "L": L,
            "L_val": L_val,

            "ACES": round(ACES, 8),
            "UCHT": round(UCHT, 8),

            "C_base": C_base,
            "c_adj": c_adj,
            "c_adj_val": c_adj_val,

            "MR": round(MR, 8),
            "CE": CE,
            "shift": shift,

            "rr": rr,
            "rr_val": round(rr_val, 2),

            "fr": fr,
            "fr_val": round(fr_val, 2)
        })

        updated_records.append(rec)

    # --- Save updated data back to file ---
    try:
        with open(json_path, 'w', encoding='utf-8') as f:
            json.dump(updated_records, f, indent=4, ensure_ascii=False)
        print(f"✅ Updated {len(updated_records)} record(s) in {json_path}")
    except Exception as e:
        print(f"❌ Failed to write updated JSON: {e}")

    return updated_records


# ---------------- Example usage ----------------
if __name__ == "__main__":
    # Provide a test file path or run from metrics.py automatically
    test_file = "metrics.json"
    vessel_risk_matrix_final(test_file)
