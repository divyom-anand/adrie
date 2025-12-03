──────────────────────────────────────────────
 MARINE AUTOMATION REPORTING SYSTEM
──────────────────────────────────────────────

📦 PURPOSE
──────────────────────────────────────────────
This project automates end-to-end vessel cybersecurity reporting:
1️⃣ Parse and process Excel input data from ships.
2️⃣ Generate standardized metrics and JSON files.
3️⃣ Render vessel-wise Word reports using a marine template.
4️⃣ Create consolidated outputs and logs for review.


🧩 PREREQUISITES & INSTALLATION
──────────────────────────────────────────────
Install Python 3.11+ and pip, then run:

    pip install pandas openpyxl docxtpl python-docx matplotlib jinja2

Optional (for debugging):

    pip install rich colorama tqdm


💡 SUPPORTED FILES
──────────────────────────────────────────────
Input:
   • Complete event log.xlsx        → raw data for all vessels
   • template-marine.docx           → report layout
   • dummy.json                     → variable schema reference

Output:
   • Automated_reports_* (generated)
   • report/*.docx                  → final vessel reports
   • *_missing.json                 → per-vessel missing variable log
   • consolidated_report_data.xlsx  → owner-level summaries


📂 DIRECTORY STRUCTURE
──────────────────────────────────────────────
project_root/
├── Complete event log.xlsx           ← Input Excel (master)
├── marineautomation.py               ← Main orchestrator
├── Parser 1/
│   └── Script/
│       ├── script.py                ← Data processor for Excel
│       ├── metrics.py               ← Metrics & risk calculator
│       ├── calculator.py            ← Risk math logic helper
│       └── repo/
│           └── repository.xlsx      ← Asset repository reference
└── parser2/
    ├── parser2.py                   ← Report renderer (template engine)
    ├── template-marine.docx         ← Jinja2-based report layout
    ├── dummy.json                   ← Variable map (reference schema)
    └── mapping.txt                  ← Variable explanations

──────────────────────────────────────────────
⚙️ WORKFLOW OVERVIEW

──────────────────────────────────────────────

🔹 STEP 1 — Run the Automation

From the project root:

python3 marineautomation.py --excel "Complete event log.xlsx"


This runs all stages in sequence:

1️⃣ script.py (Parser 1)

Reads the Excel file

Processes “incident”, “software”, “hardware” sheets

Cleans duplicates, merges data

Creates Automated_reports_<timestamp> folder

Exports Parser1_out.json and report_data.json per vessel

2️⃣ metrics.py

Analyzes JSON output from Parser 1

Invokes calculator.py to compute:
▫ Likelihood (L)
▫ Consequence (C_adj)
▫ Raw and Residual Risk (R_raw, R_final)

Saves metrics.json for each vessel

3️⃣ parser2.py

Loads each vessel’s metrics.json

Renders final .docx report using template-marine.docx

Builds tables (Assets, Software, Top Installed)

Adds charts and numeric summaries

Saves final report in /report/<Vessel>-Report.docx

Logs missing fields in <Vessel>_missing.json

4️⃣ marineautomation.py

Orchestrates all above scripts in order

Tracks progress, ETA, and errors

Pauses between major steps

After all reports → compresses /report into a ZIP archive

Displays completion summary

🧮 FILE DESCRIPTIONS

──────────────────────────────────────────────

📘 script.py

Purpose:

Primary Excel data parser

Extracts and normalizes data from “incident”, “hardware”, “software” sheets

Builds structured JSON outputs (Parser1_out.json, report_data.json)

Updates or creates repository.xlsx under /repo/

Key Outputs:

Automated_reports_<date>/Owner/Vessel/Parser1_out.json

processed_data.xlsx (summary)

📘 calculator.py

Purpose:

Provides risk computation formulas for metrics.

Defines: Likelihood Bands, Consequence Adjustments, Risk Matrices.

Independent logic used by metrics.py.

Example Function:

def calculate_risk(EPA, HKH_norm, L, C_base):
    ...
    return R_raw, R_final

📘 metrics.py

Purpose:

Aggregates vessel data from Parser 1 outputs.

Uses calculator.py for risk scoring.

Computes metrics like:

Total Assets

Events per Asset

Hostile Hits

Critical Assets touched

Risk Bands (High/Medium/Low)

Exports metrics.json per vessel.

Output Path:
Automated_reports_<date>/<Owner>/<Vessel>/metrics.json

📘 parser2.py

Purpose:

Generates final Word (.docx) reports from metrics.json data.

Uses Jinja2 template (template-marine.docx).

Automatically handles:

Undefined variables → replaced with “N/A”

Numeric conversion → prevents math type errors

Pie chart rendering → InlineImage in report

Table extraction → from “m00”, “pro00”, “ts00” key sets

Outputs:

/report/<Vessel>-Report.docx

<Vessel>_missing.json (for missing placeholders)

📘 marineautomation.py

Purpose:

Full pipeline orchestrator.

Runs Parser 1 → metrics.py → parser2.py in sequence.

Waits between phases, shows status & elapsed time.

Compresses final /report directory into a ZIP file.

Logs skipped or error vessels.

Usage:

python3 marineautomation.py --excel "Complete event log.xlsx"

🧰 MAINTENANCE & FIXES

──────────────────────────────────────────────

🔧 If jinja2.exceptions.UndefinedError occurs:

Means a variable (like C_base, fr_val) is missing in JSON.

Check <Vessel>_missing.json for details.

Update metrics JSON or dummy.json to include missing key.

🔧 If “unsupported operand type(s) for -: 'str' and 'str'”:

Means numeric fields (like rr_val, fr_val) were strings.

Ensure latest parser2.py version is used — it auto-converts numerics.

🔧 If Excel not found:

Ensure Complete event log.xlsx is in the project root.

🔧 If no report generated:

Check /Automated_reports_*/<Owner>/<Vessel>/metrics.json exists and is valid JSON.

🔧 If OneDrive/Sync issues:

Move the project folder out of “Cloud synced” directories (e.g., to D:\Automation).

🧱 ADDING NEW VESSELS OR OWNERS

──────────────────────────────────────────────

Place new vessel data in the Excel input file.

Re-run:

python3 marineautomation.py --excel "Complete event log.xlsx"


Reports auto-generate for all new vessels.

🧾 LOGS AND OUTPUTS

──────────────────────────────────────────────

File / Folder   Description
/report/*.docx  Final vessel reports
/report/*.zip   Zipped report archive
*_missing.json  Missing variable logs
/Automated_reports_*    Intermediate data storage
/repo/repository.xlsx   Maintained asset master file
🧩 HOW TO EXTEND

──────────────────────────────────────────────

Update dummy.json to add new placeholders.

Add new computed metrics to metrics.py (e.g., backup ratio, patch status).

Update template-marine.docx to show new fields:

{{ new_metric_name }}

📜 VERSIONING AND BACKUP

──────────────────────────────────────────────
Recommended folder naming:

Automation_Reports_YYYYMMDD/
    ├── Input/
    ├── Output/
    ├── Logs/
    └── Templates/


Always keep:

template-marine.docx under /parser2/

repository.xlsx under /Parser 1/Script/repo/

A backup ZIP of /report/ after every run.