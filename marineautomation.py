#!/usr/bin/env python3
"""
marineautomation.py — Full Automation with Live Progress, Stats, and Rebuild Support

Flow:
1️⃣ Run Parser 1 main script (script.py) → shows live progress and stats
2️⃣ Run metrics.py → progress + stats
3️⃣ Generate reports (parser2.py)
4️⃣ Detect *_missing.json → ask user to update, rebuild reports
5️⃣ Zip all completed reports
"""

import argparse, subprocess, sys, json, shlex, re, time, zipfile, threading
import os, io
import builtins as _builtins
from pathlib import Path
from datetime import datetime

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────
def _init_output_encoding():
    """Ensure printing never crashes on Windows cp1252 by forcing UTF-8 with fallback.

    We reconfigure stdout/stderr to utf-8 when possible and wrap print to
    replace characters that cannot be encoded in the active console code page.
    """
    try:
        # Prefer utf-8 output; replace any un-encodable characters
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
        if hasattr(sys.stderr, "reconfigure"):
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")  # type: ignore[attr-defined]
    except Exception:
        # If reconfigure isn't supported or fails, continue with a safe print wrapper
        pass

    # If reconfigure is unavailable (older consoles), try to re-wrap the streams explicitly
    try:
        if not hasattr(sys.stdout, "reconfigure") and hasattr(sys.stdout, "buffer"):
            sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")  # type: ignore[assignment]
        if not hasattr(sys.stderr, "reconfigure") and hasattr(sys.stderr, "buffer"):
            sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")  # type: ignore[assignment]
    except Exception:
        # Non-fatal; keep going with safe print
        pass

    # Ensure child Python processes default to UTF-8 I/O as well
    try:
        os.environ.setdefault("PYTHONIOENCODING", "utf-8")
    except Exception:
        pass

    active_encoding = (getattr(sys.stdout, "encoding", None) or "utf-8")

    def _safe_str(obj):
        s = str(obj)
        try:
            return s.encode(active_encoding, errors="replace").decode(active_encoding, errors="replace")
        except Exception:
            # Last resort: utf-8 replacement
            return s.encode("utf-8", errors="replace").decode("utf-8", errors="replace")

    # Preserve the original print to avoid recursion when we monkey-patch
    original_print = _builtins.print

    def _print_safe(*args, **kwargs):
        original_print(*(_safe_str(a) for a in args), **kwargs)

    # Monkey-patch builtins.print so every print in this script is safe
    _builtins.print = _print_safe


_init_output_encoding()

BASE_DIR = Path(__file__).resolve().parent
PARSER1_DIR = BASE_DIR / "Parser 1" / "Script"
METRICS_SCRIPT = PARSER1_DIR / "metrics.py"
PARSER1_SCRIPT = PARSER1_DIR / "script.py"
PARSER2_SCRIPT = BASE_DIR / "parser2" / "parser2.py"
PARSER2_TEMPLATE = BASE_DIR / "parser2" / "template-marine.docx"
REPORT_DIR = BASE_DIR / "report"
AUTOMATED_PATTERN = "Automated_reports_"

# ─────────────────────────────────────────────
# UTILITY FUNCTIONS
# ─────────────────────────────────────────────
def log(msg, level="INFO"):
    color = {"INFO": "\033[96m", "WARN": "\033[93m", "ERR": "\033[91m", "OK": "\033[92m"}
    reset = "\033[0m"
    print(f"{color.get(level,'')}{msg}{reset}")

def run_with_live_output(cmd, cwd=None, label=None):
    """Run a command and stream stdout live with basic progress parsing."""
    if isinstance(cmd, str):
        args = shlex.split(cmd)
    else:
        args = [str(c) for c in cmd]
    if label:
        print(f"\n🔹 {label}")
    start = datetime.now()

    process = subprocess.Popen(
        args,
        cwd=cwd,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8",
        errors="replace",
        bufsize=1,
    )
    assert process.stdout is not None
    stats = {"warnings": 0, "errors": 0, "lines": 0, "hidden": 0}

    tick = 0
    highlight_terms = (
        "found sheets",
        "processing",
        "processed",
        "saved",
        "generated",
        "repository",
        "loaded",
        "duplicate",
        "warning",
        "error",
        "stats",
        "summary",
    )

    for line in process.stdout:
        line = line.strip()
        if not line:
            continue
        stats["lines"] += 1

        # Highlight common progress lines
        if line.startswith("[") and "]" in line:
            print("   ", line)
        elif "duplicate" in line.lower():
            stats["warnings"] += 1
            log(line, "WARN")
        elif "error" in line.lower() or "traceback" in line.lower():
            stats["errors"] += 1
            log(line, "ERR")
        elif "found sheets" in line.lower():
            log(f"📘 {line}", "INFO")
        elif "processed" in line.lower() or "rows" in line.lower():
            log(f"📈 {line}", "OK")
        elif "updating repository" in line.lower():
            log(f"💾 {line}", "INFO")
        elif "incident" in line.lower() or "hardware" in line.lower() or "software" in line.lower():
            log(f"⚙️ {line}", "INFO")
        else:
            # compact mode: only show occasional dot for non-highlight lines
            if any(term in line.lower() for term in highlight_terms):
                print("   ", line)
            else:
                stats["hidden"] += 1
                tick += 1
                if tick % 40 == 0:
                    print("   …")

    process.wait()
    dur = (datetime.now() - start).total_seconds()
    print(f"\n✅ {label} finished in {dur:.1f}s — {stats['lines']} lines, {stats['warnings']} warnings, {stats['errors']} errors.\n")
    return process.returncode == 0

def prompt_continue(msg="Continue (Y/n)? "):
    ans = input(f"\n{msg}").strip().lower()
    if ans in ["n", "no", "q", "quit"]:
        print("🛑 Process aborted by user.")
        sys.exit(0)

def find_reports_root(base):
    roots = sorted(
        [p for p in base.iterdir() if p.is_dir() and p.name.startswith(AUTOMATED_PATTERN)],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    # Return the most recent folder (first after reverse sort)
    return roots[0] if roots else None

def wait_for_reports_folder(base, timeout=180):
    print("⏳ Waiting for Automated_reports_* folder...", end="", flush=True)
    start = time.time()
    while time.time() - start < timeout:
        folder = find_reports_root(base)
        if folder:
            print(f"\n✅ Detected {folder}")
            return folder
        print(".", end="", flush=True)
        time.sleep(2)
    print("\n❌ Timeout waiting for Automated_reports_* folder.")
    return None

def iter_vessels(root):
    for owner in sorted(root.iterdir()):
        if not owner.is_dir():
            continue
        for vessel in sorted(owner.iterdir()):
            if vessel.is_dir():
                yield owner, vessel

def safe_read_json(path):
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None

# ─────────────────────────────────────────────
# MAIN STEPS
# ─────────────────────────────────────────────
def step1_parser1(excel_path):
    print("\n────────────────────────────────────────────")
    print("[1/4] Running Parser 1 main script (script.py)")
    print("────────────────────────────────────────────")
    abs_excel = excel_path.resolve()
    ok = run_with_live_output(
        [sys.executable, str(PARSER1_SCRIPT), str(abs_excel)],
        cwd=PARSER1_DIR,
        label=f"Running script.py with {abs_excel.name}"
    )
    if not ok:
        log("⚠️  Parser 1 reported issues but may have generated partial data.", "WARN")
    folder = wait_for_reports_folder(PARSER1_DIR)
    if not folder:
        log("No Automated_reports_* folder created.", "ERR")
    return folder

def step2_metrics(reports_root):
    print("\n────────────────────────────────────────────")
    print("[2/4] Building Metrics (metrics.py)")
    print("────────────────────────────────────────────")
    ok = run_with_live_output(
        [sys.executable, str(METRICS_SCRIPT)],
        cwd=PARSER1_DIR,
        label="Running metrics.py"
    )
    if not ok:
        log("⚠️  Metrics script encountered errors — review above.", "WARN")

def step3_reports(reports_root):
    print("\n────────────────────────────────────────────")
    print("[3/4] Generating Vessel Reports")
    print("────────────────────────────────────────────")
    if not reports_root or not reports_root.exists():
        log("No reports folder found; cannot continue.", "ERR")
        return 0, 0

    REPORT_DIR.mkdir(exist_ok=True)
    vessels = list(iter_vessels(reports_root))
    total, success = len(vessels), 0
    start = datetime.now()
    for i, (owner, vessel) in enumerate(vessels, 1):
        metrics = vessel / "metrics.json"
        if not metrics.exists():
            log(f"[{i}/{total}] {vessel.name}: metrics.json missing → skipped", "WARN")
            continue
        data = safe_read_json(metrics)
        vname = data[0].get("vname") if isinstance(data, list) and data else vessel.name
        safe_vname = re.sub(r"[^\w\-_\. ]", "_", str(vname))
        out_docx = REPORT_DIR / f"{safe_vname}-Report.docx"
        print(f"\n[{i}/{total}] {owner.name}/{vessel.name} → {out_docx.name}")
        cmd = [sys.executable, str(PARSER2_SCRIPT), str(metrics), str(PARSER2_TEMPLATE), str(out_docx)]
        subprocess.run(cmd, cwd=BASE_DIR, text=True, encoding="utf-8", errors="replace")
        success += 1
        done_ratio = i / total
        elapsed = (datetime.now() - start).total_seconds()
        eta = (elapsed / done_ratio * (1 - done_ratio)) if done_ratio > 0 else 0
        print(f"     Progress: {i}/{total} ({done_ratio*100:.0f}%)  ETA: {eta/60:.1f} min")
    return total, success

def step_check_missing_and_rebuild(reports_root):
    print("\n────────────────────────────────────────────")
    print("[Post-Processing] Checking for Missing Variables")
    print("────────────────────────────────────────────")
    missing_files = list(reports_root.rglob("*_missing.json"))
    if not missing_files:
        print("✅ No missing variable files detected. All reports complete.")
        return
    print(f"⚠️  Detected {len(missing_files)} vessels with missing variables.")
    for f in missing_files:
        print(f"  • {f}")
    while True:
        ans = input("\nHave you updated all missing data? (yes/no): ").strip().lower()
        if ans in ("yes", "y"):
            print("🔁 Rebuilding corrected reports...")
            for mf in missing_files:
                try:
                    with open(mf, "r", encoding="utf-8") as f:
                        mdata = json.load(f)
                    vname = mdata.get("vessel", mf.stem.replace("_missing", ""))
                    vessel_dir = mf.parent
                    metrics = vessel_dir / "metrics.json"
                    out_docx = REPORT_DIR / f"{vname}-Report.docx"
                    cmd = [sys.executable, str(PARSER2_SCRIPT), str(metrics), str(PARSER2_TEMPLATE), str(out_docx)]
                    subprocess.run(cmd, cwd=BASE_DIR, text=True, encoding="utf-8", errors="replace")
                    print(f"✅ Rebuilt report for {vname}")
                    mf.unlink(missing_ok=True)
                except Exception as e:
                    log(f"⚠️ Failed to rebuild {mf}: {e}", "WARN")
            break
        else:
            print("Please fill in missing values and then answer 'yes'.")
            time.sleep(5)

def step4_zip(excel_path):
    zip_name = Path(excel_path).stem + ".zip"
    zip_path = REPORT_DIR / zip_name
    print("\n────────────────────────────────────────────")
    print("[4/4] Creating ZIP Archive")
    print("────────────────────────────────────────────")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in REPORT_DIR.glob("*.docx"):
            zf.write(f, f.name)
    log(f"✅ Created ZIP: {zip_path}", "OK")
    return zip_path

# ─────────────────────────────────────────────
# MAIN EXECUTION
# ─────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser(description="Marine Automation Orchestrator with Stats & Missing Rebuild")
    ap.add_argument("--excel", "-e", required=True, help="Path to input Excel file")
    args = ap.parse_args()
    excel = Path(args.excel)
    if not excel.exists():
        log(f"Input Excel file not found: {excel}", "ERR")
        sys.exit(1)

    reports_root = step1_parser1(excel)
    if not reports_root:
        log("Parser 1 failed; aborting.", "ERR")
        sys.exit(1)

    prompt_continue("Parser 1 completed. Continue to Metrics (Y/n)? ")
    step2_metrics(reports_root)
    prompt_continue("Metrics generation complete. Continue to report creation (Y/n)? ")

    total, success = step3_reports(reports_root)
    step_check_missing_and_rebuild(reports_root)
    step4_zip(excel)

    print("\n────────────────────────────────────────────")
    print(f"🏁 Finished: {success}/{total} reports created (including rebuilt)")
    print(f"📦 Reports zipped successfully → /report/{Path(excel).stem}.zip")
    print("────────────────────────────────────────────")

if __name__ == "__main__":
    main()
