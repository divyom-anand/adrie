#!/usr/bin/env python3
"""Update all vessel report pie charts with TR/MR counts.

Usage:
    python update_pie_trmr.py [path_to_Automated_reports_*]

If no path is provided, the most recent Automated_reports_* folder
in the current working directory is used.
"""

from __future__ import annotations

import sys
import json
from pathlib import Path
import glob

try:
    from spire.doc import Document  # type: ignore
except Exception as exc:  # pragma: no cover - optional dependency
    Document = None
    LOAD_ERROR = exc
else:
    LOAD_ERROR = None


def latest_reports_root(base: Path) -> Path | None:
    candidates = sorted(base.glob("Automated_reports_*"), key=lambda p: p.stat().st_mtime, reverse=True)
    return candidates[0] if candidates else None


def load_metrics(vessel_dir: Path) -> dict:
    metrics_path = vessel_dir / "metrics.json"
    if not metrics_path.exists():
        return {}
    try:
        data = json.loads(metrics_path.read_text())
        if isinstance(data, list) and data:
            return data[0]
        if isinstance(data, dict):
            return data
    except Exception:
        return {}
    return {}


def replace_placeholders(doc_path: Path, tr: int, mr: int, trr: str | None = None, mrr: str | None = None) -> None:
    if Document is None:
        raise RuntimeError(f"Spire.Doc not available: {LOAD_ERROR}")
    document = Document()
    document.LoadFromFile(str(doc_path))
    document.Replace("{{TR}}", str(tr), False, True)
    document.Replace("{{MR}}", str(mr), False, True)
    if trr is not None:
        document.Replace("{{TRR}}", str(trr), False, True)
    if mrr is not None:
        document.Replace("{{MRR}}", str(mrr), False, True)
    document.SaveToFile(str(doc_path))
    document.Close()


def process_reports(root: Path) -> None:
    if Document is None:
        raise RuntimeError(f"Spire.Doc not available: {LOAD_ERROR}")

    for owner_dir in sorted(p for p in root.iterdir() if p.is_dir()):
        for vessel_dir in sorted(p for p in owner_dir.iterdir() if p.is_dir()):
            metrics = load_metrics(vessel_dir)
            if not metrics:
                continue
            tr = int(metrics.get("tr", 0))
            mr = int(metrics.get("mr", 0))
            trr = metrics.get("trr")
            mrr = metrics.get("mrr")
            for doc_path in glob.glob(str(vessel_dir / "*.docx")):
                try:
                    replace_placeholders(Path(doc_path), tr, mr, trr, mrr)
                    print(f"Updated {doc_path} with TR={tr}, MR={mr}")
                except Exception as exc:  # pragma: no cover - logging only
                    print(f"Warning: failed to update {doc_path}: {exc}")


def main() -> None:
    if Document is None:
        print(f"Spire.Doc not available: {LOAD_ERROR}")
        sys.exit(1)

    if len(sys.argv) > 1:
        reports_root = Path(sys.argv[1]).expanduser().resolve()
        if not reports_root.exists():
            print(f"Given path does not exist: {reports_root}")
            sys.exit(1)
    else:
        reports_root = latest_reports_root(Path.cwd())
        if reports_root is None:
            print("No Automated_reports_* directory found.")
            sys.exit(1)

    process_reports(reports_root)


if __name__ == "__main__":
    main()
