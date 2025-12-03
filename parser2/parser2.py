#!/usr/bin/env python3
"""
parser2.py — Marine Vessel Report Renderer (Safe Math + Auto Recovery)

Fixes:
 ✅ Prevents 'c' undefined / math variable errors
 ✅ Converts numeric strings safely
 ✅ Missing math operands default to 0
 ✅ Works on any system (relative paths)
 ✅ Fallback reports are metadata-rich
"""

import sys, json, re, time, tempfile, os
from pathlib import Path
from datetime import datetime
from collections import defaultdict
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from docx import Document
from jinja2 import Environment, Undefined
import warnings
import matplotlib.pyplot as plt

# ─────────────────────────────────────────────
# PATH SETUP (relative)
# ─────────────────────────────────────────────
SCRIPT_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPT_DIR.parent
TEMPLATE_FILE = SCRIPT_DIR / "template-marine.docx"
REPORT_DIR = PROJECT_ROOT / "report"
REPORT_DIR.mkdir(exist_ok=True)

# ─────────────────────────────────────────────
# SAFE UNDEFINED HANDLER
# ─────────────────────────────────────────────
class SafeUndefined(Undefined):
    def _fail_with_undefined_error(self, *a, **kw): return 0  # treat undefined as 0 for math
    def __getattr__(self, name): return 0
    def __str__(self): return "N/A"
    __add__ = __radd__ = __sub__ = __rsub__ = __mul__ = __rmul__ = \
    __truediv__ = __rtruediv__ = __floordiv__ = __rfloordiv__ = \
    __mod__ = __rmod__ = __pow__ = __rpow__ = lambda *a, **kw: 0

# ─────────────────────────────────────────────
# HELPER FUNCTIONS
# ─────────────────────────────────────────────
def to_num(v):
    """Convert numeric-like strings to numbers safely."""
    if isinstance(v, str):
        try:
            if re.match(r"^-?\d+(\.\d+)?$", v.strip()):
                return float(v) if "." in v else int(v)
        except Exception:
            pass
    return v

def convert_all(obj):
    """Recursively convert numeric strings inside dicts/lists."""
    if isinstance(obj, dict):
        return {k: convert_all(to_num(v)) for k, v in obj.items()}
    elif isinstance(obj, list):
        return [convert_all(to_num(i)) for i in obj]
    else:
        return to_num(obj)

def sanitize_math_fields(data):
    """Ensure all numeric/math fields exist and are numeric."""
    likely_math = [k for k in data.keys() if re.search(r"(_val|C_|c_|rr_|fr_|L_|EPA|CE)", k)]
    for key in likely_math:
        val = data.get(key)
        if val in [None, "N/A", "", "null"]:
            data[key] = 0
        elif isinstance(val, str) and not val.replace('.', '', 1).isdigit():
            data[key] = 0
    return data

def extract_mxy_tables(flat_dict):
    """Auto-assemble matrix-like data from keys such as m00, pro00, ts00 and multi-digit rows like ts100."""
    # prefix + row-index (one or more digits) + column-index (single digit)
    pattern = re.compile(r"^([a-zA-Z]+)(\d+)(\d)$")
    groups = defaultdict(lambda: defaultdict(dict))
    for k, v in list(flat_dict.items()):
        m = pattern.match(k)
        if m:
            prefix, r, c = m.group(1), int(m.group(2)), int(m.group(3))
            groups[prefix][r][c] = v
    matrices = {}
    for prefix, rows in groups.items():
        if not rows:
            continue
        max_row = max(rows.keys())
        max_col = max(max(rc.keys()) for rc in rows.values())
        mat = []
        for r in range(max_row + 1):
            row = []
            for c in range(max_col + 1):
                row.append(rows.get(r, {}).get(c, ""))
            mat.append(row)
        matrices[prefix] = mat
    return matrices

def generate_pie_chart(pie_dict, out_path, dpi=150):
    """Generate pie chart from dict label->value."""
    labels = list(pie_dict.keys())
    values = [float(v) for v in pie_dict.values() if str(v).replace('.', '', 1).isdigit()]
    if not values:
        return
    fig, ax = plt.subplots(figsize=(4, 4), dpi=dpi)
    ax.pie(values, labels=labels, autopct="%1.1f%%", startangle=90)
    ax.axis("equal")
    plt.tight_layout()
    fig.savefig(out_path, bbox_inches="tight")
    plt.close(fig)

# ─────────────────────────────────────────────
# MAIN FUNCTION
# ─────────────────────────────────────────────
def main():
    if len(sys.argv) < 4:
        print("Usage: python parser2.py data.json template.docx output.docx")
        sys.exit(1)

    json_path, template_path, out_path = map(Path, sys.argv[1:4])
    if not json_path.exists():
        print(f"❌ JSON file not found: {json_path}")
        sys.exit(1)

    try:
        with open(json_path, "r", encoding="utf-8") as f:
            raw = json.load(f)
            data = raw[0] if isinstance(raw, list) and raw else raw
    except Exception as e:
        print(f"❌ Failed to read JSON: {e}")
        sys.exit(1)

    vname = data.get("vname", json_path.stem)
    owner = data.get("owner", "Unknown Owner")
    imo = data.get("imo", "N/A")
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    print(f"\n───────────────────────────────\nProcessing Vessel: {vname}\n───────────────────────────────")

    # Convert numeric strings and sanitize math fields
    data = convert_all(data)
    data = sanitize_math_fields(data)

    # Load template
    try:
        warnings.filterwarnings("ignore", message=r"pkg_resources is deprecated as an API\.")
        doc = DocxTemplate(template_path)
    except Exception as e:
        print(f"⚠️ Template load failed: {e}")
        doc = None

    # Auto-assemble matrix data
    matrices = extract_mxy_tables(data)
    context = dict(data)
    if "m" in matrices: context["assets"] = matrices["m"]
    if "pro" in matrices: context["risky_software"] = matrices["pro"]
    if "ts" in matrices: context["top_installed"] = matrices["ts"]

    # Pie chart
    if "pie_data" in context and isinstance(context["pie_data"], dict) and context["pie_data"]:
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        tmp.close()
        try:
            generate_pie_chart(context["pie_data"], tmp.name)
            context["pie_chart"] = InlineImage(doc, tmp.name, width=Mm(80))
        except Exception as e:
            print(f"⚠️ Pie chart generation failed: {e}")
        finally:
            pie_tmpfile = tmp.name
    else:
        context.setdefault("pie_chart", "")

    # Render safely
    try:
        env = Environment(undefined=SafeUndefined)
        doc.render(context, jinja_env=env)
        doc.save(out_path)
        print(f"✅ Report created → {out_path}")
        
        # Post-creation cleaning: replace N/A with blank and remove _[...] patterns
        try:
            docx_doc = Document(out_path)
            # Pattern to match _[...] including whitespace: _\s*\[.*?\]
            pattern_brackets = re.compile(r"_\s*\[.*?\]", re.IGNORECASE)
            pattern_na = re.compile(r"\bN/A\b", re.IGNORECASE)
            
            # Clean paragraphs and runs (preserve formatting by cleaning at run level)
            for paragraph in docx_doc.paragraphs:
                for run in paragraph.runs:
                    if run.text:
                        cleaned = pattern_na.sub('', run.text)
                        cleaned = pattern_brackets.sub('', cleaned)
                        if cleaned != run.text:
                            run.text = cleaned
            
            # Clean tables
            for table in docx_doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                if run.text:
                                    cleaned = pattern_na.sub('', run.text)
                                    cleaned = pattern_brackets.sub('', cleaned)
                                    if cleaned != run.text:
                                        run.text = cleaned
            
            docx_doc.save(out_path)
            print(f"✅ Report cleaned (N/A removed, _[...] patterns removed)")
        except Exception as clean_err:
            print(f"⚠️ Cleaning step failed (report still saved): {clean_err}")
            
    except Exception as e:
        print(f"⚠️ Render failed ({e}); creating fallback report.")
        d = Document()
        d.add_heading(f"⚠️ Render Failed — {vname}", level=1)
        d.add_paragraph(f"Owner: {owner}")
        d.add_paragraph(f"IMO: {imo}")
        d.add_paragraph(f"Time: {timestamp}")
        d.add_paragraph(f"Error: {e}")
        d.add_paragraph("Partial data recorded for investigation.")
        d.save(out_path)
        print(f"⚠️ Placeholder saved → {out_path}")

    # Cleanup pie file
    try:
        if "pie_tmpfile" in locals() and os.path.exists(pie_tmpfile):
            os.unlink(pie_tmpfile)
    except Exception:
        pass

if __name__ == "__main__":
    main()
