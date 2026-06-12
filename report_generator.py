#!/usr/bin/env python3
# coding: utf-8
"""
PRE-CONFIGURED REPORTING TEMPLATES  v1.0
Agrobit S.r.l.

Generic, data-driven generator of compliance and sustainability reports.

A report is the combination of:
  * a TEMPLATE (JSON) - defines the report type, its sections and the fields of
    each section. Templates are plain data, so new report types or fields can be
    added without changing the code, and existing ones can be adapted to other
    crops or regions.
  * a DATA file (JSON) - supplies the values that fill the template.

Product-specific sections (e.g. quality parameters) select their fields from a
"variants" map according to the data field "product_type" (fruit / olive_oil /
wine / ...), so the same template adapts to different products.

Output: a Word (.docx) document.

Usage:
  python report_generator.py --template pgi_certification \
                             --data data/example_cherry_lari.json \
                             --output out/report.docx

  # list available templates
  python report_generator.py --list
"""

import argparse
import json
from pathlib import Path

from docx import Document
from docx.shared import Pt, RGBColor

GREEN = RGBColor(0x1F, 0x6E, 0x3E)
TEMPLATES_DIR = Path(__file__).resolve().parent / "templates"


def load_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def resolve_template(name_or_path):
    """Accept a template name (looked up in templates/) or a direct path."""
    p = Path(name_or_path)
    if p.exists():
        return p
    cand = TEMPLATES_DIR / (name_or_path if name_or_path.endswith(".json")
                            else name_or_path + ".json")
    if cand.exists():
        return cand
    raise FileNotFoundError(f"Template not found: {name_or_path}")


def list_templates():
    return sorted(t.stem for t in TEMPLATES_DIR.glob("*.json"))


def section_fields(section, data):
    """Return the list of fields for a section, expanding product variants."""
    fields = list(section.get("fields", []))
    if section.get("product_specific"):
        ptype = str(data.get("product_type", "")).lower()
        variants = section.get("variants", {})
        fields += variants.get(ptype, variants.get("default", []))
    return fields


def fmt_value(value):
    if value is None:
        return ""
    if isinstance(value, (list, tuple)):
        return ", ".join(str(v) for v in value)
    if isinstance(value, bool):
        return "Yes" if value else "No"
    return str(value)


def build_report(template, data, output_path):
    values = data.get("values", data)
    doc = Document()
    base = doc.styles["Normal"]
    base.font.name = "Calibri"
    base.font.size = Pt(11)

    # Title
    title = data.get("report_title") or template.get("report_type", "Report")
    h = doc.add_heading(title, level=0)
    for r in h.runs:
        r.font.color.rgb = GREEN

    # Subtitle / provenance line
    sub = template.get("subtitle")
    if sub:
        p = doc.add_paragraph()
        r = p.add_run(sub)
        r.italic = True

    # Sections
    for section in template.get("sections", []):
        sh = doc.add_heading(section["title"], level=1)
        for r in sh.runs:
            r.font.color.rgb = GREEN
        fields = section_fields(section, data)
        if not fields:
            continue
        table = doc.add_table(rows=0, cols=2)
        table.style = "Table Grid"
        for f in fields:
            cells = table.add_row().cells
            lab = cells[0].paragraphs[0].add_run(f["label"])
            lab.bold = True
            unit = f.get("unit")
            label_extra = f" ({unit})" if unit else ""
            if label_extra:
                cells[0].paragraphs[0].add_run(label_extra)
            val = fmt_value(values.get(f["key"]))
            cells[1].text = val if val else f.get("placeholder", "")
        doc.add_paragraph("")  # spacing

    # Footer note
    note = template.get("footer")
    if note:
        p = doc.add_paragraph()
        r = p.add_run(note)
        r.italic = True
        r.font.size = Pt(9)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def main():
    ap = argparse.ArgumentParser(description="Agrobit Pre-Configured Reporting Templates")
    ap.add_argument("--template", help="template name (see --list) or path to a template JSON")
    ap.add_argument("--data", help="path to the data JSON")
    ap.add_argument("--output", help="output .docx path")
    ap.add_argument("--list", action="store_true", help="list available templates and exit")
    args = ap.parse_args()

    if args.list:
        print("Available templates:")
        for t in list_templates():
            print(f"  - {t}")
        return

    if not args.template or not args.data:
        ap.error("--template and --data are required (or use --list)")

    template = load_json(resolve_template(args.template))
    data = load_json(args.data)
    out = args.output or f"{Path(args.data).stem}_{Path(args.template).stem}.docx"
    path = build_report(template, data, out)
    print(f"Report written to {path}")


if __name__ == "__main__":
    main()
