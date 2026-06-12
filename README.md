# Pre-Configured Reporting Templates

Agrobit S.r.l. — SmartCherry sub-innovation project (SIP10, code RZTHQ),
OpenAgri Open Call, Horizon Europe Grant Agreement No. 101134083.

A generic, data-driven generator of **compliance** and **sustainability** reports
for agriculture. It implements the OpenAgri SmartCherry "pre-configured reporting
templates" component: code that creates generic templates for compliance
reporting (e.g. PGI/DOP certification, sustainability metrics) that can be adapted
to other crops or regions.

## How it works

A report is the combination of two plain-JSON inputs:

- a **template** (`templates/*.json`) — defines the report type, its sections and
  the fields of each section;
- a **data** file (`data/*.json`) — supplies the values that fill the template.

Because templates are data (not code), you can add new report types, sections or
fields, or adapt an existing template to another crop/region, without touching
the Python. Product-specific sections (e.g. quality parameters) pick their fields
from a `variants` map according to the data field `product_type`
(`fruit` / `olive_oil` / `wine` / ...), so one template adapts to several products.

Output: a Word (`.docx`) document.

## Install

```bash
python -m venv venv && source venv/bin/activate
pip install -r requirements.txt
```

## Usage

```bash
# list available templates
python report_generator.py --list

# PGI/DOP certification report
python report_generator.py --template pgi_certification \
    --data data/example_cherry_lari.json --output out/pgi.docx

# sustainability report
python report_generator.py --template sustainability \
    --data data/example_sustainability_cherry.json --output out/sustainability.docx
```

## Included templates

- `templates/pgi_certification.json` — PGI/DOP certification report, structured as:
  Designation identification, Production Area, Specifications, Production yield,
  and product-specific Quality parameters (fruit / olive oil / wine).
- `templates/sustainability.json` — sustainability metrics report: identification,
  input use and resource efficiency, carbon and energy, biodiversity and soil,
  certifications and standards.

## Adding a new report type

1. Copy a template JSON and edit its `sections` / `fields` (each field has a
   `key`, a `label`, and optional `unit` and `placeholder`).
2. Provide a data JSON with a `values` object keyed by the field `key`s (and a
   `product_type` if the template has product-specific sections).
3. Run `report_generator.py` with the new template and data.

## Files

- `report_generator.py` — the generator (CLI + functions)
- `templates/` — report template definitions (JSON)
- `data/` — example input data (JSON)
- `examples/` — example generated reports (DOCX)
- `out/` — default output directory (git-ignored)

## Requirements

- Python 3.10+
- python-docx

## License

Apache License 2.0 — see [`LICENSE`](LICENSE). Copyright 2026 Agrobit S.r.l.

Developed within the SmartCherry sub-innovation project (SIP10, code RZTHQ)
funded by the OpenAgri Open Call under the European Union's Horizon Europe
research and innovation programme, Grant Agreement No. 101134083.
