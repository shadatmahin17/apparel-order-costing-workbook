# Apparel Order Costing Workbook

A reusable Codex skill and Python generator for building a six-sheet apparel order costing and production tracker from a buyer tech pack and order data.

## What it creates

- Executive dashboard with order and cost summaries
- Color and size breakdown by purchase order and shipment wave
- Tech-pack pre-costing with line-level audit notes
- Advance and fund request schedule
- Production and TNA progress tracker
- Print-ready pre-cost sheet

## Project files

- `SKILL.md` - workflow, input schema, and costing rules for the Codex skill
- `build_apparel_order_workbook.py` - XLSX generator
- `requirements.txt` - Python dependencies

## Use

1. Install dependencies: `python -m pip install -r requirements.txt`
2. Create an `order.json` following the schema in `SKILL.md`.
3. Run `python build_apparel_order_workbook.py order.json output.xlsx`.

All rates, suppliers, advances, dates, colorways, and shipment waves come from the order configuration. The starter template formats monetary values in USD; adapt formats for other currencies.

The generator uses `openpyxl` and Pillow. LibreOffice is needed if you want formula recalculation and rendered sheet previews.
