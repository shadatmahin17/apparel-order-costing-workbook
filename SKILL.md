---
name: "apparel-order-costing-workbook"
description: "Generate a configurable six-sheet apparel order costing, advance, and production tracker workbook from a buyer tech pack and order details."
---

# Apparel Order Costing, Advance & Production Tracker

Builds a configurable apparel order costing and production tracker from a buyer tech pack and order-specific commercial data. The generator in Appendix A supplies the workbook layout and formulas. Configure it for the company, costs, and order. Never silently reuse sample values.

The workbook is a reusable template. Review the generated workbook for the supplied order, especially formulas, shipment waves, and any company-specific fields, before delivery.

## Output: 6 sheets, in this order
1. **Executive Dashboard**: spec block, live KPIs, cost and advance summary by category, clustered column chart (budget vs advance), product picture.
2. **Color & Size Breakdown**: PO x colourway x XS-XL grid, FOB, L/C value, shipment waves, consolidated yarn and dyeing plan (colours sorted by total pcs, descending).
3. **Tech-Pack Pre-Costing**: line-by-line pre-cost with allowance, qty formula, rate, budget, cost/pc and an audit note quoting the tech pack page.
4. **Advance & Fund Req**: advance % per expense head, phased by wave share, balance, payment trigger, approval status (dropdown, colour-coded).
5. **Production & TNA Progress**: tech-pack gateways, production stages and one stage per shipment wave; the status formula uses TODAY().
6. **For Print Pre - Cost**: one-page signed pre-cost (Merchandiser / Manager-Merchandising / GM / Director).

## Workflow
1. **Read the whole tech pack** (PDF to PNG pages; do not rely on text extraction, these packs are image-based). Identify pages by their titles:
   - One page per colourway: header with the buyer style code, season, and colourway, Base swatch plus Pantone TCX name, Back-neck-print colour, Label base. Also gives pattern code (e.g. PM008B GOLFER STD). The Fabric, Delivery and Units boxes are usually blank.
   - FRONT / BACK VIEW call-outs (collar, placket, buttons, cuff, hem, slits, tape).
   - TRIMS pages: woven label size, back-neck print size and position, loop label, canvas tape, buttons, swing tags, cord and seal, deal tag.
   - BACK NECK PRINT SIZES page gives the size run (XS-XL).
2. **Extract** the tech-pack-derived fields (table below) and cite page numbers in the audit notes and TNA refs.
3. **Ask the user once** for everything in the "NOT in tech pack" column. Ask for missing commercial inputs and confirm any proposed assumptions before using them. Never infer supplier rates or payment terms from an unrelated example.
4. Write `order.json` (schema in section 5). Extract a product picture from tech pack page 1: render at 1169 px wide and crop the front+back garment view, approx box (170,185,865,670); save as PNG and set `product_image`.
5. Run: `python3 build_apparel_order_workbook.py order.json <STYLE>_<Season>_<Item>.xlsx` (needs openpyxl and Pillow).
6. **Verify** (section 6), then deliver the XLSX with SendUserFile and a PNG preview of the sheets (LibreOffice to PDF to PNG; set `"fit_pages": true` in a copy of the JSON so each sheet fits one page).

## 1. Where each value comes from
| Value | Source |
|---|---|
| Buyer, style number, season, pattern, item name | Tech pack headers |
| Colourways: letter code, name, Pantone TCX | One tech pack page per colour. Label format `Black (100% Black)` or `Sage / Lily Pad (16-5807 TCX)` (buyer colour / Pantone name + code) |
| Size run | Back-neck print sizes page |
| Trim list and specs (sizes, quality, colours, qty per pc) | TRIMS pages and call-outs |
| Number of colours (sample yarn, dyeing, lab test, courier counts) | Count of colourway pages |
| Tech pack page count | PDF length (subtitle: Pages 1-N) |
| **NOT in tech pack, must be given** | PO numbers; qty per size per PO; PO to colourway mapping; buyer style no.; FOB price; RSP; fabric composition/GSM/yarn count; consumption kg/dzn; wave dates and PO grouping; supplier names; rates; advance %; payment terms; approval status; TNA dates and progress; precost date |

## 2. Trim line mapping (SL order is fixed because Advance and Print sheets reference it)
Pre-cost rows after the 5 fixed fabric rows (yarn bulk, yarn sample, knitting, rib collar and cuff, dyeing) are the 17 trims, in this order, then 4 embellishment/admin rows:
6 chest woven label (allowance as configured) / 7 woven back label / 8 main swing tag / 9 tag cord + RF seal / 10 care label / 11 hangtag barcode sticker / 12 canvas tape (yds per pc) / 13 deal swing tag / 14 sewing thread (cones; m per pc / 4000) / 15 export carton (pcs per carton, plus buffer cartons) / 16 secondary woven label / 17 placket interlining (rolls; pcs per roll) / 18 polybags / 19 buttons (GG = pcs x btns per pc / 1728) / 20 back-neck loop label / 21 fit/size sticker / 22 misc finishing; then 23 back-neck print / 24 commercial (FOB x 2.5% x 12 per dzn) / 25 lab testing (per colour) / 26 courier (per colour).
If a new tech pack has a different trim set, add, remove or rename lines in `trims`, then keep `advance[].sl` (SL numbers) and `print_name` consistent. Never leave a trim in the tech pack uncosted: add it, even at rate 0.00 with a note "confirm".
Qty basis templates (placeholders `{TQ}` = total pcs cell, `{r}` = own row): per dozen `=({TQ}/12)*(1+F{r})`; per pc x factor `={TQ}*1.2*(1+F{r})`; cone `=({TQ}*220/4000)*(1+F{r})`; carton `=({TQ}/50)*(1+F{r})+50`; roll `=({TQ}/1000)*(1+F{r})`; gross `=(({TQ}*3)/1728)*(1+F{r})`. Trims 2-17 share one merged allowance cell (5%); the script rewrites `F{r}` to that cell.
Audit notes must quote the tech pack page and spec, e.g. `Tech pack p.15: 42x85mm Optic White card, 100% Black RF print, 3mm hole`. Where the tech pack disagrees with the older costing, say so (e.g. `CORRECTED TO TECH PACK: 3 btns/pc`).

## 3. Fixed conventions
- Font Times New Roman everywhere. Sheets 1-5 use light slate grid lines (CBD5E1), sheet 6 black borders. Navy / slate / teal title bands. All handled by the script.
- Dozens = pcs/12. Yarn bulk kg = dozens x consumption kg/dzn. Sample yarn = sample kg per colour x number of colours (default 20 kg). Rib collar and cuff billed per pc with a 7% allowance. Yarn-and-dye cost per colour = kg x (yarn + knitting + dyeing rate).
- Advance by wave = total advance x wave pcs / total pcs. Wave labels and dates come from the order configuration. Ask for shipment grouping and dates when they are not supplied.
- Dashboard categories are exactly three: Yarn & Fabric Processing, Tech-Pack Trims & Accessories, Embellishment, Commercial & Testing. Each `advance[].group` must be one of these names, and the advance rows must be listed in group order (contiguous) because the dashboard uses SUM ranges.
- Sheet 4 title row text, wave shares and TNA wave notes are computed by the script; never type percentages or totals as text.
- Supports 1-3 waves (columns shift automatically).

## 4. Commercial inputs and assumptions
This skill has no default prices, suppliers, advance percentages, payment terms, currency assumptions, or production dates. Collect these from the user or supplied order documents. For missing values, ask once in a concise grouped question. If the user asks to proceed with estimates, label each estimate in the workbook and final summary. The supplied generator currently formats monetary cells in USD; adapt its number formats when the order uses another currency.
The TNA stage list is a configurable starting point for apparel production: lab dip, print or trim strike-offs, wash tests, labels and buttons, fit and PP sample, bulk material, knitting or fabric production, dyeing, cutting and sewing, finishing and packing. Adjust stages to the actual product and factory workflow. Leave completed quantities at 0 and actual dates blank for a new order.
## 5. order.json schema
```
order: company_name, style, buyer, buyer_name (UPPER on print sheet), buyer_site, buyer_url, country, season, season_long, item, item_print, fabric_long, fabric_print, fabrication, buyer_style, pattern, rsp (buyer currency as text), trim_allow (order-specific fraction), precost_date (ISO), fob (number)
rates: yarn, knitting, dyeing, rib, rib_allow, sample_kg_per_color, consumption_kg_dzn, yarn_desc, yarn_print, yarn_supplier, fabric_desc, print, commercial_pct, test_per_color, courier_per_color
sizes: {labels:["XS","S","M","L","XL"]}
colorways: [{code:"STYLECODE-A", label:"Buyer colour / Pantone name and code"}, ...]
pos: [{po:"PO-number", code:"STYLECODE-A", qty:[...one value per configured size...], wave:1}, ...]
waves: [{name:"Wave 1", date:"2026-11-27", adv_label:"Immediate"}, ...]
tp_pages: 16
trims: [{cat (first trim only: "Trims & Accessories +5%  Allowance"), spec, sup, unit, allow, q (template), rate, note, print_name, print_unit?, print_rem?: ["pj", value, "note text"]}]
embellish: [{spec, sup, unit, allow, q, rate, note, cat (first only: "Embellishment & Admin")}]  # print, commercial, lab test, courier, in that order
advance: [{head, supplier, sl:[SL numbers], pct, terms, status, group}]
tna: [{name, ref ("Pages 1-7"), owner, target (number or "={TQ}", "=ROUND({PC6},0)" bulk yarn, "=ROUND({PC10},0)" dyeing), done, plan (ISO), actual? (ISO), note}]
notes: {yarn_bulk ("...{kg}..."), rib ("...{pcs}..."), dyeing}
product_image: path to PNG
```
The fabric and embellishment rows (SL 1-5, 23-26) are generated by the script from `rates`; set the commercial row formula using the configured commercial percentage. Keep `advance[].sl` aligned with the generated cost line numbers.

## 6. Verification (required before delivering)
- Run the script; no exceptions. Recalculate with LibreOffice (`soffice --headless --convert-to xlsx`) and read values: total pcs equals the sum of PO quantities; L/C = pcs x FOB; no #REF!/#DIV/0!; Dashboard total pre-cost equals Pre-Costing total equals Print sheet TOTAL; Dashboard advance total equals Advance sheet total; wave L/C values in TNA notes sum to the L/C total.
- Every colourway in the tech pack appears in the breakdown and yarn plan; every PO's colour code exists.
- Every trim named in the tech pack is a pre-cost line.
- Render to PNG and look at all 6 sheets for clipped text or overlapping image/chart.
- In the reply, list: assumptions taken from defaults, tech-pack/PO conflicts, and any $0.00 placeholder lines.

## 7. Known quirks of the reference workbook (kept on purpose)
The print sheet uses USD number formats in the supplied generator. Change these formats when the order uses another currency. The commercial percentage is read from the order configuration.

## Appendix A: build_apparel_order_workbook.py (save as-is, then run)
```python
#!/usr/bin/env python3
"""Configurable Apparel Order Costing, Advance & Production Tracker generator.
Usage: python3 build_apparel_order_workbook.py order.json out.xlsx
"""
import json, sys, datetime as dt
from collections import OrderedDict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.properties import PageSetupProperties

NAVY, SLATE, TEAL, SKY = "1E2D3D", "3B4D61", "2F5D62", "95B3D7"
LABEL, TOTAL, ZEBRA = "E6EEF2", "DCE6EC", "F4F6F8"
TXT, DARK, INPUT, PRINTHDR = "1E293B", "0F172A", "0B4F6C", "0B4F6C"
FONT = "Times New Roman"
USD, PCT, INT, DEC = '\\$#,##0.00', '0.0%', '#,##0', '#,##0.00'
DATE = 'yyyy\\-mm\\-dd'
thin = Side(style="thin", color="FF000000")
GRID = Side(style="thin", color="FFCBD5E1")
BOX_GRID = Border(left=GRID, right=GRID, top=GRID, bottom=GRID)
BOX_BLACK = Border(left=thin, right=thin, top=thin, bottom=thin)
BOX = BOX_GRID

def fill(c):
    return PatternFill("solid", fgColor="FF" + c)

def put(ws, ref, value=None, *, sz=10, b=False, i=False, color=None, bg=None, fmt=None, h=None, v="center", wrap=None, border=True):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = Font(name=FONT, size=sz, bold=b, italic=i, color=("FF" + color) if color else None)
    if bg:
        c.fill = fill(bg)
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    if border:
        c.border = BOX
    return c

def merge(ws, rng, **kw):
    first = rng.split(":")[0]
    ws.merge_cells(rng)
    for row in ws[rng]:
        for c in row:
            put(ws, c.coordinate, **{**kw, "value": None})
    if "value" in kw and kw["value"] is not None:
        ws[first].value = kw["value"]

def title(ws, rng, text, sz=14, row_h=25.5):
    merge(ws, rng, value=text, sz=sz, b=True, color="FFFFFF", bg=NAVY, h="center", border=False)
    ws.row_dimensions[ws[rng.split(":")[0]].row].height = row_h

def subtitle(ws, rng, text, h="left", sz=10):
    merge(ws, rng, value=text, sz=sz, i=True, color="FFFFFF", bg=SLATE, h=h, border=False)
    ws.row_dimensions[ws[rng.split(":")[0]].row].height = 18.75

def header(ws, row, labels, bg=TEAL, c0=1, height=25.5, left_cols=(2,)):
    for k, t in enumerate(labels):
        col = c0 + k
        put(ws, f"{CL(col)}{row}", t, b=True, color="FFFFFF", bg=bg, h="left" if col in left_cols else "center", wrap=True)
    ws.row_dimensions[row].height = height

def widths(ws, d):
    for k, w in d.items():
        ws.column_dimensions[k].width = w

def new_ws(wb, name, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = name
    ws.sheet_format.defaultColWidth = 14.43
    ws.sheet_format.defaultRowHeight = 15.0
    return ws

def fit(im, bw, bh):
    k = min(bw / im.width, bh / im.height)
    return int(im.width * k), int(im.height * k)

def build(cfg, out):
    global BOX
    BOX = BOX_GRID
    O = cfg["order"]; R = cfg["rates"]; SZ = cfg["sizes"]
    cw = cfg["colorways"]
    cwmap = {c["code"]: c for c in cw}
    pos = cfg["pos"]
    waves = cfg["waves"]
    nW = len(waves)
    ncol = len(cw)
    sample_kg = R["sample_kg_per_color"]
    cons = R["consumption_kg_dzn"]
    fob = O["fob"]
    lbl = lambda c: c["label"]
    tot = sum(sum(p["qty"]) for p in pos)
    wave_tot = {w: sum(sum(p["qty"]) for p in pos if p["wave"] == w) for w in range(1, nW + 1)}
    wave_lc = {w: wave_tot[w] * fob for w in wave_tot}

    wb = Workbook()
    ED = new_ws(wb, "Executive Dashboard", first=True)
    CS = new_ws(wb, "Color & Size Breakdown")
    PC = new_ws(wb, "Tech-Pack Pre-Costing")
    AF = new_ws(wb, "Advance & Fund Req")
    TN = new_ws(wb, "Production & TNA Progress")
    FP = new_ws(wb, "For Print Pre - Cost")
    for w in (CS, AF, TN):
        w.page_setup.orientation = "landscape"
    qref = "'Color & Size Breakdown'!"
    TQ = f"{qref}J{4 + len(pos)}"
    TL = f"{qref}L{4 + len(pos)}"

    # ---- Sheet 2: Color & Size Breakdown
    n = len(pos); r0 = 4; rT = r0 + n
    title(CS, "A1:N1", f"{O['style']} — COLORWAY, SIZE RATIO & SHIPMENT WAVE BREAKDOWN ({tot:,} PCS)")
    header(CS, 3, ["SL", "PO Number", "Tech Pack Code", "Buyer Colorway & Pantone TCX", *SZ["labels"], "Total Pcs",
                   "FOB ($)", "L/C Value ($)", "Shipment Wave", "Ex-Factory Date", "Wave Total Pcs"], left_cols=())
    put(CS, "O3", sz=11, border=False)
    pos_sorted = sorted(pos, key=lambda p: p["wave"])
    wave_rows = OrderedDict()
    for k, p in enumerate(pos_sorted):
        r = r0 + k
        base = dict(sz=10, color=TXT, bg=ZEBRA if k % 2 else None)
        put(CS, f"A{r}", k + 1, h="center", **base)
        put(CS, f"B{r}", p["po"], h="center", **base)
        put(CS, f"C{r}", p["code"], h="center", **base)
        put(CS, f"D{r}", lbl(cwmap[p["code"]]), h="left", **base)
        for j, q in enumerate(p["qty"]):
            put(CS, f"{CL(5 + j)}{r}", q, h="right", fmt=INT, **base)
        put(CS, f"J{r}", f"=SUM(E{r}:I{r})", h="right", fmt=INT, **base)
        put(CS, f"K{r}", "='Executive Dashboard'!$G$7", h="right", fmt=USD, **base)
        put(CS, f"L{r}", f"=J{r}*K{r}", h="right", fmt=USD, **base)
        wave_rows.setdefault(p["wave"], []).append(r)
    wave_cell = {}
    for w, rows in wave_rows.items():
        a, bnd = rows[0], rows[-1]
        wv = waves[w - 1]
        merge(CS, f"M{a}:M{bnd}", value=wv["name"], sz=10, color=TXT, h="center", wrap=True)
        merge(CS, f"N{a}:N{bnd}", value=dt.datetime.fromisoformat(wv["date"]), sz=10, color=TXT, h="center", fmt=DATE)
        merge(CS, f"O{a}:O{bnd}", value=f"=SUM(J{a}:J{bnd})", sz=11, h="center", fmt=INT)
        wave_cell[w] = f"$O${a}"
    put(CS, f"D{rT}", "GRAND TOTAL (ALL %d POs)" % n, sz=10, b=True, color=DARK, bg=TOTAL)
    for col in "ABC":
        put(CS, f"{col}{rT}", sz=10, b=True, color=DARK, bg=TOTAL)
    for col in "EFGHIJ":
        put(CS, f"{col}{rT}", f"=SUM({col}{r0}:{col}{rT - 1})", sz=10, b=True, color=DARK, bg=TOTAL, h="right", fmt=INT)
    put(CS, f"K{rT}", f"=L{rT}/J{rT}", sz=10, b=True, color=DARK, bg=TOTAL, fmt=USD)
    put(CS, f"L{rT}", f"=SUM(L{r0}:L{rT - 1})", sz=10, b=True, color=DARK, bg=TOTAL, fmt=USD)
    put(CS, f"O{rT}", "=" + "+".join(wave_cell[w] for w in wave_rows).replace("$", ""), sz=11, h="center", fmt=INT, border=False)

    y0 = rT + 3
    CS[f"A{y0}"].value = f"CONSOLIDATED COLORWAY YARN & DYEING PLAN ({cons:.2f} KG/DZN + {sample_kg:g} KG SAMPLE/COLOR)"
    CS[f"A{y0}"].font = Font(name=FONT, size=11, bold=True, color="FF" + NAVY)
    hy = y0 + 1
    header(CS, hy, ["Tech Pack Code", "Colorway & Pantone Ref", "Total Pcs", "Total Dozen", "Bulk Yarn Req (Kg)",
                    "Sample Yarn (Kg)", "Total Yarn + Dyeing (Kg)", "Est. Yarn & Dye Cost ($)", "Order Share (%)"],
           bg=SLATE, height=24, left_cols=(2,))
    by_code = {}
    for p in pos:
        by_code[p["code"]] = by_code.get(p["code"], 0) + sum(p["qty"])
    order_codes = sorted(by_code, key=lambda c: -by_code[c])
    yr0 = hy + 1; yrT = yr0 + len(order_codes)
    for k, code in enumerate(order_codes):
        r = yr0 + k
        base = dict(sz=10, color=TXT)
        put(CS, f"A{r}", code, **base)
        put(CS, f"B{r}", lbl(cwmap[code]), **base)
        put(CS, f"C{r}", f"=SUMIF($C${r0}:$C${rT - 1}, A{r}, $J${r0}:$J${rT - 1})", h="right", fmt=INT, **base)
        put(CS, f"D{r}", f"=C{r}/12", h="right", fmt=DEC, **base)
        put(CS, f"E{r}", f"=D{r}*{cons:g}", h="right", fmt=DEC, **base)
        put(CS, f"F{r}", float(sample_kg), h="right", fmt=DEC, **base)
        put(CS, f"G{r}", f"=E{r}+F{r}", h="right", fmt=DEC, **base)
        put(CS, f"H{r}", f"=G{r}*({R['yarn']:g}+{R['knitting']:g}+{R['dyeing']:g})", h="right", fmt=USD, **base)
        put(CS, f"I{r}", f"=C{r}/$C${yrT}", h="right", fmt=PCT, **base)
    put(CS, f"A{yrT}", sz=10, b=True, color=DARK, bg=TOTAL)
    put(CS, f"B{yrT}", f"TOTAL ALL {len(order_codes)} COLORWAYS", sz=10, b=True, color=DARK, bg=TOTAL)
    for col, f_ in zip("CDEFGHI", [INT, DEC, DEC, DEC, DEC, USD, PCT]):
        put(CS, f"{col}{yrT}", f"=SUM({col}{yr0}:{col}{yrT - 1})", sz=10, b=True, color=DARK, bg=TOTAL, h="right", fmt=f_)
    widths(CS, {"A": 14, "B": 28, "C": 16, "D": 34, "E": 10, "J": 13, "K": 11, "L": 15, "M": 14, "N": 15, "O": 9.1, "P": 8.7})
    CS.freeze_panes = "A4"

    # ---- Sheet 3: Tech-Pack Pre-Costing
    items = []
    items.append(dict(cat="Yarn, Fabric & Dyeing", spec=f"{R['yarn_desc']} (Bulk Body, {cons:.2f} kg/dzn)", sup=R["yarn_supplier"], unit="KG",
                      allow=0.0, q=f"=({TQ}/12)*{cons:g}", rate=R["yarn"], note=cfg["notes"]["yarn_bulk"].format(kg=f"{tot / 12 * cons:,.2f}")))
    items.append(dict(spec=f"{R['yarn_desc']} (Sample - {sample_kg:g} kg x {ncol} colors)", sup=R["yarn_supplier"], unit="KG", allow=0.0,
                      q=float(sample_kg * ncol), rate=R["yarn"], note=f"{sample_kg:g} kg per colorway across {ncol} body colors ({sample_kg * ncol:g} kg)"))
    items.append(dict(spec=f"Fabric Knitting ({R['fabric_desc']})", sup=O["company_name"], unit="KG", allow=0.0, q="=G6+G7", rate=R["knitting"], note="Total bulk + sample yarn weight"))
    items.append(dict(spec="1x1 Rib Collar & Cuff Knitting (Per Piece)", sup=O["company_name"], unit="PCS", allow=R["rib_allow"], q="={TQ}*(1+F{r})", rate=R["rib"],
                      note=cfg["notes"]["rib"].format(pcs=f"{tot * (1 + R['rib_allow']):,.0f}")))
    items.append(dict(spec=f"Solid Dyeing ({ncol} Pantone TCX Colorways)", sup=O["company_name"], unit="KG", allow=0.0, q="=G6+G7", rate=R["dyeing"], note=cfg["notes"]["dyeing"]))
    nfab = len(items)
    for t in cfg["trims"]:
        items.append(t)
    for t in cfg["embellish"]:
        items.append(t)
    title(PC, "A1:K1", f"{O['style']} — TECH-PACK RECONCILED PRE-COSTING SHEET ({tot:,} PCS / {tot / 12:,.2f} DZN)")
    subtitle(PC, "A2:K2", f"Reconciles Buyer Tech Pack (Pages 1–{cfg['tp_pages']}) with the configured order costing. Blue text = editable input rates/allowances.")
    header(PC, 4, ["SL", "Category", "Cost Item & Tech Pack Spec", "Supplier", "Unit", "Wastage / Allowance", "Required Qty", "Unit Rate ($)",
                   "Total Budget ($)", "Cost / Pc ($)", "Tech Pack Audit & Reconciliation Note"], left_cols=(3, 11))
    row = 6
    cat_rows = OrderedDict()
    sl_row = {}
    for k, it in enumerate(items):
        r = row + k
        sl_row[k + 1] = r
        if it.get("cat"):
            cur = it["cat"]
        cat_rows.setdefault(cur, []).append(r)
    shared_top = row + nfab + 1
    shared_bot = row + nfab + len(cfg["trims"]) - 1
    for k, it in enumerate(items):
        r = row + k
        base = dict(sz=10, bg=ZEBRA if k % 2 else None)
        put(PC, f"A{r}", k + 1, h="center", **base)
        put(PC, f"C{r}", it["spec"], h="left", wrap=True, **base)
        put(PC, f"D{r}", it["sup"], h="center", **base)
        put(PC, f"E{r}", it["unit"], h="center", **base)
        put(PC, f"F{r}", it.get("allow", 0.0), h="right" if k < nfab else "center", fmt=PCT, **base)
        q = it["q"]
        if isinstance(q, str):
            q = q.replace("{TQ}", TQ).replace("{r}", str(r))
            if shared_top and k >= nfab + 1 and k < nfab + len(cfg["trims"]):
                q = q.replace(f"F{r}", f"F{shared_top}")
        put(PC, f"G{r}", q, h="right", fmt=DEC, **base)
        put(PC, f"H{r}", it["rate"], h="right", fmt=USD, **base)
        put(PC, f"I{r}", f"=G{r}*H{r}", h="right", fmt=USD, **base)
        put(PC, f"J{r}", f"=I{r}/{qref}$J${rT}", h="right", fmt=USD, **base)
        put(PC, f"K{r}", it.get("note", ""), h="left", wrap=True, **base)
        PC.row_dimensions[r].height = 24
    if shared_bot > shared_top:
        for rr in range(shared_top + 1, shared_bot + 1):
            PC[f"F{rr}"].value = None
        PC.merge_cells(f"F{shared_top}:F{shared_bot}")
        PC[f"F{shared_top}"].alignment = Alignment(horizontal="center", vertical="center")
    for cat, rows in cat_rows.items():
        a, bnd = rows[0], rows[-1]
        merge(PC, f"B{a}:B{bnd}", value=cat, sz=11 if a != cat_rows[list(cat_rows)[-1]][0] else 10, b=True, h="center", wrap=True)
    last = row + len(items) - 1
    pcT = last + 1
    put(PC, f"A{pcT}", sz=10, b=True, bg=TOTAL)
    put(PC, f"C{pcT}", "TOTAL TECH-PACK RECONCILED PRE-COST", sz=10, b=True, bg=TOTAL)
    for col in "BDEFGH":
        put(PC, f"{col}{pcT}", sz=10, b=True, bg=TOTAL)
    put(PC, f"I{pcT}", f"=SUM(I{row}:I{last})", sz=10, b=True, bg=TOTAL, fmt=USD)
    put(PC, f"J{pcT}", f"=SUM(J{row}:J{last})", sz=10, b=True, bg=TOTAL, fmt=USD)
    s0 = pcT + 2
    summ = [("Total Buyer L/C Value ($ USD)", f"={TL}", USD),
            ("Less: Total Reconciled Cost ($ USD)", f"=I{pcT}", USD),
            ("Net Gross Balance / CM Pool ($ USD)", f"=I{s0}-I{s0 + 1}", USD),
            ("Contribution Margin (%)", f"=I{s0 + 2}/I{s0}", PCT),
            ("CM per Dozen ($ USD / DZN)", f"=I{s0 + 2}/({TQ}/12)", USD)]
    for k, (t, f_, fm) in enumerate(summ):
        r = s0 + k
        merge(PC, f"F{r}:H{r}", value=t, sz=10, b=True, bg=LABEL)
        put(PC, f"I{r}", f_, sz=10, b=True, fmt=fm)
    widths(PC, {"A": 6, "B": 19.1, "C": 44, "D": 13, "E": 8, "F": 13, "G": 14, "H": 13, "I": 15, "J": 12, "K": 48, "L": 8.7})
    PC.freeze_panes = "A5"
    cat_names = list(cat_rows)
    grp = {"Yarn & Fabric Processing": cat_rows[cat_names[0]],
           "Tech-Pack Trims & Accessories": cat_rows[cat_names[1]],
           "Embellishment, Commercial & Testing": cat_rows[cat_names[2]]}
    pc = lambda sl: sl_row[sl]

    # ---- Sheet 4: Advance & Fund Req
    title(AF, f"A1:{CL(7 + nW + 2)}1", f"{O['style']} — ADVANCE & WORKING CAPITAL FUND REQUISITION SCHEDULE")
    shares = " | ".join(f"{w['name']}: {wave_tot[k + 1] / tot:.1%} {dt.datetime.fromisoformat(w['date']).strftime('%b %d')}" for k, w in enumerate(waves))
    subtitle(AF, f"A2:{CL(7 + nW + 2)}2", f"Phased by Shipment Wave ({shares}) & Supplier Advance Terms")
    put(AF, "A4", "Wave Volume Shares:", sz=10, b=True, color=DARK, border=False)
    wcols = []
    for k, w in enumerate(waves):
        lc, vc = CL(2 + 2 * k), CL(3 + 2 * k)
        put(AF, f"{lc}4", f"{w['name']} ({dt.datetime.fromisoformat(w['date']).strftime('%b %d')})", sz=11, border=False)
        put(AF, f"{vc}4", f"={qref}{wave_cell[k + 1]}/{qref}$J${rT}", sz=10, b=True, color=DARK, bg=LABEL, fmt=PCT, border=False)
        wcols.append(f"${vc}$4")
    wc0 = 7
    cb, ct, cs_ = wc0 + nW, wc0 + nW + 1, wc0 + nW + 2
    heads = ["SL", "Material / Expense Head", "Supplier / Dept", "Total Budget ($)", "Advance % Req", "Total Advance Req ($)"]
    heads += [f"{w['name']} Advance ({w['adv_label']})" for w in waves] + ["Balance Payable on Delivery ($)", "Payment Terms / Trigger", "Approval Status"]
    header(AF, 6, heads, height=27.75, left_cols=(2, ct))
    a0 = 7
    for k, a in enumerate(cfg["advance"]):
        r = a0 + k
        base = dict(sz=10, color=TXT, bg=ZEBRA if k % 2 == 0 else None)
        put(AF, f"A{r}", k + 1, h="center", **base)
        put(AF, f"B{r}", a["head"], h="left", wrap=True, **base)
        put(AF, f"C{r}", a["supplier"], h="center", **base)
        put(AF, f"D{r}", "=" + "+".join(f"'Tech-Pack Pre-Costing'!I{pc(s)}" for s in a["sl"]), h="right", fmt=USD, **base)
        put(AF, f"E{r}", a["pct"], h="right", fmt=PCT, **{**base, "color": INPUT})
        put(AF, f"F{r}", f"=D{r}*E{r}", h="right", fmt=USD, **base)
        for j in range(nW):
            put(AF, f"{CL(wc0 + j)}{r}", f"=F{r}*{wcols[j]}", h="right", fmt=USD, **base)
        put(AF, f"{CL(cb)}{r}", f"=D{r}-F{r}", h="right", fmt=USD, **base)
        put(AF, f"{CL(ct)}{r}", a["terms"], h="left", wrap=True, **base)
        put(AF, f"{CL(cs_)}{r}", a["status"], h="center", **base)
        AF.row_dimensions[r].height = 24
    aT = a0 + len(cfg["advance"])
    put(AF, f"A{aT}", sz=10, b=True, color=DARK, bg=TOTAL)
    put(AF, f"B{aT}", "TOTAL ADVANCE & BALANCE PAYABLE", sz=10, b=True, color=DARK, bg=TOTAL)
    put(AF, f"C{aT}", sz=10, b=True, color=DARK, bg=TOTAL)
    for col in ["D", "F"] + [CL(wc0 + j) for j in range(nW)] + [CL(cb)]:
        put(AF, f"{col}{aT}", f"=SUM({col}{a0}:{col}{aT - 1})", sz=10, b=True, color=DARK, bg=TOTAL, h="right", fmt=USD)
    put(AF, f"E{aT}", f"=F{aT}/D{aT}", sz=10, b=True, color=DARK, bg=TOTAL, fmt=PCT)
    for cc in (ct, cs_):
        put(AF, f"{CL(cc)}{aT}", sz=10, b=True, color=DARK, bg=TOTAL)
    widths(AF, {"A": 19, "B": 36, "C": 18, "D": 15, "E": 12, "F": 16, CL(ct): 32, CL(cs_): 18})
    AF.freeze_panes = "A7"
    rng = f"{CL(cs_)}{a0}:{CL(cs_)}{aT - 1}"
    dv = DataValidation(type="list", formula1='"Approved,Pending Approval,Disbursed,Not Started"', allow_blank=True)
    AF.add_data_validation(dv); dv.add(rng)
    GREEN, AMBER, RED = fill("D1FAE5"), fill("FEF3C7"), fill("FEE2E2")
    for txt, f_ in (("Approved", GREEN), ("Disbursed", GREEN), ("Pending Approval", AMBER)):
        AF.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=f_))
    adv_groups = {k: [] for k in grp}
    for k, a in enumerate(cfg["advance"]):
        adv_groups[a["group"]].append(a0 + k)

    # ---- Sheet 1: Executive Dashboard
    title(ED, "A1:J1", f"{O['company_name'].upper()} - ORDER COSTING, ADVANCE & PRODUCTION TRACKER", sz=12, row_h=27.75)
    subtitle(ED, "A2:J2", f"Buyer: {O['buyer']} ({O['country']}) | Style: {O['style']} ({O['season']} {O['item']}) | Fabric: {O['fabric_long']}", h="center", sz=12)
    ED.row_dimensions[2].height = 19.5
    for col in "ABCDEFGH":
        put(ED, f"{col}4", sz=12, bg=SKY, border=False)
    put(ED, "A4", "ORDER & TECH PACK SPECIFICATIONS", sz=12, b=True, color=NAVY, bg=SKY, border=False)
    put(ED, "E4", "LIVE FINANCIAL & ADVANCE KPIs", sz=12, b=True, color=NAVY, bg=SKY, border=False)
    left = [("Buyer / Brand", f"{O['buyer_name']}" + (f" ({O['buyer_site']})" if O.get("buyer_site") else "")),
            ("Supplier Style / Buyer Style", f"{O['style']} / {O['buyer_style']}"),
            ("Season / Pattern", f"{O['season_long']} / {O['pattern']}"),
            ("Fabrication & Yarn", O["fabrication"]),
            ("Body / Collar Consumption", f"{cons:.2f} kg/dzn (Total) | +{O['trim_allow']:.0%} Trim Allowance"),
            ("Retail Selling Price (RSP)", O["rsp"])]
    for k, (a, b_) in enumerate(left):
        r = 5 + k
        merge(ED, f"A{r}:B{r}", value=a, sz=12, b=True, color=DARK, bg=LABEL)
        merge(ED, f"C{r}:D{r}", value=b_, sz=12, color=TXT)
        if k == 0 and O.get("buyer_url"):
            ED[f"C{r}"].hyperlink = O["buyer_url"]
            ED[f"C{r}"].font = Font(name=FONT, size=12, underline="single", color="FF" + TXT)
    cat_keys = list(grp)
    right = [("Total Order Quantity (Pcs)", f"={qref}J{rT}", INT),
             ("Total Order Quantity (Dozen)", "=G5/12", DEC),
             ("FOB Unit Price ($ USD)", f"={fob:g}", USD),
             ("Total L/C Contract Value ($ USD)", f"={TL}", USD),
             ("Total Reconciled Pre-Cost ($ USD)", f"='Tech-Pack Pre-Costing'!I{pcT}", USD),
             ("Net CM Balance Pool ($ USD)", "=G8-G9", USD),
             ("Contribution Margin (%)", "=(G10/G8)", PCT),
             ("CM per Dozen ($ USD)", "=G10/G6", USD),
             ("Total Cash Advance Required ($ USD)", f"='Advance & Fund Req'!F{aT}", USD)]
    for k, (a, f_, fm) in enumerate(right):
        r = 5 + k
        merge(ED, f"E{r}:F{r}", value=a, sz=12, b=True, color=DARK, bg=LABEL)
        merge(ED, f"G{r}:H{r}", value=f_, sz=12, b=True, color=DARK, h="right", fmt=fm)
    merge(ED, "J7:M7", value="Product Picture", sz=12, b=True, h="center")
    merge(ED, "J8:M14", sz=12, h="center")
    put(ED, "A15", "COST & ADVANCE SUMMARY BY CATEGORY", sz=12, b=True, color=NAVY, border=False)
    header(ED, 16, ["Cost Category", "Budgeted Cost ($)", "Cost / Pc ($)", "% of L/C", "Advance Req ($)", "Balance Due ($)", "Advance %"], height=21.75, left_cols=(1,))
    for c in range(1, 8):
        ED.cell(16, c).font = Font(name=FONT, size=12, bold=True, color="FFFFFFFF")
    def rng_sum(sheet, col, rows):
        return f"=SUM({sheet}!{col}{min(rows)}:{col}{max(rows)})"
    for k, cat in enumerate(cat_keys):
        r = 17 + k
        base = dict(sz=12, color=TXT)
        put(ED, f"A{r}", cat, sz=12, b=True, color=DARK)
        put(ED, f"B{r}", rng_sum("'Tech-Pack Pre-Costing'", "I", grp[cat]), h="right", fmt=USD, **base)
        put(ED, f"C{r}", f"=B{r}/$G$5", h="right", fmt=USD, **base)
        put(ED, f"D{r}", f"=B{r}/$G$8", h="right", fmt=PCT, **base)
        put(ED, f"E{r}", rng_sum("'Advance & Fund Req'", "F", adv_groups[cat]), h="right", fmt=USD, **base)
        put(ED, f"F{r}", f"=B{r}-E{r}", h="right", fmt=USD, **base)
        put(ED, f"G{r}", f"=E{r}/B{r}", h="right", fmt=PCT, **base)
    put(ED, "A20", "TOTAL PRE-COST & ADVANCE", sz=12, b=True, color=DARK, bg=TOTAL)
    for col, fm in zip("BCDEFG", [USD, USD, PCT, USD, USD, PCT]):
        put(ED, f"{col}20", f"=SUM({col}17:{col}19)" if col != "G" else "=E20/B20", sz=12, b=True, color=DARK, bg=TOTAL, h="right", fmt=fm)
    widths(ED, {"A": 20.1, "B": 18.1, "C": 16, "D": 27.6, "E": 18, "F": 20.7, "G": 16, "I": 9.1, "K": 8.7})
    for r in range(3, 41):
        if r != 16:
            ED.row_dimensions[r].height = 15.75
    ED.freeze_panes = "A4"
    ch = BarChart(); ch.type = "col"; ch.grouping = "clustered"
    ch.title = "Budgeted Cost vs. Upfront Cash Advance ($ USD)"
    ch.x_axis.title = "Expense Category"; ch.y_axis.title = "USD ($)"
    for col, name in ((2, "Budgeted Cost ($)"), (5, "Advance Req ($)")):
        ch.add_data(Reference(ED, min_col=col, min_row=17, max_row=19), titles_from_data=False)
        ch.series[-1].tx = SeriesLabel(v=name)
    ch.set_categories(Reference(ED, min_col=1, min_row=17, max_row=19))
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.y_axis.number_format = "General"
    ch.width, ch.height = 16.0, 9.0
    ED.add_chart(ch, "A22")
    img = cfg.get("product_image")
    if img:
        im = XLImage(img); w_, h_ = fit(im, 233, 136)
        im.width, im.height = w_, h_
        im.anchor = OneCellAnchor(_from=AnchorMarker(col=9, colOff=19050, row=7, rowOff=47625), ext=XDRPositiveSize2D(w_ * 9525, h_ * 9525))
        ED.add_image(im)

    # ---- Sheet 5: Production & TNA
    title(TN, "A1:K1", f"{O['style']} — TECH-PACK APPROVAL & PRODUCTION PROGRESS TRACKER (TNA)")
    subtitle(TN, "A2:K2", "Tracks Tech Pack Gateways (Lab Dips, Trim Strike-offs, Fit/PP Samples) & Wave 1–%d Factory Execution" % nW)
    header(TN, 4, ["Stage ID", "Process / Tech Pack Milestone", "Tech Pack Ref", "Owner / Dept", "Target Qty", "Completed Qty", "% Complete",
                   "Plan Date", "Actual Date", "Status", "Action / Bottleneck Notes"], left_cols=(2, 11))
    stages = list(cfg["tna"])
    for w in range(1, nW + 1):
        pw = [p for p in pos if p["wave"] == w]
        stages.append(dict(name=f"Wave {w} Final Inspection & Ex-Factory Shipment ({len(pw)} POs)", ref=f"Breakdown W{w}", owner="QA / Commercial",
                           target=f"={qref}{wave_cell[w].replace('$', '')}", done=0, plan=waves[w - 1]["date"],
                           note=f"POs {min(p['po'] for p in pw)}–{max(p['po'] for p in pw)} (${wave_lc[w]:,.0f} L/C value)"))
    for k, s in enumerate(stages):
        r = 5 + k
        base = dict(sz=10, color=TXT, bg=ZEBRA if k % 2 == 0 else None)
        put(TN, f"A{r}", f"TNA-{k + 1:02d}", h="center", **base)
        put(TN, f"B{r}", s["name"], h="left", wrap=True, **base)
        put(TN, f"C{r}", s["ref"], h="center", **base)
        put(TN, f"D{r}", s["owner"], h="center", **base)
        tgt = s["target"]
        if isinstance(tgt, str):
            tgt = tgt.replace("{TQ}", TQ).replace("{PC6}", f"'Tech-Pack Pre-Costing'!G{pc(1)}").replace("{PC10}", f"'Tech-Pack Pre-Costing'!G{pc(5)}")
        put(TN, f"E{r}", tgt, h="right", fmt=INT, **base)
        put(TN, f"F{r}", s["done"], h="right", fmt=INT, **{**base, "color": INPUT})
        put(TN, f"G{r}", f"=F{r}/E{r}", h="right", fmt=PCT, **base)
        put(TN, f"H{r}", dt.datetime.fromisoformat(s["plan"]), h="center", fmt=DATE, **base)
        put(TN, f"I{r}", dt.datetime.fromisoformat(s["actual"]) if s.get("actual") else None, h="center", fmt=DATE if s.get("actual") else None, **{**base, "color": INPUT})
        put(TN, f"J{r}", f'=IF(G{r}>=1,"Completed",IF(H{r}<TODAY(),"Delayed",IF(F{r}>0,"In Progress","Pending")))', h="center", **{**base, "color": INPUT})
        put(TN, f"K{r}", s["note"], h="left", wrap=True, **base)
        TN.row_dimensions[r].height = 24
    tl = 5 + len(stages) - 1
    widths(TN, {"A": 10, "B": 42, "C": 14, "D": 16, "E": 12, "F": 13, "G": 12, "H": 13, "J": 15, "K": 44, "L": 8.7})
    TN.freeze_panes = "A5"
    dv2 = DataValidation(type="list", formula1='"Completed,In Progress,Pending,Delayed"', allow_blank=True)
    TN.add_data_validation(dv2); dv2.add(f"J5:J{tl}")
    for txt, f_ in (("Completed", GREEN), ("In Progress", AMBER), ("Delayed", RED)):
        TN.conditional_formatting.add(f"J5:J{tl}", CellIsRule(operator="equal", formula=[f'"{txt}"'], fill=f_))

    # ---- Sheet 6: For Print Pre - Cost
    BOX = BOX_BLACK
    merge(FP, "A1:J1", value=f"      {O['company_name'].upper()}", sz=15, b=True, h="center", wrap=True, border=False)
    merge(FP, "A2:J2", value="Pre costing", sz=12, b=True, h="center", border=False)
    FP.row_dimensions[1].height = 18.75
    merge(FP, "B3:C3", sz=10)
    put(FP, "D3", O["season"], sz=10, b=True, border=False)
    for ref, t in (("F3", "DATE"), ("F4", "LC/CONTRACT NO "), ("F5", "ORDER L.C AMOUNT  : "), ("F6", "ORDER QUANTITY : "), ("F7", "Avrge unit Price :")):
        merge(FP, f"F{ref[1]}:G{ref[1]}", value=t, sz=8 if ref == "F5" else 9, b=True, h="left", wrap=True)
    for r, (a, b_) in enumerate((("BUYER : ", O["buyer_name"].upper()), ("ORDER NO", O["style"]), ("ITEM      ", O["item_print"]), ("FabRICS", O["fabric_print"])), start=4):
        put(FP, f"A{r}", a, sz=9, b=True, bg="FFFFFF", h="left", v="top", wrap=True)
        merge(FP, f"B{r}:D{r}", value=b_, sz=12 if r < 7 else 9, b=True, bg="FFFFFF", h="left", v="top", wrap=True)
    put(FP, "H3", dt.datetime.fromisoformat(O["precost_date"]), sz=9, h="center", fmt='[$-409]d\\-mmm\\-yy')
    put(FP, "H4", None, sz=9)
    put(FP, "H5", "=H6*H7", sz=9, b=True, color="00B050", h="center", fmt='"$"#,##0_);[Red]\\("$"#,##0\\)', wrap=True)
    put(FP, "H6", f"={TQ}", sz=9, b=True, h="center", fmt=INT, wrap=True)
    put(FP, "H7", "='Executive Dashboard'!G7", sz=9, b=True, h="center", fmt='"$"#,##0.00_);[Red]\\("$"#,##0.00\\)', wrap=True)
    merge(FP, "I3:J7", sz=9)
    header(FP, 9, ["SL", "type", "ITEMS", "SUPPLIER NAME ", "Unit", "QTY", "KG/DRZ RATE", "TOTAL $USD ", "Remarks", ""], bg=PRINTHDR, left_cols=())
    FP.merge_cells("I9:J9")
    pr = 10
    M2 = '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)'
    lines = [("YARN (Bulk)", R["yarn_print"], R["yarn_supplier"], "KG", f"='Tech-Pack Pre-Costing'!G{pc(1)}", R["yarn"], ("rem", "Body ")),
             ("YARN (Sample)", R["yarn_print"], R["yarn_supplier"], "KG", "=I11*%g" % sample_kg, R["yarn"], ("param", float(ncol), f"per color {sample_kg:g} kg ({ncol} colors)")),
             ("KNITTING", R["yarn_print"], O["company_name"], "KG", "=SUM(F10:F11)", R["knitting"], None),
             ("COLLAR & CUFF", R["yarn_print"], O["company_name"], "PCS", f"=H6/100*{100 + R['rib_allow'] * 100:.0f}", R["rib"], None),
             ("DYEING", R["yarn_print"], O["company_name"], "KG", "=F12", R["dyeing"], None)]
    for k, t in enumerate(cfg["trims"]):
        lines.append(("TRIMS & ACCESSORIES +5%" if k == 0 else None, t["print_name"], O["company_name"], t.get("print_unit", t["unit"]),
                      f"='Tech-Pack Pre-Costing'!G{pc(nfab + 1 + k)}", t["rate"] if t["rate"] else None, t.get("print_rem")))
    for k, (typ, item, sup, unit, qf, rate, rem) in enumerate(lines):
        r = pr + k
        base = dict(sz=10, b=True, color="000000", h="center")
        put(FP, f"A{r}", 1 if k == 0 else f"=A{r - 1}+1", **base)
        put(FP, f"B{r}", typ, **{**base, "sz": 9 if k >= 5 else 10})
        put(FP, f"C{r}", item, **{**base, "sz": 9 if k < 5 else 8}, wrap=True)
        put(FP, f"D{r}", sup, **{**base, "sz": 9}, wrap=True)
        put(FP, f"E{r}", unit, **{**base, "sz": 9})
        put(FP, f"F{r}", qf, fmt=DEC, **base)
        put(FP, f"G{r}", rate, fmt=M2, **base, wrap=True)
        put(FP, f"H{r}", f"=G{r}*F{r}", fmt=M2, **base, wrap=True)
        if rem and rem[0] == "param":
            put(FP, f"I{r}", rem[1], **{**base, "h": "left"}, fmt="0", wrap=True)
            put(FP, f"J{r}", rem[2], **{**base, "h": "left", "sz": 9})
        elif rem and rem[0] == "rem":
            merge(FP, f"I{r}:J{r}", value=rem[1], sz=10, b=True, h="left", wrap=True)
        elif rem and rem[0] == "pj":
            put(FP, f"I{r}", rem[1], **{**base, "h": "left"}, wrap=True)
            put(FP, f"J{r}", rem[2], **{**base, "h": "left", "sz": 9})
        else:
            merge(FP, f"I{r}:J{r}", sz=10, b=True, h="left", wrap=True)
        FP.row_dimensions[r].height = 24 if r <= 14 or r == 21 else 21 if r in (15, 26, 28, 30) else 15.75
    last_item = pr + len(lines) - 1
    FP.merge_cells(f"B{pr + 5}:B{last_item}")
    sp = last_item + 1
    comm = "=H7*2.5%*12" if abs(R["commercial_pct"] - 0.025) < 1e-9 else f"=H7*{R['commercial_pct']:g}*12"
    spec = [("Print /Embroidery ", None, "=$H$6/12", R["print"], None),
            ("COMMERCIAL COST/DRZ", R["commercial_pct"], "=$H$6/12", comm, None),
            ("TEST COST PER COLOR ", R["test_per_color"], "=$H$6/12", f"=C{sp + 2}*I{sp + 2}/H6*12", ("I", f"=I{pr + 1}", "BODY COLOR")),
            ("COURIER COST 2 KG ", R["courier_per_color"], "=$H$6/12", f"=C{sp + 3}*I{sp + 3}/H6*12", ("I", f"=I{sp + 2}", "BODY COLOR"))]
    for k, (lab, cval, fq, gf, extra) in enumerate(spec):
        r = sp + k
        if k == 0:
            merge(FP, f"A{r}:C{r}", value=lab, sz=10, b=True, color="000000", h="left")
        else:
            put(FP, f"A{r}", lab, sz=9, b=True, color="000000", h="left"); FP.merge_cells(f"A{r}:B{r}")
            put(FP, f"B{r}", sz=9, b=True)
            put(FP, f"C{r}", cval, sz=10, b=True, color="000000", h="left", fmt="0.00%" if k == 1 else '"$"#,##0_);[Red]\\("$"#,##0\\)')
        put(FP, f"D{r}", O["company_name"], sz=9, b=True, color="000000", h="center")
        put(FP, f"E{r}", "DZN", sz=9, b=True, color="000000", h="center")
        put(FP, f"F{r}", fq, sz=10, b=True, color="000000", h="center", fmt=DEC)
        put(FP, f"G{r}", gf if k else R["print"], sz=10, b=True, color="000000", h="center", fmt='"$"#,##0.000_);[Red]\\("$"#,##0.000\\)', wrap=True)
        put(FP, f"H{r}", f"=G{r}*F{r}", sz=10, b=True, h="center", fmt=M2, wrap=True)
        if extra:
            put(FP, f"I{r}", extra[1], sz=10, b=True, h="left", fmt="0")
            put(FP, f"J{r}", extra[2], sz=10, b=True, h="left")
        else:
            merge(FP, f"I{r}:J{r}", sz=10, b=True)
        FP.row_dimensions[r].height = 15.75
    tr = sp + 4
    bottom = [("TOTAL", f"=SUM(H{pr}:H{tr - 1})", "B7B7B7", M2), ("L/C value", "=H5", None, M2),
              ("Balance ", f"=H{tr + 1}-H{tr}", None, M2), ("Percentage", f"=H{tr + 2}/H{tr + 1}", None, "0.00%"),
              ("CM(DZN)", f"=H{tr + 2}/H6*12", None, M2)]
    for k, (lab, f_, bg, fm) in enumerate(bottom):
        r = tr + k
        merge(FP, f"A{r}:G{r}", value=lab, sz=10, b=True, bg=bg, h="center", wrap=True)
        put(FP, f"H{r}", f_, sz=10, b=True, bg=bg, h="center", fmt=fm)
        merge(FP, f"I{r}:J{r}", sz=10, b=True)
    sg = tr + 10
    for col, t in (("A", "……………………."), ("D", "        ……………………………"), ("G", "     ………."), ("J", "………….")):
        put(FP, f"{col}{sg}", t, sz=10, border=False, h="center" if col in "GJ" else None)
    for col, t in (("A", "Merchandiser"), ("D", "Manager-Merchandising"), ("G", "        GM"), ("J", "DIRECTOR")):
        put(FP, f"{col}{sg + 1}", t, sz=10, b=True, border=False, h="center")
    FP.merge_cells(f"D{sg + 1}:F{sg + 1}"); FP.merge_cells(f"G{sg}:H{sg}"); FP.merge_cells(f"G{sg + 1}:H{sg + 1}")
    widths(FP, {"A": 10.3, "B": 16.6, "C": 17.3, "D": 8.7, "G": 10.3, "H": 10.9, "I": 8.7, "J": 19.4, "K": 8.7})
    if img:
        im2 = XLImage(img); w_, h_ = fit(im2, 189, 100)
        im2.width, im2.height = w_, h_
        im2.anchor = OneCellAnchor(_from=AnchorMarker(col=8, colOff=38100, row=1, rowOff=200025), ext=XDRPositiveSize2D(w_ * 9525, h_ * 9525))
        FP.add_image(im2)

    TB = Border(left=GRID, right=GRID, top=Side(style="medium", color="FF" + NAVY), bottom=Side(style="double", color="FF" + NAVY))
    for ws_, row_, c1, c2 in ((CS, rT, 1, 12), (CS, yrT, 1, 9), (PC, pcT, 1, 10), (AF, aT, 1, cs_), (ED, 20, 1, 7)):
        for c_ in range(c1, c2 + 1):
            ws_.cell(row_, c_).border = TB
    if cfg.get("fit_pages"):
        for ws_ in wb.worksheets:
            ws_.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
            ws_.page_setup.fitToWidth, ws_.page_setup.fitToHeight = 1, 1
    wb.save(out)
    return dict(total=tot, lc=tot * fob)

if __name__ == "__main__":
    print(build(json.load(open(sys.argv[1])), sys.argv[2]))
```
