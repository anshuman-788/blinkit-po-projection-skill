---
name: blinkit-po-projection
description: >
  Generates a Blinkit PO (primary order) projection for the next month by SKU × Zone.
  Reads Offtake Dump, PO Dump, Offtake Plan, and SKU Mapper tabs from a Google Sheet.
  Computes PO/Offtake ratios month-on-month (Mar/Apr/May), projects a trend-based ratio
  using geometric extrapolation, splits zone-wise targets from the plan using historical
  zone mix, and writes a formatted output sheet with live CEILING formulas so the user
  can override any ratio and watch the forecast update instantly.
  Use when the user says "run blinkit PO projection", "project August POs", "blinkit primary
  forecast", "PO projection blinkit", or "generate PO plan for next month".
---

# Blinkit PO Projection

Generates a zone-wise PO (primary order) forecast for the next planning month.

**Output sheet layout** — one row per SKU, 4 zone groups side by side:

| Fixed (5 cols) | Per zone × 4 (12 cols each) | Total |
|---|---|---|
| SKU Name, Blinkit ID, EasyEcom ID, Jul Target, Aug Target | Oft Mar/Apr/May, PO Mar/Apr/May, Ratio Mar/Apr/May (formula), Trend Ratio (formula, editable), Aug Zone Target, Aug PO Forecast (formula) | Total Aug PO |

**Trend Ratio formula** — geometric MoM extrapolation:
`= MIN(4, MAX(0.5, IF(AND(RatioMar>0, RatioMay>0), RatioMay × √(RatioMay/RatioMar), fallback to latest available ratio)))`

Yellow cells = Trend Ratio (override to adjust). Green cells = Aug PO Forecast (auto-recalculates).

---

## Step 0 — First-Run Setup

```bash
cat ~/.claude/skills/blinkit-po-projection/config.json 2>/dev/null || echo "NO_CONFIG"
```

**If config exists:** load it and skip to Step 1.

**If NO_CONFIG:** run the setup wizard. Tell the user:
> "Setting up /blinkit-po-projection for the first time. I need a few details about your sheet and preferences."

Ask using AskUserQuestion — group related questions together (max 4 per call):

**Batch 1** — Sheet and credentials:

- Q1: "Full path to your Google service account JSON key file?"
  (default: `~/.credentials/shopify-reports-490810-ca3ee00945d2.json`)

- Q2: "Google Sheet URL containing your Offtake Dump, PO dump, Offtake Plan, and Mapper tabs?"

**Batch 2** — Tab names (show defaults, let user confirm or override):

- Q3: "What are your tab names? (comma-separated in this order: Offtake Dump, PO Dump, Offtake Plan, SKU Mapper, Output tab)"
  Default: `Offtake Dump, PO dump, Offtake Plan, Mapper - SKU, Projection (Updated)`

**Batch 3** — Forecast config:

- Q4: "Which 3 months should I use as historical data for ratio calculation? (format: YYYY-MM,YYYY-MM,YYYY-MM)"
  Example: `2026-03,2026-04,2026-05`

- Q5: "What month are you forecasting? (format: Mon-YY, e.g. Aug-26)"

- Q6: "Growth % to apply on the plan month's targets to get forecast month targets? (0 for flat, 5 for 5% growth)"
  Default: `0` (flat)

**Batch 4** — PO states and zones:

- Q7: "Which PO states should be EXCLUDED from the ratio calculation? (comma-separated)"
  Default: `Cancelled post Creation`

- Q8: "What zones do you track? (comma-separated)"
  Default: `North,South,East,West`

Save config:

```python
import json, os, re

# Replace these placeholders with actual answers collected above
creds_path   = "ANSWER_Q1"
sheet_url    = "ANSWER_Q2"
tabs_raw     = "ANSWER_Q3"
hist_raw     = "ANSWER_Q4"
fcst_label   = "ANSWER_Q5"
growth_pct   = float("ANSWER_Q6") / 100
exclude_raw  = "ANSWER_Q7"
zones_raw    = "ANSWER_Q8"

def sheet_id(url):
    m = re.search(r'/spreadsheets/d/([a-zA-Z0-9_-]+)', url)
    return m.group(1) if m else url.strip()

tabs = [t.strip() for t in tabs_raw.split(",")]
tab_names = {
    "offtake_dump":  tabs[0] if len(tabs) > 0 else "Offtake Dump",
    "po_dump":       tabs[1] if len(tabs) > 1 else "PO dump",
    "offtake_plan":  tabs[2] if len(tabs) > 2 else "Offtake Plan",
    "mapper":        tabs[3] if len(tabs) > 3 else "Mapper - SKU",
    "output":        tabs[4] if len(tabs) > 4 else "Projection (Updated)",
}

hist_months = [m.strip() for m in hist_raw.split(",")]
exclude_states = [s.strip() for s in exclude_raw.split(",") if s.strip()]
zones = [z.strip() for z in zones_raw.split(",") if z.strip()]

config = {
    "creds_path":     os.path.expanduser(creds_path.strip()),
    "sheet_id":       sheet_id(sheet_url),
    "tab_names":      tab_names,
    "hist_months":    hist_months,
    "fcst_label":     fcst_label.strip(),
    "growth_pct":     growth_pct,
    "exclude_states": exclude_states,
    "zones":          zones,
}
path = os.path.expanduser("~/.claude/skills/blinkit-po-projection/config.json")
os.makedirs(os.path.dirname(path), exist_ok=True)
with open(path, "w") as f:
    json.dump(config, f, indent=2)
print("Config saved:")
print(json.dumps(config, indent=2))
```

---

## Step 1 — Run the Projection

Load config and run this complete script. It reads all source tabs, computes the projection,
and writes the formatted output sheet.

```python
import os, json, math
from collections import defaultdict
from datetime import datetime, timedelta
from google.oauth2 import service_account
from googleapiclient.discovery import build

# ── Load config ───────────────────────────────────────────────────────────────
cfg_path = os.path.expanduser("~/.claude/skills/blinkit-po-projection/config.json")
with open(cfg_path) as f:
    cfg = json.load(f)

CREDS          = cfg["creds_path"]
SHEET_ID       = cfg["sheet_id"]
TABS           = cfg["tab_names"]
ZONES          = cfg["zones"]
MONTHS         = cfg["hist_months"]          # e.g. ["2026-03","2026-04","2026-05"]
FCST_LABEL     = cfg["fcst_label"]           # e.g. "Aug-26"
GROWTH         = cfg.get("growth_pct", 0)   # e.g. 0.05 for 5%
CANCEL         = set(cfg.get("exclude_states", ["Cancelled post Creation"]))

# Derive short month labels (e.g. "Mar-26") from YYYY-MM strings
def ym_to_label(ym):
    return datetime.strptime(ym, "%Y-%m").strftime("%b-%y")

MONTH_LABELS = [ym_to_label(m) for m in MONTHS]

# ── Auth ──────────────────────────────────────────────────────────────────────
creds = service_account.Credentials.from_service_account_file(
    CREDS, scopes=["https://www.googleapis.com/auth/spreadsheets"]
)
svc = build("sheets", "v4", credentials=creds)

# ── Helpers ───────────────────────────────────────────────────────────────────
def parse_ym(d):
    if isinstance(d, (int, float)):
        return (datetime(1899, 12, 30) + timedelta(days=int(d))).strftime("%Y-%m")
    s = str(d).strip()
    for fmt in ("%d/%m/%y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s[:10], fmt).strftime("%Y-%m")
        except:
            pass
    return s[:7]

def read(tab, rng="A1:Z10000"):
    return svc.spreadsheets().values().get(
        spreadsheetId=SHEET_ID, range=f"'{tab}'!{rng}",
        valueRenderOption="UNFORMATTED_VALUE"
    ).execute().get("values", [])

def col_letter(n):
    result, n = "", n + 1
    while n:
        n, r = divmod(n - 1, 26)
        result = chr(65 + r) + result
    return result

# ── Column layout: 5 fixed + 12 per zone + 1 total = 54 ──────────────────────
FIXED_COLS    = 5
COLS_PER_ZONE = 12
ZONE_COL_START = FIXED_COLS
TOTAL_COL     = ZONE_COL_START + len(ZONES) * COLS_PER_ZONE
TOTAL_COLS    = TOTAL_COL + 1

# Offsets within each zone block
OFF_OFT   = [0, 2, 4]   # Offtake for each of the 3 hist months
OFF_PO    = [1, 3, 5]   # PO Raised for each hist month
OFF_RATIO = [6, 7, 8]   # Ratio formula per month
OFF_TREND = 9
OFF_TGT   = 10
OFF_FCST  = 11

def zcol(zi, offset):
    return ZONE_COL_START + zi * COLS_PER_ZONE + offset

def cl(zi, offset):
    return col_letter(zcol(zi, offset))

# ── Load source data ──────────────────────────────────────────────────────────
print("Loading Offtake Dump…")
oft_rows = read(TABS["offtake_dump"], "A1:K20000")
oft = defaultdict(int)   # (item_id, zone, ym) → qty
for row in oft_rows[1:]:
    if len(row) < 11: continue
    ym = parse_ym(row[7])
    if ym in MONTHS:
        oft[(row[0], row[10], ym)] += int(row[8] or 0)

print("Loading PO Dump…")
po_rows = read(TABS["po_dump"], "A1:Z5000")
po = defaultdict(int)    # (item_id, zone, ym) → units_ordered
for row in po_rows[1:]:
    if len(row) < 26 or row[8] in CANCEL: continue
    ym = parse_ym(row[5])
    if ym in MONTHS:
        po[(row[9], row[25], ym)] += int(row[13] or 0)

print("Loading Offtake Plan…")
plan_rows = read(TABS["offtake_plan"], "A1:G50")
plan = {}
for row in plan_rows[1:]:
    if not row or row[0] == "TOTAL": continue
    try:
        plan[int(row[0])] = {"tag": row[1], "plan_units": int(row[6])}
    except:
        pass

print("Loading Mapper…")
map_rows = read(TABS["mapper"], "A1:D50")
mapper = {}
for row in map_rows[1:]:
    if not row: continue
    try:
        mapper[int(row[0])] = int(row[3]) if len(row) > 3 else ""
    except:
        pass

# ── Zone mix from historical offtake ─────────────────────────────────────────
def zone_mix(item_id):
    total = sum(oft.get((item_id, z, ym), 0) for z in ZONES for ym in MONTHS)
    if total == 0:
        return {z: 1 / len(ZONES) for z in ZONES}
    return {z: sum(oft.get((item_id, z, ym), 0) for ym in MONTHS) / total for z in ZONES}

# ── Build headers ─────────────────────────────────────────────────────────────
plan_label = MONTH_LABELS[2] if MONTH_LABELS else "Plan"   # label for plan month column

hdr1 = ["", "", "", plan_label, FCST_LABEL]
hdr2 = ["SKU Name", "Blinkit SKU ID", "EasyEcom ID",
        f"Plan Target\n(Total)", f"Fcst Target\n(Total)"]
for z in ZONES:
    hdr1 += [z] + [""] * (COLS_PER_ZONE - 1)
    hdr2 += (
        [f"Oft\n{MONTH_LABELS[0]}", f"PO\n{MONTH_LABELS[0]}",
         f"Oft\n{MONTH_LABELS[1]}", f"PO\n{MONTH_LABELS[1]}",
         f"Oft\n{MONTH_LABELS[2]}", f"PO\n{MONTH_LABELS[2]}",
         f"Ratio\n{MONTH_LABELS[0]}", f"Ratio\n{MONTH_LABELS[1]}", f"Ratio\n{MONTH_LABELS[2]}",
         f"Trend Ratio\n(formula)", f"{FCST_LABEL}\nZone Target", f"{FCST_LABEL}\nPO Forecast"]
    )
hdr1 += [f"{FCST_LABEL} Total"]
hdr2 += ["Total Fcst\nPO"]

# ── Build data rows ───────────────────────────────────────────────────────────
print("Computing projections…")
data_rows = []

for item_id, meta in plan.items():
    tag      = meta["tag"]
    plan_tot = meta["plan_units"]
    fcst_tot = round(plan_tot * (1 + GROWTH))
    mix      = zone_mix(item_id)
    ee_id    = mapper.get(item_id, "")

    r = 3 + len(data_rows)   # 1-indexed sheet row (rows 1+2 = headers)

    row = [""] * TOTAL_COLS
    row[0] = tag
    row[1] = item_id
    row[2] = ee_id
    row[3] = plan_tot
    row[4] = fcst_tot

    for zi, z in enumerate(ZONES):
        # Monthly values
        for mi, ym in enumerate(MONTHS):
            row[zcol(zi, OFF_OFT[mi])] = oft.get((item_id, z, ym), 0)
            row[zcol(zi, OFF_PO[mi])]  = po.get((item_id, z, ym), 0)

        # Column letter references for formulas
        om, pm   = cl(zi, OFF_OFT[0]),  cl(zi, OFF_PO[0])
        oa, pa   = cl(zi, OFF_OFT[1]),  cl(zi, OFF_PO[1])
        omay, pmay = cl(zi, OFF_OFT[2]), cl(zi, OFF_PO[2])
        rm  = cl(zi, OFF_RATIO[0])
        ra  = cl(zi, OFF_RATIO[1])
        rmay = cl(zi, OFF_RATIO[2])
        tr  = cl(zi, OFF_TREND)
        at  = cl(zi, OFF_TGT)

        # Ratio formulas
        row[zcol(zi, OFF_RATIO[0])] = f"=IFERROR({pm}{r}/{om}{r},0)"
        row[zcol(zi, OFF_RATIO[1])] = f"=IFERROR({pa}{r}/{oa}{r},0)"
        row[zcol(zi, OFF_RATIO[2])] = f"=IFERROR({pmay}{r}/{omay}{r},0)"

        # Trend Ratio: geometric MoM extrapolation, capped 0.5–4
        # Aug_ratio = May_ratio * SQRT(May_ratio / Mar_ratio)  [if both > 0]
        # else fallback to latest available ratio, else 1
        row[zcol(zi, OFF_TREND)] = (
            f"=MIN(4,MAX(0.5,IFERROR("
            f"IF(AND({rm}{r}>0,{rmay}{r}>0),"
            f"{rmay}{r}*POWER({rmay}{r}/{rm}{r},0.5),"
            f"IF({rmay}{r}>0,{rmay}{r},IF({ra}{r}>0,{ra}{r},1))"
            f"),1)))"
        )

        # Zone target (value)
        row[zcol(zi, OFF_TGT)] = round(fcst_tot * mix[z])

        # PO Forecast formula (live — edit Trend Ratio to update)
        row[zcol(zi, OFF_FCST)] = f"=CEILING({at}{r}*{tr}{r},1)"

    # Total forecast = sum of 4 zone forecasts
    fcst_cells = "+".join(f"{cl(zi, OFF_FCST)}{r}" for zi in range(len(ZONES)))
    row[TOTAL_COL] = f"={fcst_cells}"

    data_rows.append(row)
    print(f"  {tag:<25}  Plan={plan_tot:>4}  Fcst≈{fcst_tot:>4}")

# ── Write to sheet ────────────────────────────────────────────────────────────
print(f"\nWriting {len(data_rows)} rows to '{TABS['output']}'…")
svc.spreadsheets().values().clear(
    spreadsheetId=SHEET_ID,
    range=f"'{TABS['output']}'!A1:BJ500"
).execute()
svc.spreadsheets().values().update(
    spreadsheetId=SHEET_ID,
    range=f"'{TABS['output']}'!A1",
    valueInputOption="USER_ENTERED",
    body={"values": [hdr1, hdr2] + data_rows}
).execute()

# ── Formatting ────────────────────────────────────────────────────────────────
print("Applying formatting…")
meta_ss = svc.spreadsheets().get(spreadsheetId=SHEET_ID).execute()
tab_id = next(s["properties"]["sheetId"] for s in meta_ss["sheets"]
              if s["properties"]["title"] == TABS["output"])

NAVY       = {"red": 0.067, "green": 0.133, "blue": 0.267}
WHITE      = {"red": 1.0,   "green": 1.0,   "blue": 1.0}
GREY_ROW   = {"red": 0.965, "green": 0.965, "blue": 0.965}
LIGHT_BLUE = {"red": 0.812, "green": 0.886, "blue": 0.953}
LIGHT_GREEN= {"red": 0.851, "green": 0.918, "blue": 0.827}
LIGHT_YEL  = {"red": 1.0,   "green": 0.976, "blue": 0.878}
LIGHT_ORG  = {"red": 1.0,   "green": 0.925, "blue": 0.800}
ZONE_COLORS= [LIGHT_BLUE, LIGHT_YEL, LIGHT_GREEN, LIGHT_ORG]
if len(ZONES) > 4:
    ZONE_COLORS += [LIGHT_BLUE] * (len(ZONES) - 4)

NROWS = 2 + len(data_rows)

def rpt(sid, r1, c1, r2, c2, fmt):
    return {"repeatCell": {
        "range": {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2,
                  "startColumnIndex": c1, "endColumnIndex": c2},
        "cell": {"userEnteredFormat": fmt}, "fields": "userEnteredFormat"
    }}

def cfmt(bg, bold=False, halign="CENTER", fg=NAVY, size=10):
    return {
        "backgroundColor": bg,
        "textFormat": {"fontFamily": "Poppins", "fontSize": size,
                       "bold": bold, "foregroundColor": fg},
        "horizontalAlignment": halign,
        "verticalAlignment": "MIDDLE",
        "wrapStrategy": "WRAP",
    }

def merge(sid, r1, c1, r2, c2):
    return {"mergeCells": {
        "range": {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2,
                  "startColumnIndex": c1, "endColumnIndex": c2},
        "mergeType": "MERGE_ALL"
    }}

def col_w(sid, c1, c2, px):
    return {"updateDimensionProperties": {
        "range": {"sheetId": sid, "dimension": "COLUMNS",
                  "startIndex": c1, "endIndex": c2},
        "properties": {"pixelSize": px}, "fields": "pixelSize"
    }}

def row_h(sid, r1, r2, px):
    return {"updateDimensionProperties": {
        "range": {"sheetId": sid, "dimension": "ROWS",
                  "startIndex": r1, "endIndex": r2},
        "properties": {"pixelSize": px}, "fields": "pixelSize"
    }}

def freeze(sid, rows=2, cols=3):
    return {"updateSheetProperties": {
        "properties": {"sheetId": sid,
                       "gridProperties": {"frozenRowCount": rows, "frozenColumnCount": cols}},
        "fields": "gridProperties.frozenRowCount,gridProperties.frozenColumnCount"
    }}

def num_fmt(sid, r1, c1, r2, c2, pattern):
    return {"repeatCell": {
        "range": {"sheetId": sid, "startRowIndex": r1, "endRowIndex": r2,
                  "startColumnIndex": c1, "endColumnIndex": c2},
        "cell": {"userEnteredFormat": {"numberFormat": {"type": "NUMBER", "pattern": pattern}}},
        "fields": "userEnteredFormat.numberFormat"
    }}

reqs = [
    {"unmergeCells": {"range": {"sheetId": tab_id, "startRowIndex": 0, "endRowIndex": NROWS,
                                "startColumnIndex": 0, "endColumnIndex": TOTAL_COLS}}},
    freeze(tab_id),
    row_h(tab_id, 0, 1, 28),
    row_h(tab_id, 1, 2, 44),
    col_w(tab_id, 0, 1, 180),
    col_w(tab_id, 1, 2, 105),
    col_w(tab_id, 2, 3, 95),
    col_w(tab_id, 3, 5, 88),
    col_w(tab_id, 5, TOTAL_COLS, 72),
    col_w(tab_id, TOTAL_COL, TOTAL_COLS, 95),
]
for zi in range(len(ZONES)):
    for off in (OFF_TREND, OFF_TGT, OFF_FCST):
        reqs.append(col_w(tab_id, zcol(zi, off), zcol(zi, off) + 1, 88))

# Row 1 section headers
reqs.append(rpt(tab_id, 0, 0, 1, TOTAL_COLS, cfmt(NAVY, bold=True, fg=WHITE)))
reqs.append(rpt(tab_id, 0, 0, 1, 1, cfmt(NAVY, bold=True, halign="LEFT", fg=WHITE)))
reqs.append(merge(tab_id, 0, 0, 1, 3))
reqs.append(merge(tab_id, 0, 3, 1, 5))
for zi, zc in enumerate(ZONE_COLORS[:len(ZONES)]):
    cs = zcol(zi, 0)
    reqs.append(merge(tab_id, 0, cs, 1, cs + COLS_PER_ZONE))
    reqs.append(rpt(tab_id, 0, cs, 1, cs + COLS_PER_ZONE, cfmt(NAVY, bold=True, fg=WHITE)))
reqs.append(rpt(tab_id, 0, TOTAL_COL, 1, TOTAL_COLS, cfmt(NAVY, bold=True, fg=LIGHT_ORG)))

# Row 2 column headers
reqs.append(rpt(tab_id, 1, 0, 2, TOTAL_COLS, cfmt(LIGHT_BLUE, bold=True, fg=NAVY)))
reqs.append(rpt(tab_id, 1, 0, 2, 1, cfmt(LIGHT_BLUE, bold=True, halign="LEFT", fg=NAVY)))
for zi, zc in enumerate(ZONE_COLORS[:len(ZONES)]):
    cs = zcol(zi, 0)
    reqs.append(rpt(tab_id, 1, cs,      2, cs + 6,  cfmt(zc,         bold=False, fg=NAVY)))
    reqs.append(rpt(tab_id, 1, cs + 6,  2, cs + 9,  cfmt(zc,         bold=True,  fg=NAVY)))
    reqs.append(rpt(tab_id, 1, cs + 9,  2, cs + 10, cfmt(LIGHT_YEL,  bold=True,  fg=NAVY)))
    reqs.append(rpt(tab_id, 1, cs + 10, 2, cs + 12, cfmt(LIGHT_GREEN,bold=True,  fg=NAVY)))
reqs.append(rpt(tab_id, 1, TOTAL_COL, 2, TOTAL_COLS, cfmt(LIGHT_ORG, bold=True, fg=NAVY)))

# Data rows
for ri in range(len(data_rows)):
    r = 2 + ri
    bg = WHITE if ri % 2 == 0 else GREY_ROW
    reqs.append(rpt(tab_id, r, 0, r + 1, TOTAL_COLS, cfmt(bg, fg=NAVY)))
    reqs.append(rpt(tab_id, r, 0, r + 1, 1, cfmt(bg, halign="LEFT", fg=NAVY)))
    for zi in range(len(ZONES)):
        reqs.append(rpt(tab_id, r, zcol(zi, OFF_TREND), r + 1, zcol(zi, OFF_TREND) + 1,
                        cfmt(LIGHT_YEL, fg=NAVY)))
        reqs.append(rpt(tab_id, r, zcol(zi, OFF_FCST), r + 1, zcol(zi, OFF_FCST) + 1,
                        cfmt(LIGHT_GREEN, bold=True, fg=NAVY)))
    reqs.append(rpt(tab_id, r, TOTAL_COL, r + 1, TOTAL_COLS,
                    cfmt(LIGHT_ORG, bold=True, fg=NAVY)))

# Number formats
reqs.append(num_fmt(tab_id, 2, 3, NROWS, 5, "#,##0"))
for zi in range(len(ZONES)):
    cs = zcol(zi, 0)
    reqs.append(num_fmt(tab_id, 2, cs,      NROWS, cs + 6,  "#,##0"))
    reqs.append(num_fmt(tab_id, 2, cs + 6,  NROWS, cs + 10, "0.00"))
    reqs.append(num_fmt(tab_id, 2, cs + 10, NROWS, cs + 12, "#,##0"))
reqs.append(num_fmt(tab_id, 2, TOTAL_COL, NROWS, TOTAL_COLS, "#,##0"))

# Borders + thick zone dividers
thin  = {"style": "SOLID", "width": 1, "color": {"red": 0.8, "green": 0.8, "blue": 0.8}}
thick = {"style": "SOLID", "width": 2, "color": NAVY}
reqs.append({"updateBorders": {
    "range": {"sheetId": tab_id, "startRowIndex": 0, "endRowIndex": NROWS,
              "startColumnIndex": 0, "endColumnIndex": TOTAL_COLS},
    "top": thin, "bottom": thin, "left": thin, "right": thin,
    "innerHorizontal": thin, "innerVertical": thin
}})
for bc in [zcol(zi, 0) for zi in range(len(ZONES))] + [TOTAL_COL]:
    reqs.append({"repeatCell": {
        "range": {"sheetId": tab_id, "startRowIndex": 0, "endRowIndex": NROWS,
                  "startColumnIndex": bc, "endColumnIndex": bc + 1},
        "cell": {"userEnteredFormat": {"borders": {"left": thick}}},
        "fields": "userEnteredFormat.borders.left"
    }})

svc.spreadsheets().batchUpdate(spreadsheetId=SHEET_ID, body={"requests": reqs}).execute()

url = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}"
print(f"\n✓ Done! {len(data_rows)} SKUs × {len(ZONES)} zones written.")
print(f"  {url}")
print(f"\n  Yellow = Trend Ratio (override to adjust)")
print(f"  Green  = {FCST_LABEL} PO Forecast (recalculates from ratio)")
```

---

## Arguments

- `/blinkit-po-projection` — run with saved config
- `/blinkit-po-projection reconfigure` — delete config and re-run setup wizard

```bash
# Handle reconfigure argument
if echo "$CLAUDE_SKILL_ARGS" | grep -qi "reconfigure"; then
  rm -f ~/.claude/skills/blinkit-po-projection/config.json
  echo "Config cleared. Re-running setup…"
fi
```

## Notes

- **Trend Ratio formula**: geometric extrapolation of the MoM trend across the 3 historical months.
  `Aug = May_ratio × √(May_ratio / Mar_ratio)` — capped 0.5–4.0 to prevent runaway values.
  Override any yellow cell and the green forecast updates instantly via `=CEILING(target×ratio)`.

- **Zero PO months**: If a SKU had offtake but no POs raised (sold from existing stock), all monthly
  ratios = 0, so the trend formula falls back to 1.0 (raise PO = offtake target).

- **Zone mix**: Split using historical offtake share across the 3 input months. If no history,
  defaults to equal split across all zones.

- **Sheet permissions**: Share your Google Sheet with the service account email in the credentials
  JSON as **Editor** before running.

- **Tab requirements**:

  | Tab | Required columns |
  |-----|-----------------|
  | Offtake Dump | `item_id`, `date` (Excel serial or DD/MM/YY), `qty_sold`, `Zone` |
  | PO Dump | `order_date`, `item_id`, `units_ordered`, `po_state`, `Zone` |
  | Offtake Plan | `Code` (item_id), `SKU Tag`, `Units` (col G = total plan units) |
  | Mapper - SKU | `SKU ID` (item_id), `EasyEcom ID` |
  | Output tab | Created/overwritten on each run |
