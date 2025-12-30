import pandas as pd
from openpyxl import load_workbook
from collections import defaultdict
import re
import os

# ======================================================
# FILE PATHS
# ======================================================
script_dir = os.path.dirname(os.path.abspath(__file__))
REPORT_FILE = os.path.join(script_dir, "report.xlsx")
SUMMARY_FILE = os.path.join(script_dir, "ironore_summary_details.xlsx")
DIRECTORS_FILE = os.path.join(script_dir, "Directors_Report_24-25.xlsm")

# ======================================================
# MAPPINGS
# ======================================================
PLANT_MAP = {
    "bscs": "BSL",
    "bspc": "BSP",
    "dsey": "DSP",
    "iisd": "ISP",
    "nhsb": "RSP",
    "hspg": "RSP",
}

MINE_MAP = {
    "byfs": "Bolani",
    "iscg": "Gua",
    "ssmk": "Meghahatuburu",
    "fos": "Kiriburu",
    "sobk": "Kiriburu",
    "hlsr": "Kalta",
    "pbsb": "Barsua/Taldih",
    "iism": "Manoharpur",
}

# Directors pivot mine codes
PIVOT_MINE_MAP = {
    "BOL": "Bolani",
    "GUA": "Gua",
    "KAL": "Kalta",
    "KRB": "Kiriburu",
    "MBR": "Meghahatuburu",
    "MPR": "Manoharpur",
    "BAR": "Barsua",
    "TAL": "Taldih",
}

TARGET_PLANTS = ["RSP", "BSL", "BSP", "DSP", "ISP"]

# ======================================================
# HELPERS
# ======================================================
def norm(x):
    return str(x).strip().lower() if x is not None else ""

def map_mine(code):
    return MINE_MAP.get(norm(code))

def map_plant(code):
    return PLANT_MAP.get(norm(code))

def safe_int(v):
    if v is None:
        return 0
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(round(v))
    try:
        return int(round(float(str(v).strip())))
    except:
        return 0

# ======================================================
# LOAD REPORT
# ======================================================
wb = load_workbook(REPORT_FILE)
ws = wb.active

header = {cell.value: idx for idx, cell in enumerate(ws[1], start=1)}

def report_row_map():
    rows = {}
    for r in range(2, ws.max_row + 1):
        mine = ws.cell(r, header["Mine"]).value
        plant = ws.cell(r, header["Plant"]).value
        if mine and plant:
            rows[(str(mine).strip(), str(plant).strip())] = r
    return rows

row_lookup = report_row_map()

# ======================================================
# 🔥 FORCE ZERO INITIALIZATION (IRON ORE + DIRECTORS)
# ======================================================
ZERO_COLS = [
    "Quantity for which indent was placed today",
    "Number of allotments",
    "Rakes sent today",
    "Rakes sent till date",
]

for (_, _), r in row_lookup.items():
    for col in ZERO_COLS:
        ws.cell(r, header[col]).value = 0

# ======================================================
# IRON ORE SUMMARY (DETAIL_* sheets)
# ======================================================
def fill_counts(sheet, target_col):
    df = pd.read_excel(SUMMARY_FILE, sheet_name=sheet)
    df.columns = [str(c).strip().upper() for c in df.columns]

    counts = defaultdict(int)
    for _, row in df.iterrows():
        mine = map_mine(row["FROM"])
        plant = map_plant(row["TO"])
        if mine and plant:
            counts[(mine, plant)] += 1

    for k, v in counts.items():
        if k in row_lookup:
            ws.cell(row_lookup[k], header[target_col]).value = v

fill_counts("DETAIL_REGISTERED", "Quantity for which indent was placed today")
fill_counts("DETAIL_ALLOTTED", "Number of allotments")

# ======================================================
# DIRECTORS – RAKES SENT TODAY
# ======================================================
def parse_rakes_today():
    wb2 = load_workbook(DIRECTORS_FILE, data_only=True, read_only=True)
    ws2 = wb2["Rakes_ld_Details"]

    ROW_LABELS = 20
    HEADER_ROW = 19
    MINE_COL = 2

    plant_starts = []
    for c in range(3, 20):
        v = ws2.cell(HEADER_ROW, c).value
        if isinstance(v, str) and v.strip() in TARGET_PLANTS:
            plant_starts.append((v.strip(), c))
        if isinstance(v, str) and v.strip().lower() == "grand total":
            break

    plant_ranges = {}
    for i, (plant, cs) in enumerate(plant_starts):
        ce = plant_starts[i+1][1]-1 if i+1 < len(plant_starts) else cs+3
        plant_ranges[plant] = (cs, ce)

    data = defaultdict(int)
    r = ROW_LABELS + 2

    while True:
        mine_code = ws2.cell(r, MINE_COL).value
        if not mine_code or str(mine_code).lower() == "grand total":
            break

        mine = PIVOT_MINE_MAP.get(str(mine_code).strip().upper())
        if mine:
            for plant, (cs, ce) in plant_ranges.items():
                s = 0
                for c in range(cs, ce+1):
                    v = ws2.cell(r, c).value
                    if isinstance(v, (int, float)):
                        s += safe_int(v)
                data[(mine, plant)] += s
        r += 1

    return data

# ======================================================
# DIRECTORS – RAKES SENT TILL DATE
# ======================================================
def parse_rakes_till_date():
    wb2 = load_workbook(DIRECTORS_FILE, data_only=True, read_only=True)
    ws2 = wb2["Rakes_ld_Details"]

    ROW_LABELS = 53
    HEADER_ROW = 52
    MINE_COL = 2

    plant_cols = {}
    for c in range(3, 40):
        v = ws2.cell(HEADER_ROW, c).value
        if isinstance(v, str) and v.strip() in TARGET_PLANTS:
            plant_cols[v.strip()] = c + 2  # Count of type2

    data = defaultdict(int)
    r = ROW_LABELS + 2

    while True:
        mine_code = ws2.cell(r, MINE_COL).value
        if not mine_code or str(mine_code).lower() == "grand total":
            break

        mine = PIVOT_MINE_MAP.get(str(mine_code).strip().upper())
        if mine:
            for plant, col in plant_cols.items():
                data[(mine, plant)] += safe_int(ws2.cell(r, col).value)
        r += 1

    return data

def write_director_data(raw, col_name):
    agg = defaultdict(int)
    for (mine, plant), val in raw.items():
        agg[(mine, plant)] += val

    for plant in TARGET_PLANTS:
        total = agg.pop(("Barsua", plant), 0) + agg.pop(("Taldih", plant), 0)
        agg[("Barsua/Taldih", plant)] += total

    for k, v in agg.items():
        if k in row_lookup:
            ws.cell(row_lookup[k], header[col_name]).value = v

write_director_data(parse_rakes_today(), "Rakes sent today")
write_director_data(parse_rakes_till_date(), "Rakes sent till date")

# ======================================================
# REMARKS
# ======================================================
date_input = input("Enter report date (DD-MMM): ").strip()
wb3 = load_workbook(DIRECTORS_FILE, data_only=True, read_only=True)
ws3 = wb3["Forecast-Despatch Reasons"]

remarks = []
for r in range(2, ws3.max_row + 1):
    d = ws3.cell(r, 2).value
    if d and d.strftime("%d-%b") == date_input:
        txt = ws3.cell(r, 3).value
        if txt and "nil" not in str(txt).lower():
            remarks.append(str(txt).strip())

if remarks:
    full_remark = " ".join(remarks)
    for (mine, plant), rr in row_lookup.items():
        if re.search(mine.replace("/", "|"), full_remark, re.IGNORECASE):
            ws.cell(rr, header["Reason why fewer rakes were sent in this route today"]).value = full_remark

# ======================================================
# SAVE
# ======================================================
wb.save(REPORT_FILE)
print("DONE. Report updated cleanly.")
