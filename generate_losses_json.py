import openpyxl
import json
from datetime import datetime
from pathlib import Path

excel_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/MH_Production_Dashboard.xlsx")
wb = openpyxl.load_workbook(excel_path, data_only=True)

if "Losses" not in wb.sheetnames:
    print("❌ Losses sheet not found!")
    exit(1)

ws = wb["Losses"]

records = []
complexes = set()
categories = set()
sub_categories = set()
min_date = None
max_date = None

total_oil = 0.0
total_gas = 0.0
total_wi = 0.0

for row_idx in range(2, ws.max_row + 1):
    date_val = ws.cell(row_idx, 1).value
    complex_val = ws.cell(row_idx, 2).value
    cat_val = ws.cell(row_idx, 3).value
    subcat_val = ws.cell(row_idx, 4).value
    oil_val = ws.cell(row_idx, 5).value
    gas_val = ws.cell(row_idx, 6).value
    wi_val = ws.cell(row_idx, 7).value
    remarks_val = ws.cell(row_idx, 8).value
    short_remarks_val = ws.cell(row_idx, 9).value

    if not date_val:
        continue

    if isinstance(date_val, datetime):
        date_str = date_val.strftime("%Y-%m-%d")
    else:
        date_str = str(date_val)[:10]

    if not min_date or date_str < min_date:
        min_date = date_str
    if not max_date or date_str > max_date:
        max_date = date_str

    complex_str = str(complex_val).strip() if complex_val else "MH Total"
    cat_str = str(cat_val).strip() if cat_val else "Other"
    subcat_str = str(subcat_val).strip() if subcat_val else "Others"

    rem_str = str(remarks_val).lower() if remarks_val else ""

    # Priority 1: Check for Instrumentation (highest priority - even if leakage is mentioned)
    if any(keyword in rem_str for keyword in ["ssv", "sssv", "ssv/sssv"]):
        cat_str = "Instrumentation"
        subcat_str = "SSV/SSSV"
    # Priority 2: Fix incorrect leakage categorization when "no leakage" is mentioned
    elif cat_str == "Leakages" and ("no leak" in rem_str or "no leakage" in rem_str):
        # This is not actually a leakage - recategorize based on content
        if "trip" in rem_str or "tripped" in rem_str or "tripping" in rem_str or "pgc" in rem_str:
            cat_str = "Mechanical"
            subcat_str = "PGC/TG/MIP tripping"
        else:
            cat_str = "Mechanical"
            subcat_str = "Others"
    # Priority 3: Check for water loading
    elif "water loaded" in rem_str or "water loading" in rem_str:
        cat_str = "Process"
        subcat_str = "Well issue"
    # Priority 4: Check for other Process sub-categories if already in Process category
    elif cat_str == "Process":
        # Backpressure
        if "backpressure" in rem_str or "back pressure" in rem_str:
            subcat_str = "Backpressure"
        # Well under rig
        elif "handover to rig" in rem_str or subcat_str.lower() == "well under rig":
            subcat_str = "Well Under Rig"
        # Well Issue
        elif any(keyword in rem_str for keyword in [
            "decline in production", "oil rate decline", "production decline", "decline in rate",
            "ceased to flow", "well closed intermittently", "profil modification job",
            "well temperature down", "low temperature", "well ceased", "temperature down",
            "hole proved", "tubing annulus communication", "tac", "ctc",
            "casing-tubing communication", "fish located", "fish", "increase in water cut",
            "suboptimal temperature", "decline in liq production", "base instruction"
        ]):
            subcat_str = "Well issue"
        # PGC/TG/MIP NA
        elif any(keyword in rem_str for keyword in ["gtc unavailibility", "tg "]) or "pgc" in rem_str or "mip" in rem_str:
            subcat_str = "PGC/TG/MIP NA"
        # Stimulation
        elif "storm choke" in rem_str or subcat_str.lower() == "stimulation":
            subcat_str = "Stimulation"

    # Only add to complexes if it's not "MH Total" (which is a summary row)
    if complex_str != "MH Total":
        complexes.add(complex_str)
    categories.add(cat_str)
    sub_categories.add(subcat_str)

    oil_num = float(oil_val) if oil_val and str(oil_val).replace('.','',1).isdigit() else 0.0
    gas_num = float(gas_val) if gas_val and str(gas_val).replace('.','',1).isdigit() else 0.0
    wi_num = float(wi_val) if wi_val and str(wi_val).replace('.','',1).isdigit() else 0.0

    total_oil += oil_num
    total_gas += gas_num
    total_wi += wi_num

    records.append({
        "date": date_str,
        "complex": complex_str,
        "category": cat_str,
        "sub_category": subcat_str,
        "oil": oil_num,
        "gas": gas_num,
        "wi": wi_num,
        "remarks": str(remarks_val) if remarks_val else "",
        "short_remarks": str(short_remarks_val) if short_remarks_val else (str(remarks_val) if remarks_val else "")
    })

data = {
    "summary": {
        "total_records": len(records),
        "total_oil": total_oil,
        "total_gas": total_gas,
        "total_wi": total_wi,
        "complexes": sorted(list(complexes)),
        "categories": sorted(list(categories)),
        "sub_categories": sorted(list(sub_categories)),
        "min_date": min_date,
        "max_date": max_date
    },
    "records": records
}

out_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/losses_data.json")
with open(out_path, 'w', encoding='utf-8') as f:
    json.dump(data, f, ensure_ascii=False, separators=(',', ':'))
print(f"✅ Generated {out_path} with {len(records)} records.")
