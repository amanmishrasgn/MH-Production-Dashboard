import openpyxl
import json
from pathlib import Path

input_gains_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Input Gains.xlsx")
test_data_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Test data.xlsx")

print("Processing Input Gains.xlsx...")
wb_gains = openpyxl.load_workbook(input_gains_path, data_only=True)
ws_gains = wb_gains.active

det_headers = [ws_gains.cell(14, c).value for c in range(1, 20) if ws_gains.cell(14, c).value or c <= 18]
month_cols = det_headers[5:17] # Apr-26 to Mar-27

new_input_gains = []
new_input_losses = []

for r in range(15, ws_gains.max_row + 1):
    c1 = ws_gains.cell(r, 1).value
    c2 = ws_gains.cell(r, 2).value
    if not c1 or not c2:
        continue

    complex_raw = str(ws_gains.cell(r, 1).value).strip()
    # Normalize complex: remove SHW, MNW, WIS, ICW
    cx_norm = complex_raw.split('/')[0].strip()
    if cx_norm in ['SHW', 'MNW', 'WIS', 'ICW']:
        cx_norm = {'SHW': 'SHP', 'MNW': 'MHN', 'WIS': 'BHS', 'ICW': 'ICP'}.get(cx_norm, cx_norm)

    well = str(ws_gains.cell(r, 2).value).strip()
    typ = str(ws_gains.cell(r, 3).value).strip() # NEW, ST, WOJ
    well_class = str(ws_gains.cell(r, 4).value or '').strip()
    put_on_prod = ws_gains.cell(r, 5).value
    if hasattr(put_on_prod, 'strftime'):
        put_on_prod = put_on_prod.strftime('%Y-%m-%d')
    else:
        put_on_prod = str(put_on_prod or '')

    monthly = {}
    first_gain = None
    for idx, m in enumerate(month_cols):
        val = ws_gains.cell(r, 6 + idx).value
        if val is not None and isinstance(val, (int, float)):
            monthly[m] = float(val)
            if first_gain is None and float(val) > 0:
                first_gain = float(val)

    gain_loss_inception = ws_gains.cell(r, 18).value
    gain_loss_val = float(gain_loss_inception) if gain_loss_inception is not None and isinstance(gain_loss_inception, (int, float)) else 0.0

    record = {
        'complex': cx_norm,
        'complex_raw': complex_raw,
        'well': well,
        'type': typ, # NEW -> DEV, ST -> ST, WOJ -> WOJ
        'well_class': well_class,
        'put_on_production': put_on_prod,
        'monthly': monthly,
        'initial_gain': first_gain if first_gain is not None else 0.0,
        'gain_loss_inception': gain_loss_val
    }

    if first_gain is not None and first_gain > 0:
        new_input_gains.append(record)
    if gain_loss_val < 0:
        loss_record = dict(record)
        loss_record['loss_value'] = abs(gain_loss_val)
        new_input_losses.append(loss_record)

print(f"Extracted {len(new_input_gains)} New Input Gain records and {len(new_input_losses)} New Input Loss records.")

print("Processing Test data.xlsx (Base Wells)...")
wb_test = openpyxl.load_workbook(test_data_path, data_only=True)
base_well_records = []

for sheet_name in wb_test.sheetnames:
    ws_test = wb_test[sheet_name]
    # Check headers in row 1
    for r in range(2, ws_test.max_row + 1):
        p_platform = ws_test.cell(r, 1).value
        reservoir = ws_test.cell(r, 2).value
        platform = ws_test.cell(r, 3).value
        well_string = ws_test.cell(r, 4).value
        well_class = ws_test.cell(r, 5).value
        test_date = ws_test.cell(r, 6).value
        liq_rate = ws_test.cell(r, 7).value
        water_pct = ws_test.cell(r, 8).value
        oil_bopd = ws_test.cell(r, 9).value

        if not well_string:
            continue

        cx = str(platform or p_platform or 'MH').split('/')[0].strip()
        if cx in ['SHW', 'MNW', 'WIS', 'ICW']:
            cx = {'SHW': 'SHP', 'MNW': 'MHN', 'WIS': 'BHS', 'ICW': 'ICP'}.get(cx, cx)

        oil_val = float(oil_bopd) if oil_bopd is not None and isinstance(oil_bopd, (int, float)) else 0.0

        if oil_val > 0:
            base_well_records.append({
                'month': sheet_name,
                'complex': cx,
                'well': str(well_string).strip(),
                'reservoir': str(reservoir or '').strip(),
                'well_class': str(well_class or '').strip(),
                'oil_bopd': oil_val,
                'liquid_rate': float(liq_rate) if liq_rate else 0.0
            })

print(f"Extracted {len(base_well_records)} base well records from Test data.xlsx.")

output_data = {
    'new_input_gains': new_input_gains,
    'new_input_losses': new_input_losses,
    'base_wells': base_well_records,
    'months': month_cols
}

out_json = Path("gains_losses_complete_data.json")
with open(out_json, 'w', encoding='utf-8') as f:
    json.dump(output_data, f, ensure_ascii=False, separators=(',', ':'))

print(f"Successfully generated {out_json}!")
