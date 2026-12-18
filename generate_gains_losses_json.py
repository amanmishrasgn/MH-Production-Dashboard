import openpyxl
import json
from pathlib import Path

input_gains_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Input Gains.xlsx")
test_data_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Test data.xlsx")

print("Processing Input Gains.xlsx...")
wb_gains = openpyxl.load_workbook(input_gains_path, data_only=True)
ws_gains = wb_gains.active

det_headers = [ws_gains.cell(16, c).value for c in range(1, 20)]
month_cols = det_headers[5:17] # Apr-26 to Mar-27

new_input_gains = []
new_input_losses = []

for r in range(15, ws_gains.max_row + 1):
    c1 = ws_gains.cell(r, 1).value
    c2 = ws_gains.cell(r, 2).value
    if not c1 or not c2:
        continue

    complex_raw = str(ws_gains.cell(r, 1).value).strip()
    cx_norm = complex_raw.split('/')[0].strip()
    if cx_norm in ['SHW', 'MNW', 'WIS', 'ICW']:
        cx_norm = {'SHW': 'SHP', 'MNW': 'MHN', 'WIS': 'BHS', 'ICW': 'ICP'}.get(cx_norm, cx_norm)
    elif cx_norm in ['BHN', 'B-SERIES']:
        cx_norm = 'MHN'
    elif cx_norm in ['WO-16 CLUSTER', 'WO-16']:
        cx_norm = 'WO-16'
    elif cx_norm in ['CLUSTER-7', 'CL-7']:
        cx_norm = 'CL-7'

    well = str(ws_gains.cell(r, 2).value).strip()
    typ = str(ws_gains.cell(r, 3).value).strip()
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
        'type': typ,
        'well_class': well_class,
        'put_on_production': put_on_prod,
        'monthly': monthly,
        'initial_gain': first_gain if first_gain is not None else 0.0,
        'gain_loss_inception': gain_loss_val
    }

    if first_gain is not None and first_gain > 0:
        new_input_gains.append(record)

    # Check for month-wise losses (month-over-month decrease from previous month to current month)
    if monthly:
        all_months_order = ['Apr-26', 'May-26', 'Jun-26', 'Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26', 'Jan-27', 'Feb-27', 'Mar-27']
        sorted_months = sorted([m for m in monthly.keys() if m in all_months_order], key=lambda m: all_months_order.index(m))

        monthly_losses = {}
        has_loss = False
        for i in range(1, len(sorted_months)):
            prev_m = sorted_months[i-1]
            curr_m = sorted_months[i]
            prev_val = monthly[prev_m]
            curr_val = monthly[curr_m]
            if curr_val < prev_val:
                drop = prev_val - curr_val
                if drop > 0:
                    monthly_losses[curr_m] = drop
                    has_loss = True

        if has_loss:
            loss_record = dict(record)
            loss_record['monthly_losses'] = monthly_losses
            new_input_losses.append(loss_record)

print(f"Extracted {len(new_input_gains)} New Input Gain records and {len(new_input_losses)} New Input Loss records.")

print("Processing Test data.xlsx (Base Wells vs Apr-26 Baseline with >= 25 BOPD threshold & correct mapping)...")
wb_test = openpyxl.load_workbook(test_data_path, data_only=True)

def map_complex(p_platform):
    s = str(p_platform or 'MH').upper()
    if 'SHP' in s or 'SHW' in s: return 'SHP'
    if 'MHN' in s or 'MNW' in s or 'BHN' in s or 'B-SERIES' in s or 'BHE' in s: return 'MHN'
    if 'NQO' in s: return 'NQO'
    if 'BHS' in s or 'WIS' in s: return 'BHS'
    if 'SCA' in s: return 'SCA'
    if 'ICP' in s or 'ICW' in s: return 'ICP'
    if 'CL-7' in s or 'CLUSTER-7' in s or 'FPSO' in s: return 'CL-7'
    if 'WO-16' in s: return 'WO-16'
    if 'WIN' in s: return 'WIN'
    return s.split('/')[0].split('_')[0].strip()

# 1. Load Apr-26 baseline (excluding WI wells)
ws_apr = wb_test['Apr-26']
baseline = {}
for r in range(2, ws_apr.max_row + 1):
    well = ws_apr.cell(r, 4).value
    w_class = ws_apr.cell(r, 5).value
    platform = ws_apr.cell(r, 1).value or ws_apr.cell(r, 3).value
    oil = ws_apr.cell(r, 9).value
    if well and str(w_class).strip() != 'WI':
        w_str = str(well).strip()
        cx = map_complex(platform)
        baseline[w_str] = {
            'complex': cx,
            'well_class': str(w_class or '').strip(),
            'oil_apr': float(oil) if oil else 0.0
        }

print(f"Loaded {len(baseline)} baseline wells from Apr-26 (excluding WI).")

# 2. Compare subsequent months (May-26 to Mar-27) against Apr-26 baseline with >= 25 BOPD threshold
base_well_gains = []
base_well_losses = []

months = wb_test.sheetnames[1:] # May-26 onwards
for m in months:
    ws = wb_test[m]
    for r in range(2, ws.max_row + 1):
        well = ws.cell(r, 4).value
        w_class = ws.cell(r, 5).value
        platform = ws.cell(r, 1).value or ws.cell(r, 3).value
        oil = ws.cell(r, 9).value

        if not well or str(w_class).strip() == 'WI':
            continue
        w_str = str(well).strip()
        if w_str in baseline:
            oil_val = float(oil) if oil else 0.0
            oil_base = baseline[w_str]['oil_apr']
            diff = oil_val - oil_base

            if abs(diff) < 25.0:
                continue

            cx = map_complex(platform)

            record = {
                'month': m,
                'complex': cx,
                'well': w_str,
                'well_class': str(w_class or '').strip(),
                'oil_baseline': oil_base,
                'oil_current': oil_val,
                'difference': abs(diff)
            }
            if diff > 0:
                base_well_gains.append(record)
            elif diff < 0:
                base_well_losses.append(record)

print(f"Extracted {len(base_well_gains)} Base Well Gain records and {len(base_well_losses)} Base Well Loss records (>= 25 BOPD).")

summary_rows = []
for r in range(4, 13):
    row_vals = [ws_gains.cell(r, c).value for c in range(1, 15)]
    summary_rows.append(row_vals)

output_data = {
    'summary_table': summary_rows,
    'new_input_gains': new_input_gains,
    'new_input_losses': new_input_losses,
    'base_well_gains': base_well_gains,
    'base_well_losses': base_well_losses,
    'months': ['Apr-26', 'May-26', 'Jun-26', 'Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26', 'Jan-27', 'Feb-27', 'Mar-27']
}

out_json = Path("gains_losses_complete_data.json")
with open(out_json, 'w', encoding='utf-8') as f:
    json.dump(output_data, f, ensure_ascii=False, separators=(',', ':'))

print(f"Successfully generated {out_json} with mapped complex names!")
