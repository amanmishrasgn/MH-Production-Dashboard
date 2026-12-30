import openpyxl
import json
from pathlib import Path

input_gains_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Input_Gains_Latest.xlsx")
test_data_path = Path("/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Test data.xlsx")

print("Processing Input Gains.xlsx...")
wb_gains = openpyxl.load_workbook(input_gains_path, data_only=True)
ws_gains = wb_gains.active

det_headers = [ws_gains.cell(16, c).value for c in range(1, 20)]
month_cols = det_headers[5:17] # Apr-26 to Mar-27

new_input_gains = []
new_input_losses = []
new_input_wells = set()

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
    new_input_wells.add(well)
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

print("Processing Test data.xlsx - Consolidated_Matrix sheet (Base Wells with monthly breakdown)...")
wb_test = openpyxl.load_workbook(test_data_path, data_only=True)

# Dynamically detect Consolidated_Matrix detail table header row and columns
consolidated_ws = wb_test['Consolidated_Matrix']

detail_header_row = None
for r in range(1, consolidated_ws.max_row + 1):
    c1 = str(consolidated_ws.cell(r, 1).value or '').strip().lower()
    c4 = str(consolidated_ws.cell(r, 4).value or '').strip().lower()
    if c1 == 'well type' and c4 == 'well string':
        detail_header_row = r
        break

if detail_header_row is None:
    raise RuntimeError("Could not find 'Well type' / 'Well String' detail header row in Consolidated_Matrix")

well_type_col = 1
complex_col = 3
well_str_col = 4
well_class_col = None
reasons_col = None
month_col_map = {}

month_name_norm = {
    'Mar-26': 'Mar-26', 'Apr-26': 'Apr-26', 'May-26': 'May-26',
    'June-26': 'Jun-26', 'Jun-26': 'Jun-26',
    'July-26': 'Jul-26', 'Jul-26': 'Jul-26',
    'Aug-26': 'Aug-26', 'Sep-26': 'Sep-26', 'Oct-26': 'Oct-26',
    'Nov-26': 'Nov-26', 'Dec-26': 'Dec-26',
    'Jan-27': 'Jan-27', 'Feb-27': 'Feb-27', 'Mar-27': 'Mar-27'
}

for c in range(1, consolidated_ws.max_column + 1):
    h_val = str(consolidated_ws.cell(detail_header_row, c).value or '').strip()
    h_lower = h_val.lower()
    if h_lower == 'well type':
        well_type_col = c
    elif h_lower == 'complex':
        complex_col = c
    elif h_lower == 'well string':
        well_str_col = c
    elif h_lower == 'well class':
        well_class_col = c
    elif h_lower == 'reasons':
        reasons_col = c
    elif h_val in month_name_norm:
        month_col_map[c] = month_name_norm[h_val]

sorted_month_cols = sorted(month_col_map.keys())
data_start_row = detail_header_row + 2
base_wells_dict = {}

# Process Base Wells from Consolidated_Matrix
for r in range(data_start_row, consolidated_ws.max_row + 1):
    well_type = consolidated_ws.cell(r, well_type_col).value
    if not well_type or str(well_type).strip() != 'Base':
        continue

    well_raw = consolidated_ws.cell(r, well_str_col).value
    if not well_raw:
        continue
    well_str = str(well_raw).strip()
    if not well_str or well_str in new_input_wells:
        continue

    complex_name = consolidated_ws.cell(r, complex_col).value
    well_class_val = consolidated_ws.cell(r, well_class_col).value if well_class_col else None

    # Extract monthly data and pick the latest non-empty Test Date
    monthly_data = {}
    latest_test_date = ''
    for col_base in sorted_month_cols:
        m_label = month_col_map[col_base]
        td = consolidated_ws.cell(r, col_base).value
        td_str = str(td).strip() if td is not None and str(td).strip() else ''
        if td_str:
            latest_test_date = td_str

        liquid = consolidated_ws.cell(r, col_base + 1).value
        oil = consolidated_ws.cell(r, col_base + 2).value
        gas = consolidated_ws.cell(r, col_base + 3).value
        water = consolidated_ws.cell(r, col_base + 4).value

        monthly_data[m_label] = {
            'liquid': float(liquid) if liquid is not None and isinstance(liquid, (int, float)) else 0.0,
            'water_content': float(str(water).strip()) if water is not None and str(water).strip().replace('.', '', 1).isdigit() else 0.0,
            'oil': float(oil) if oil is not None and isinstance(oil, (int, float)) else 0.0,
            'gas': float(gas) if gas is not None and isinstance(gas, (int, float)) else 0.0
        }

    reasons = consolidated_ws.cell(r, reasons_col).value if reasons_col else None

    if well_str not in base_wells_dict:
        base_wells_dict[well_str] = {
            'complex': str(complex_name or '').strip() if complex_name else 'Unknown',
            'well': well_str,
            'well_class': str(well_class_val).strip() if well_class_val else '',
            'test_date': latest_test_date,
            'reasons': str(reasons).strip() if reasons else '',
            'monthly_data': monthly_data
        }
    else:
        base_wells_dict[well_str]['monthly_data'].update(monthly_data)
        if latest_test_date:
            base_wells_dict[well_str]['test_date'] = latest_test_date
        if well_class_val and not base_wells_dict[well_str]['well_class']:
            base_wells_dict[well_str]['well_class'] = str(well_class_val).strip()

base_well_gains = []
base_well_losses = []
base_wells_list = []

all_months = ['Apr-26', 'May-26', 'Jun-26', 'Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26', 'Jan-27', 'Feb-27', 'Mar-27']

for w_str, w_info in base_wells_dict.items():
    m_data = w_info['monthly_data']
    baseline_oil = m_data.get('Apr-26', {}).get('oil', 0.0)

    base_wells_list.append({
        'complex': w_info['complex'],
        'well': w_str,
        'well_class': w_info['well_class'],
        'test_date': w_info['test_date'],
        'reasons': w_info['reasons'],
        'oil_baseline': baseline_oil,
        'monthly_data': m_data
    })

    for m in all_months:
        if m == 'Apr-26':
            continue
        if m in m_data:
            oil_curr = m_data[m]['oil']
            diff = oil_curr - baseline_oil
            if abs(diff) >= 25.0:
                record = {
                    'month': m,
                    'complex': w_info['complex'],
                    'well': w_str,
                    'well_class': w_info['well_class'],
                    'test_date': w_info['test_date'],
                    'reasons': w_info['reasons'],
                    'oil_baseline': baseline_oil,
                    'oil_current': oil_curr,
                    'difference': abs(diff),
                    'monthly_data': m_data
                }
                if diff > 0:
                    base_well_gains.append(record)
                elif diff < 0:
                    base_well_losses.append(record)

print(f"Extracted {len(base_wells_list)} total base wells, {len(base_well_gains)} Base Well Gain records and {len(base_well_losses)} Base Well Loss records.")

summary_rows = []
for r in range(4, 13):
    row_vals = [ws_gains.cell(r, c).value for c in range(1, 15)]
    summary_rows.append(row_vals)

output_data = {
    'summary_table': summary_rows,
    'new_input_gains': new_input_gains,
    'new_input_losses': new_input_losses,
    'base_wells': base_wells_list,
    'base_well_gains': base_well_gains,
    'base_well_losses': base_well_losses,
    'months': all_months
}

out_json = Path("gains_losses_complete_data.json")
with open(out_json, 'w', encoding='utf-8') as f:
    json.dump(output_data, f, ensure_ascii=False, separators=(',', ':'))

print(f"Successfully generated {out_json} with comprehensive base well monthly data!")
