import os
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from datetime import datetime

FILE_PATH = '/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Test data.xlsx'
GAINS_FILE_PATH = '/Users/amanmishra/Library/CloudStorage/OneDrive-OilandNaturalGasCorporationLimited/MH_Dashboard/Gains:Losses/Input_Gains_Latest.xlsx'
OUTPUT_SHEET_NAME = 'Consolidated_Matrix'

# Define chronological month order starting from Mar-26
MONTH_ORDER = [
    'Mar-26', 'Apr-26', 'May-26', 'June-26', 'July-26', 'Aug-26',
    'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26', 'Jan-27', 'Feb-27', 'Mar-27'
]

def parse_float(val):
    if val is None or val == '':
        return 0.0
    try:
        return float(val)
    except (ValueError, TypeError):
        return 0.0

def clean_date_val(val):
    if val is None:
        return ''
    if isinstance(val, datetime):
        return val.strftime('%d-%m-%Y')
    if isinstance(val, str):
        val_str = val.strip()
        if ' ' in val_str:
            val_str = val_str.split(' ')[0]
        for fmt in ('%Y-%m-%d', '%d-%m-%Y', '%d.%m.%Y', '%d/%m/%Y'):
            try:
                dt = datetime.strptime(val_str, fmt)
                return dt.strftime('%d-%m-%Y')
            except ValueError:
                continue
        return val_str
    return str(val)

def normalize_well(name):
    if not name:
        return ''
    return str(name).strip().replace(' ', '').upper()

def load_alloc_hours(wb, m_key):
    alloc_sheet_name = f"{m_key} Alloc"
    alloc_map = {}
    if alloc_sheet_name in wb.sheetnames:
        sheet = wb[alloc_sheet_name]
        for r in range(2, sheet.max_row + 1):
            well_id = sheet.cell(r, 3).value or sheet.cell(r, 11).value # Well Id / Well String
            hrs = parse_float(sheet.cell(r, 13).value) # Hrs Flown (Col M)
            if well_id:
                w_str = str(well_id).strip().upper()
                w_norm = w_str.replace(' ', '')
                # Use well_id alone - keep first occurrence, ignore duplicates
                if w_str not in alloc_map:
                    alloc_map[w_str] = hrs
                if w_norm not in alloc_map:
                    alloc_map[w_norm] = hrs
    return alloc_map

def load_gain_wells():
    gains_data = {}
    if not os.path.exists(GAINS_FILE_PATH):
        print(f"Warning: Input Gains file not found at {GAINS_FILE_PATH}")
        return gains_data

    wb = openpyxl.load_workbook(GAINS_FILE_PATH, data_only=True)
    if 'Gain Sheet 2026-27' in wb.sheetnames:
        sheet = wb['Gain Sheet 2026-27']

        col_month_map = {}
        for c in range(6, 18):
            m_val = sheet.cell(16, c).value
            if m_val:
                m_str = str(m_val).strip()
                if m_str == 'Jun-26':
                    m_str = 'June-26'
                elif m_str == 'Jul-26':
                    m_str = 'July-26'
                if m_str in MONTH_ORDER:
                    col_month_map[c] = m_str

        for r in range(17, sheet.max_row + 1):
            complex_val = sheet.cell(r, 1).value
            w = sheet.cell(r, 2).value
            t = sheet.cell(r, 3).value
            wc = sheet.cell(r, 4).value
            pop_date = sheet.cell(r, 5).value
            if w and t:
                well_str = str(w).strip()
                norm = normalize_well(well_str)
                t_str = str(t).strip().upper()
                if t_str in ('NEW', 'DEV'):
                    w_type = 'Dev'
                elif t_str == 'ST':
                    w_type = 'ST'
                elif t_str == 'WOJ':
                    w_type = 'WOJ'
                else:
                    w_type = t_str

                monthly_oil = {}
                for c, m_key in col_month_map.items():
                    val = sheet.cell(r, c).value
                    if val is not None:
                        monthly_oil[m_key] = parse_float(val)

                if norm not in gains_data:
                    gains_data[norm] = {
                        'complex': str(complex_val).strip() if complex_val else 'UNKNOWN',
                        'well': well_str,
                        'type': w_type,
                        'well_class': str(wc).strip() if wc else '',
                        'pop_date': clean_date_val(pop_date),
                        'monthly_oil': monthly_oil
                    }
    return gains_data

def build_matrix():
    if not os.path.exists(FILE_PATH):
        print(f"Error: File not found at {FILE_PATH}")
        return

    print(f"Loading workbook: {FILE_PATH}")
    wb = openpyxl.load_workbook(FILE_PATH, data_only=True)

    available_sheets = [m for m in MONTH_ORDER if m in wb.sheetnames and wb[m].max_row > 1]
    if not available_sheets:
        print("No valid month sheets found.")
        return

    base_month = 'Mar-26' # Base month is now Mar-26 as requested
    latest_month = available_sheets[-1]
    print(f"Base Month: {base_month} | Latest/End Month: {latest_month}")
    print(f"Active month sheets: {available_sheets}")

    # Load allocation hours for each month (if allocation sheet exists)
    month_alloc_maps = {}
    for m_key in available_sheets:
        month_alloc_maps[m_key] = load_alloc_hours(wb, m_key)

    # Load gain wells mapping from Input_Gains_Latest.xlsx
    gain_wells_map = load_gain_wells()
    print(f"Loaded {len(gain_wells_map)} well records from Input Gains.")

    # Step 1: Collect all unique wells across all active month sheets (applying allocation filter if alloc sheet exists)
    wells_map = {}
    data_store = {}
    well_class_store = {}  # Store well class for each well

    for m_key in available_sheets:
        sheet = wb[m_key]
        alloc_map = month_alloc_maps.get(m_key, {})

        for r in range(2, sheet.max_row + 1):
            complex_val = sheet.cell(r, 1).value
            well_val = sheet.cell(r, 4).value
            if not well_val:
                continue

            complex_str = str(complex_val).strip() if complex_val else 'UNKNOWN'
            well_str = str(well_val).strip()

            w_up = well_str.upper()
            w_norm = normalize_well(well_str)
            # If alloc_map exists for this month and hrs == 0, skip
            if alloc_map:
                hrs = alloc_map.get(w_up, alloc_map.get(w_norm, 24))
                if hrs == 0:
                    continue

            key = (complex_str, well_str)
            if key not in wells_map:
                wells_map[key] = complex_str
                data_store[key] = {}
                well_class_store[key] = ''

            # Update well class from month-wise data (column E) so latest month takes precedence
            well_class_val = sheet.cell(r, 5).value
            if well_class_val and str(well_class_val).strip():
                well_class_store[key] = str(well_class_val).strip()

            test_date = clean_date_val(sheet.cell(r, 6).value)
            liquid = sheet.cell(r, 7).value
            water_pct = sheet.cell(r, 8).value
            oil = sheet.cell(r, 9).value
            gas = sheet.cell(r, 11).value

            data_store[key][m_key] = {
                'test_date': test_date,
                'liquid': liquid,
                'oil': oil,
                'gas': gas,
                'water_pct': water_pct
            }

    # Pre-calculate well type for each well key (Base = test data in Mar-26)
    well_types_store = {}
    well_pop_dates = {}
    for key in wells_map.keys():
        complex_str, well_str = key
        norm_well = normalize_well(well_str)

        gain_info = gain_wells_map.get(norm_well)
        base_data = data_store[key].get(base_month, {})
        has_base_test = bool(base_data.get('test_date'))

        if gain_info:
            w_type = gain_info['type']
            pop_dt = gain_info['pop_date']
        elif has_base_test:
            w_type = 'Base'
            pop_dt = ''
        else:
            w_type = ''
            pop_dt = ''

        well_types_store[key] = w_type
        well_pop_dates[key] = pop_dt

    # Also add any gain wells from Input_Gains_Latest.xlsx that are NOT yet in wells_map
    for norm_well, g_info in gain_wells_map.items():
        g_comp = g_info['complex']
        g_well = g_info['well']
        g_type = g_info['type']
        g_pop = g_info['pop_date']

        found = False
        for (c_str, w_str) in wells_map.keys():
            if normalize_well(w_str) == norm_well:
                found = True
                well_types_store[(c_str, w_str)] = g_type
                well_pop_dates[(c_str, w_str)] = g_pop
                if not well_class_store.get((c_str, w_str)) and g_info.get('well_class'):
                    well_class_store[(c_str, w_str)] = g_info['well_class']
                for m_key, g_oil in g_info['monthly_oil'].items():
                    alloc_map = month_alloc_maps.get(m_key, {})
                    if alloc_map:
                        hrs = alloc_map.get(norm_well, alloc_map.get(normalize_well(norm_well), 24))
                        if hrs == 0:
                            continue

                    if (c_str, w_str) not in data_store:
                        data_store[(c_str, w_str)] = {}
                    if m_key not in data_store[(c_str, w_str)]:
                        data_store[(c_str, w_str)][m_key] = {}
                    data_store[(c_str, w_str)][m_key]['oil'] = g_oil
                break

        if not found:
            new_key = (g_comp, g_well)
            wells_map[new_key] = g_comp
            well_types_store[new_key] = g_type
            well_pop_dates[new_key] = g_pop
            well_class_store[new_key] = g_info.get('well_class', '')
            data_store[new_key] = {}
            for m_key, g_oil in g_info['monthly_oil'].items():
                alloc_map = month_alloc_maps.get(m_key, {})
                if alloc_map:
                    hrs = alloc_map.get(normalize_well(g_well), alloc_map.get(g_well.upper(), 24))
                    if hrs == 0:
                        continue
                data_store[new_key][m_key] = {'oil': g_oil, 'test_date': g_pop}

    for key, w_type in well_types_store.items():
        if w_type in ('Dev', 'ST', 'WOJ'):
            norm_well = normalize_well(key[1])
            g_info = gain_wells_map.get(norm_well)
            if g_info:
                for m_key, g_oil in g_info['monthly_oil'].items():
                    alloc_map = month_alloc_maps.get(m_key, {})
                    if alloc_map:
                        hrs = alloc_map.get(normalize_well(key[1]), alloc_map.get(key[1].upper(), 24))
                        if hrs == 0:
                            if key in data_store and m_key in data_store[key]:
                                data_store[key][m_key]['oil'] = 0.0
                            continue

                    if key not in data_store:
                        data_store[key] = {}
                    if m_key not in data_store[key]:
                        data_store[key][m_key] = {}
                    data_store[key][m_key]['oil'] = g_oil

    print(f"Total unique wells after merging Gain wells & applying allocation filter: {len(wells_map)}")

    # Step 2: Create or recreate the output sheet
    if OUTPUT_SHEET_NAME in wb.sheetnames:
        del wb[OUTPUT_SHEET_NAME]

    out_sheet = wb.create_sheet(title=OUTPUT_SHEET_NAME, index=0)

    # ---------------------------------------------------------
    # PART A: SUMMARY TABLES
    # ---------------------------------------------------------
    font_white_bold = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    font_dark_bold = Font(name='Calibri', size=11, bold=True, color='1F497D')
    font_title = Font(name='Calibri', size=12, bold=True, color='1F497D')

    fill_title = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    fill_header = PatternFill(start_color='1F497D', end_color='1F497D', fill_type='solid')
    fill_sub_header = PatternFill(start_color='2E75B6', end_color='2E75B6', fill_type='solid')
    fill_t2_header = PatternFill(start_color='385723', end_color='385723', fill_type='solid') # Forest green for Table 2
    fill_total = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    thin_border_side = Side(border_style='thin', color='B0C4DE')
    grid_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    pct_col_header = f'% Decline / Gain\n({latest_month} vs Mar-26)'

    # --- Summary Table 1: Total Oil Qty by Well Type ---
    out_sheet.append(['TABLE 1: TOTAL OIL QUANTITY (BOPD) SUMMARY BY WELL TYPE (FY 2026-27)'])
    out_sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=15)
    c = out_sheet.cell(1, 1)
    c.font = font_title
    c.fill = fill_title
    c.alignment = center_align
    out_sheet.row_dimensions[1].height = 25

    t1_headers = ['Well Type'] + MONTH_ORDER + [pct_col_header]
    out_sheet.append(t1_headers)
    out_sheet.row_dimensions[2].height = 30
    for col_idx in range(1, 16):
        cell = out_sheet.cell(2, col_idx)
        cell.font = font_white_bold
        cell.fill = fill_header
        cell.alignment = center_align
        cell.border = grid_border

    t1_row_types = ['Base', 'Dev', 'ST', 'WOJ']

    for w_type in t1_row_types:
        row_vals = [w_type]
        mar_val = 0.0
        latest_val = 0.0
        for m_key in MONTH_ORDER:
            total_oil = 0.0
            if m_key in available_sheets:
                alloc_map = month_alloc_maps.get(m_key, {})
                for key, wt in well_types_store.items():
                    if wt != w_type:
                        continue
                    m_data = data_store[key].get(m_key, {})
                    c_str, w_str = key
                    if alloc_map:
                        hrs = alloc_map.get(w_str.upper(), alloc_map.get(normalize_well(w_str), 24))
                        if hrs == 0:
                            continue

                    if w_type == 'Base':
                        if m_data.get('test_date'):
                            total_oil += parse_float(m_data.get('oil'))
                    else:
                        total_oil += parse_float(m_data.get('oil'))
                row_vals.append(round(total_oil, 2))
            else:
                row_vals.append('')

            if m_key == 'Mar-26':
                mar_val = total_oil
            if m_key == latest_month:
                latest_val = total_oil

        pct_val = (latest_val - mar_val) / mar_val if mar_val > 0 else 0.0
        row_vals.append(round(pct_val, 4))
        out_sheet.append(row_vals)

    total_oil_row = ['Total Oil']
    for m_idx in range(1, 14):
        m_key = MONTH_ORDER[m_idx - 1]
        if m_key in available_sheets:
            col_sum = sum(parse_float(out_sheet.cell(r, m_idx + 1).value) for r in range(3, 7))
            total_oil_row.append(round(col_sum, 2))
        else:
            total_oil_row.append('')

    t1_mar_total = parse_float(out_sheet.cell(3, 2).value)
    t1_latest_total = parse_float(total_oil_row[MONTH_ORDER.index(latest_month) + 1])
    t1_total_pct = (t1_latest_total - t1_mar_total) / t1_mar_total if t1_mar_total > 0 else 0.0
    total_oil_row.append(round(t1_total_pct, 4))
    out_sheet.append(total_oil_row)

    for r in range(3, 8):
        out_sheet.row_dimensions[r].height = 20
        is_total_row = (r == 7)
        for col_idx in range(1, 16):
            cell = out_sheet.cell(r, col_idx)
            cell.alignment = center_align
            cell.border = grid_border
            if is_total_row:
                cell.font = font_dark_bold
                cell.fill = fill_total
            if col_idx > 1 and cell.value != '':
                if col_idx == 15:
                    cell.number_format = '0.0%'
                else:
                    cell.number_format = '#,##0.00'

    # --- Summary Table 2: Month wise Decline/gain wrt Mar-26 ---
    out_sheet.append([]) # Blank row
    t2_start_title_row = 9
    out_sheet.append(['TABLE 2: MONTH WISE DECLINE / GAIN WRT MAR-26 (FY 2026-27)'])
    out_sheet.merge_cells(start_row=t2_start_title_row, start_column=1, end_row=t2_start_title_row, end_column=14)
    c = out_sheet.cell(t2_start_title_row, 1)
    c.font = font_title
    c.fill = fill_title
    c.alignment = center_align
    out_sheet.row_dimensions[t2_start_title_row].height = 25

    t2_header_row = t2_start_title_row + 1
    t2_headers = ['Category / Metric'] + MONTH_ORDER
    out_sheet.append(t2_headers)
    out_sheet.row_dimensions[t2_header_row].height = 30
    for col_idx in range(1, 14):
        cell = out_sheet.cell(t2_header_row, col_idx)
        cell.font = font_white_bold
        cell.fill = fill_t2_header
        cell.alignment = center_align
        cell.border = grid_border

    monthly_totals = {'Base': {}, 'Dev': {}, 'ST': {}, 'WOJ': {}}
    for m_key in MONTH_ORDER:
        if m_key in available_sheets:
            alloc_map = month_alloc_maps.get(m_key, {})
            for wt in ('Base', 'Dev', 'ST', 'WOJ'):
                tot = 0.0
                for key, w_t in well_types_store.items():
                    if w_t != wt:
                        continue
                    m_data = data_store[key].get(m_key, {})
                    c_str, w_str = key
                    if alloc_map:
                        hrs = alloc_map.get(w_str.upper(), alloc_map.get(normalize_well(w_str), 24))
                        if hrs == 0:
                            continue

                    if wt == 'Base':
                        if m_data.get('test_date'):
                            tot += parse_float(m_data.get('oil'))
                    else:
                        tot += parse_float(m_data.get('oil'))
                monthly_totals[wt][m_key] = round(tot, 2)
        else:
            for wt in ('Base', 'Dev', 'ST', 'WOJ'):
                monthly_totals[wt][m_key] = 0.0

    mar_base_woj = monthly_totals['Base']['Mar-26'] + monthly_totals['WOJ']['Mar-26']
    mar_dev_st = monthly_totals['Dev']['Mar-26'] + monthly_totals['ST']['Mar-26']
    mar_total = mar_base_woj + mar_dev_st

    t2_rows_data = []

    # Category 1: Base + WOJ wrt Mar-26
    bw_qty = []
    bw_pct = []
    for m_key in MONTH_ORDER:
        if m_key in available_sheets:
            val_m = monthly_totals['Base'][m_key] + monthly_totals['WOJ'][m_key]
            qty = round(val_m - mar_base_woj, 2)
            pct = round((qty / mar_base_woj), 4) if mar_base_woj > 0 else 0.0
            bw_qty.append(qty)
            bw_pct.append(pct)
        else:
            bw_qty.append('')
            bw_pct.append('')
    t2_rows_data.append(['Base + WOJ - Qty (BOPD)'] + bw_qty)
    t2_rows_data.append(['Base + WOJ - %'] + bw_pct)

    # Category 2: Dev + ST (Inputs) wrt Mar-26
    ds_qty = []
    ds_pct = []
    for m_key in MONTH_ORDER:
        if m_key in available_sheets:
            val_m = monthly_totals['Dev'][m_key] + monthly_totals['ST'][m_key]
            qty = round(val_m - mar_dev_st, 2)
            pct = round((qty / mar_dev_st), 4) if mar_dev_st > 0 else (1.0 if val_m > 0 else 0.0)
            ds_qty.append(qty)
            ds_pct.append(pct)
        else:
            ds_qty.append('')
            ds_pct.append('')
    t2_rows_data.append(['Dev + ST (Inputs) - Qty (BOPD)'] + ds_qty)
    t2_rows_data.append(['Dev + ST (Inputs) - %'] + ds_pct)

    # Category 3: Base + WOJ + Dev + ST (Total) wrt Mar-26
    tot_qty = []
    tot_pct = []
    for m_key in MONTH_ORDER:
        if m_key in available_sheets:
            val_m = sum(monthly_totals[wt][m_key] for wt in ('Base', 'Dev', 'ST', 'WOJ'))
            qty = round(val_m - mar_total, 2)
            pct = round((qty / mar_total), 4) if mar_total > 0 else 0.0
            tot_qty.append(qty)
            tot_pct.append(pct)
        else:
            tot_qty.append('')
            tot_pct.append('')
    t2_rows_data.append(['Base + WOJ + Dev + ST (Total) - Qty (BOPD)'] + tot_qty)
    t2_rows_data.append(['Base + WOJ + Dev + ST (Total) - %'] + tot_pct)

    for r_data in t2_rows_data:
        out_sheet.append(r_data)

    t2_start_data_row = t2_header_row + 1
    t2_end_data_row = t2_start_data_row + len(t2_rows_data) - 1
    for r in range(t2_start_data_row, t2_end_data_row + 1):
        out_sheet.row_dimensions[r].height = 20
        is_pct_row = ('%' in str(out_sheet.cell(r, 1).value))
        is_total_cat = ('Total' in str(out_sheet.cell(r, 1).value))
        for col_idx in range(1, 13 + 1):
            cell = out_sheet.cell(r, col_idx)
            cell.alignment = center_align
            cell.border = grid_border
            if is_total_cat:
                cell.font = font_dark_bold
                cell.fill = fill_total
            if col_idx > 1 and cell.value != '':
                if is_pct_row:
                    cell.number_format = '0.0%'
                else:
                    cell.number_format = '#,##0.00'

    # --- Summary Table 3: Complex-wise Total Oil Qty for Base Wells ---
    out_sheet.append([]) # Blank row
    t3_start_title_row = t2_end_data_row + 2
    out_sheet.append(['TABLE 3: COMPLEX-WISE TOTAL OIL QUANTITY (BOPD) FOR BASE WELLS (FY 2026-27)'])
    out_sheet.merge_cells(start_row=t3_start_title_row, start_column=1, end_row=t3_start_title_row, end_column=15)
    c = out_sheet.cell(t3_start_title_row, 1)
    c.font = font_title
    c.fill = fill_title
    c.alignment = center_align
    out_sheet.row_dimensions[t3_start_title_row].height = 25

    t3_header_row = t3_start_title_row + 1
    t3_headers = ['Complex'] + MONTH_ORDER + [pct_col_header]
    out_sheet.append(t3_headers)
    out_sheet.row_dimensions[t3_header_row].height = 30
    for col_idx in range(1, 16):
        cell = out_sheet.cell(t3_header_row, col_idx)
        cell.font = font_white_bold
        cell.fill = fill_sub_header
        cell.alignment = center_align
        cell.border = grid_border

    base_complexes = sorted(list(set(c_str for (c_str, w_str), wt in well_types_store.items() if wt == 'Base')))

    t3_start_data_row = t3_header_row + 1
    for comp in base_complexes:
        row_vals = [comp]
        comp_mar = 0.0
        comp_latest = 0.0
        for m_key in MONTH_ORDER:
            comp_oil = 0.0
            if m_key in available_sheets:
                alloc_map = month_alloc_maps.get(m_key, {})
                for (c_str, w_str), wt in well_types_store.items():
                    if wt != 'Base' or c_str != comp:
                        continue
                    key = (c_str, w_str)
                    m_data = data_store[key].get(m_key, {})
                    if alloc_map:
                        hrs = alloc_map.get(w_str.upper(), alloc_map.get(normalize_well(w_str), 24))
                        if hrs == 0:
                            continue
                    if m_data.get('test_date'):
                        comp_oil += parse_float(m_data.get('oil'))
                row_vals.append(round(comp_oil, 2))
            else:
                row_vals.append('')

            if m_key == 'Mar-26':
                comp_mar = comp_oil
            if m_key == latest_month:
                comp_latest = comp_oil

        comp_pct = (comp_latest - comp_mar) / comp_mar if comp_mar > 0 else 0.0
        row_vals.append(round(comp_pct, 4))
        out_sheet.append(row_vals)

    t3_end_data_row = t3_start_data_row + len(base_complexes) - 1
    t3_total_row = ['Total Base Oil']
    for m_idx in range(1, 14):
        m_key = MONTH_ORDER[m_idx - 1]
        if m_key in available_sheets:
            col_sum = sum(parse_float(out_sheet.cell(r, m_idx + 1).value) for r in range(t3_start_data_row, t3_end_data_row + 1))
            t3_total_row.append(round(col_sum, 2))
        else:
            t3_total_row.append('')

    t3_mar_total = sum(parse_float(out_sheet.cell(r, MONTH_ORDER.index('Mar-26') + 1).value) for r in range(t3_start_data_row, t3_end_data_row + 1))
    t3_latest_total = sum(parse_float(out_sheet.cell(r, MONTH_ORDER.index(latest_month) + 2).value) for r in range(t3_start_data_row, t3_end_data_row + 1))
    t3_total_pct = (t3_latest_total - t3_mar_total) / t3_mar_total if t3_mar_total > 0 else 0.0
    t3_total_row.append(round(t3_total_pct, 4))
    out_sheet.append(t3_total_row)

    t3_total_row_num = t3_end_data_row + 1
    for r in range(t3_start_data_row, t3_total_row_num + 1):
        out_sheet.row_dimensions[r].height = 20
        is_total_row = (r == t3_total_row_num)
        for col_idx in range(1, 16):
            cell = out_sheet.cell(r, col_idx)
            cell.alignment = center_align
            cell.border = grid_border
            if is_total_row:
                cell.font = font_dark_bold
                cell.fill = fill_total
            if col_idx > 1 and cell.value != '':
                if col_idx == 15:
                    cell.number_format = '0.0%'
                else:
                    cell.number_format = '#,##0.00'

    # Add spacer rows before detailed table
    out_sheet.append([])
    out_sheet.append([])

    # ---------------------------------------------------------
    # PART B: DETAILED DATA TABLE (Variance calculated wrt Mar-26)
    # ---------------------------------------------------------
    header_row_1 = ['Well type', 'Put on production date', 'Complex', 'Well String', 'Well Class']
    header_row_2 = ['', '', '', '', '']

    for m_key in available_sheets:
        header_row_1.extend([m_key, '', '', '', ''])
        header_row_2.extend([
            'Test Date',
            'Liquid (BLPD)',
            'Oil (BOPD)',
            'Form Gas (M3/Day)',
            'Water Content %'
        ])

    header_row_1.extend(['Variance', '', '', '', 'Reasons'])
    header_row_2.extend([
        'Diff in Liq',
        'Diff in Oil',
        'Diff in Gas',
        'Diff in Water Content',
        ''
    ])

    out_sheet.append(header_row_1)
    out_sheet.append(header_row_2)

    detail_header_row_1 = out_sheet.max_row - 1
    detail_header_row_2 = out_sheet.max_row

    for c in range(1, 6):
        out_sheet.merge_cells(start_row=detail_header_row_1, start_column=c, end_row=detail_header_row_2, end_column=c)

    col_idx = 6
    for m_key in available_sheets:
        out_sheet.merge_cells(start_row=detail_header_row_1, start_column=col_idx, end_row=detail_header_row_1, end_column=col_idx + 4)
        col_idx += 5

    diff_start_col = col_idx
    out_sheet.merge_cells(start_row=detail_header_row_1, start_column=diff_start_col, end_row=detail_header_row_1, end_column=diff_start_col + 3)

    reasons_col = diff_start_col + 4
    out_sheet.merge_cells(start_row=detail_header_row_1, start_column=reasons_col, end_row=detail_header_row_2, end_column=reasons_col)

    fill_base = PatternFill(start_color='1F497D', end_color='1F497D', fill_type='solid')
    fill_month_h1 = PatternFill(start_color='2E75B6', end_color='2E75B6', fill_type='solid')
    fill_month_h2 = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
    fill_var_h1 = PatternFill(start_color='385723', end_color='385723', fill_type='solid')
    fill_var_h2 = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    fill_reasons = PatternFill(start_color='595959', end_color='595959', fill_type='solid')

    for col in range(1, out_sheet.max_column + 1):
        if col in [1, 2, 3, 4, 5]:
            fill = fill_base
            font = font_white_bold
        elif col == reasons_col:
            fill = fill_reasons
            font = font_white_bold
        elif col >= diff_start_col:
            fill = fill_var_h1 if col == diff_start_col else fill_var_h2
            font = font_white_bold if col == diff_start_col else font_dark_bold
        else:
            is_h1 = ((col - 6) % 5 == 0)
            fill = fill_month_h1 if is_h1 else fill_month_h2
            font = font_white_bold if is_h1 else font_dark_bold

        c1 = out_sheet.cell(row=detail_header_row_1, column=col)
        c1.alignment = center_align
        c1.fill = fill
        c1.font = font
        c1.border = grid_border

        c2 = out_sheet.cell(row=detail_header_row_2, column=col)
        c2.alignment = center_align
        c2.fill = fill if (col in [1, 2, 3, 4, 5, reasons_col] or (col >= diff_start_col and col < diff_start_col + 4)) else fill_month_h2
        c2.font = font if (col in [1, 2, 3, 4, 5, reasons_col] or (col >= diff_start_col and col < diff_start_col + 4)) else font_dark_bold
        c2.border = grid_border

    # Populate Data Rows for Detailed Table (Variance wrt Mar-26)
    sorted_keys = sorted(wells_map.keys(), key=lambda x: (x[0], x[1]))

    for key in sorted_keys:
        complex_str, well_str = key
        w_type = well_types_store[key]
        pop_date = well_pop_dates[key]
        well_class = well_class_store.get(key, '')

        row_data = [w_type, pop_date, complex_str, well_str, well_class]

        for m_key in available_sheets:
            alloc_map = month_alloc_maps.get(m_key, {})
            if alloc_map:
                hrs = alloc_map.get(well_str.upper(), alloc_map.get(normalize_well(well_str), 24))
            else:
                hrs = 24

            m_data = data_store[key].get(m_key, {})
            if hrs == 0 or not m_data:
                row_data.extend(['', '', '', '', ''])
            else:
                row_data.extend([
                    m_data.get('test_date', ''),
                    m_data.get('liquid'),
                    m_data.get('oil'),
                    m_data.get('gas'),
                    m_data.get('water_pct')
                ])

        base_data = data_store[key].get(base_month, {}) # base_month is now Mar-26
        latest_data = data_store[key].get(latest_month, {})

        base_liq = parse_float(base_data.get('liquid'))
        latest_liq = parse_float(latest_data.get('liquid'))
        var_liq = latest_liq - base_liq

        base_oil = parse_float(base_data.get('oil'))
        latest_oil = parse_float(latest_data.get('oil'))
        var_oil = latest_oil - base_oil

        base_gas = parse_float(base_data.get('gas'))
        latest_gas = parse_float(latest_data.get('gas'))
        var_gas = latest_gas - base_gas

        base_water = parse_float(base_data.get('water_pct'))
        latest_water = parse_float(latest_data.get('water_pct'))
        var_water = latest_water - base_water

        row_data.extend([var_liq, var_oil, var_gas, var_water])

        reason = ""
        if var_oil < 0:
            liq_decreased = var_liq < 0
            water_increased = var_water > 0

            if liq_decreased and water_increased:
                reason = "Both"
            elif liq_decreased:
                reason = "Decrease in Liquid"
            elif water_increased:
                reason = "Increase in Water Content"
            else:
                reason = "Other / GOR / Well Closure"
        elif var_oil > 0:
            reason = "Gain"
        else:
            reason = "Stable / No Change"

        row_data.append(reason)
        out_sheet.append(row_data)

    # Enable AutoFilter starting on the metric header row (detail_header_row_2)
    last_col_letter = openpyxl.utils.get_column_letter(out_sheet.max_column)
    out_sheet.auto_filter.ref = f"A{detail_header_row_2}:{last_col_letter}{out_sheet.max_row}"

    # Step 5: Center-align Test Date & POP date columns and auto-adjust column widths
    for col_idx in range(1, out_sheet.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        max_len = 0

        is_date_col = (col_idx in (2, 5)) or ((col_idx >= 6) and ((col_idx - 6) % 5 == 0))

        for row_idx in range(detail_header_row_2 + 1, out_sheet.max_row + 1):
            cell = out_sheet.cell(row=row_idx, column=col_idx)
            if is_date_col and cell.value:
                cell.alignment = Alignment(horizontal='center', vertical='center')

            val_str = str(cell.value or '')
            if len(val_str) > max_len:
                max_len = len(val_str)

        h1_len = len(str(out_sheet.cell(detail_header_row_1, col_idx).value or ''))
        h2_len = len(str(out_sheet.cell(detail_header_row_2, col_idx).value or ''))
        max_len = max(max_len, h1_len, h2_len)

        if col_idx == 1:
            # Well type column - set to smaller width
            max_len = min(max_len, 12)
        elif col_idx == 2:
            # Put on production date column - set to smaller width
            max_len = min(max_len, 18)

        out_sheet.column_dimensions[col_letter].width = max(max_len + 4, 14)

    # Set Consolidated_Matrix as the default active/open sheet
    for ws in wb.worksheets:
        for sv in ws.views.sheetView:
            sv.tabSelected = False
    out_sheet.sheet_view.tabSelected = True
    wb.active = 0
    if wb.views:
        wb.views[0].activeTab = 0
        wb.views[0].firstSheet = 0

    wb.save(FILE_PATH)
    print(f"\nSuccessfully generated '{OUTPUT_SHEET_NAME}' including Mar-26 columns and baseline comparison wrt Mar-26.")

if __name__ == '__main__':
    build_matrix()
