import os
import argparse
import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

def copy_format(src_cell, dest_cell):
    """Helper to copy style formatting from one cell to another."""
    if src_cell.font:
        dest_cell.font = Font(
            name=src_cell.font.name,
            size=src_cell.font.size,
            bold=src_cell.font.bold,
            italic=src_cell.font.italic,
            strike=src_cell.font.strike,
            color=src_cell.font.color
        )
    if src_cell.fill:
        dest_cell.fill = PatternFill(
            fill_type=src_cell.fill.fill_type,
            fgColor=src_cell.fill.fgColor,
            bgColor=src_cell.fill.bgColor
        )
    if src_cell.border:
        dest_cell.border = Border(
            left=src_cell.border.left,
            right=src_cell.border.right,
            top=src_cell.border.top,
            bottom=src_cell.border.bottom
        )
    if src_cell.alignment:
        dest_cell.alignment = Alignment(
            horizontal=src_cell.alignment.horizontal,
            vertical=src_cell.alignment.vertical,
            wrap_text=src_cell.alignment.wrap_text,
            shrink_to_fit=src_cell.alignment.shrink_to_fit,
            indent=src_cell.alignment.indent
        )
    if src_cell.number_format:
        dest_cell.number_format = src_cell.number_format

def main():
    parser = argparse.ArgumentParser(description="Automate attendance report Excel generation from raw CSV data.")
    parser.add_argument("--csv", required=True, help="Path to raw check-in/check-out CSV file.")
    parser.add_argument("--template", required=True, help="Path to template Excel file (to copy formatting from).")
    parser.add_argument("--output", required=True, help="Path to save the generated Excel report.")
    args = parser.parse_args()

    print(f"Reading CSV data: {args.csv}")
    df = pd.read_csv(args.csv)
    df['Date_parsed'] = pd.to_datetime(df['Date'], dayfirst=True)

    # Find date range dynamically from the CSV
    min_date = df['Date_parsed'].min().date()
    max_date = df['Date_parsed'].max().date()
    
    # Exclude July 1st if it is incomplete (has check-ins but no check-outs for most users)
    # We check if the last day has checkout records. If there are no checkouts on the max date,
    # and the max date is July 1st, we exclude it to generate a clean June report.
    checkouts_max_date = df[df['Date_parsed'].dt.date == max_date]['Activity'].value_counts().get('CheckedOut', 0)
    if checkouts_max_date == 0 and max_date.month == 7 and max_date.day == 1:
        print("Detected incomplete July 1st data. Truncating range to end of June.")
        df_filtered = df[df['Date_parsed'].dt.month == 6].copy()
        max_date = datetime.date(2026, 6, 30)
    else:
        df_filtered = df.copy()

    # Sort records
    df_filtered = df_filtered.sort_values(by=['Date_parsed', 'Time'])

    # Re-calculate date range
    date_list = []
    curr = min_date
    while curr <= max_date:
        date_list.append(curr)
        curr += datetime.timedelta(days=1)

    print(f"Reporting Period: {min_date.strftime('%d-%b-%Y')} to {max_date.strftime('%d-%b-%Y')} ({len(date_list)} days)")

    # Identify unique employees and extract their metadata from CSV
    employees = sorted(df_filtered['Employee Name'].unique())
    print(f"Found employees: {employees}")

    employee_meta = {}
    for emp in employees:
        emp_df = df_filtered[df_filtered['Employee Name'] == emp]
        first_row = emp_df.iloc[0]
        
        # Extract metadata
        mobile = str(int(first_row['Mobile Number'])) if not pd.isna(first_row['Mobile Number']) else '-'
        dept = str(first_row['Department']) if not pd.isna(first_row['Department']) else '-'
        role = str(first_row['Role']) if not pd.isna(first_row['Role']) else '-'
        manager = str(first_row['Manager Name']) if not pd.isna(first_row['Manager Name']) else '-'
        shift_start = str(first_row['Shift Start Time']) if not pd.isna(first_row['Shift Start Time']) else '-'
        shift_end = str(first_row['Shift End Time']) if not pd.isna(first_row['Shift End Time']) else '-'
        shift_dur = float(first_row['Shift Duration(Hrs)']) if not pd.isna(first_row['Shift Duration(Hrs)']) else 8.5
        
        employee_meta[emp] = {
            'mobile': mobile, 'dept': dept, 'role': role, 'manager': manager,
            'shift_start': shift_start, 'shift_end': shift_end, 'shift_dur': shift_dur
        }

    # Process daily and summary stats per employee
    emp_data = {}
    total_working_days = sum(1 for d in date_list if d.weekday() != 6) # Working days (Monday to Saturday)

    for emp in employees:
        emp_df = df_filtered[df_filtered['Employee Name'] == emp]
        meta = employee_meta[emp]
        
        days_list = []
        present_days = 0
        absent_days = 0
        sundays_in_period = 0
        late_arrivals = 0
        total_work_hours = 0.0
        
        for idx, d in enumerate(date_list, 1):
            is_sunday = (d.weekday() == 6)
            if is_sunday:
                sundays_in_period += 1
                
            day_str = d.strftime('%A')
            date_str = d.strftime('%d-%b-%Y')
            
            day_records = emp_df[emp_df['Date_parsed'].dt.date == d]
            
            if len(day_records) == 0:
                status = 'SUNDAY' if is_sunday else 'ABSENT'
                if not is_sunday:
                    absent_days += 1
                days_list.append({
                    's_no': idx, 'date': date_str, 'day': day_str, 'status': status,
                    'first_in': '-', 'last_out': '-', 'hours': '-', 'late': '-', 'overtime': '-'
                })
                continue
                
            # Employee was present (even if it is a Sunday!)
            status = 'PRESENT'
            present_days += 1
            
            checkins = day_records[day_records['Activity'] == 'CheckedIn']
            checkouts = day_records[day_records['Activity'] == 'CheckedOut']
            
            first_in = None
            if len(checkins) > 0:
                parsed_in = pd.to_datetime(checkins['Time'], format='%I:%M:%S %p')
                first_in = checkins.loc[parsed_in.idxmin(), 'Time']
                
            last_out = None
            if len(checkouts) > 0:
                parsed_out = pd.to_datetime(checkouts['Time'], format='%I:%M:%S %p')
                last_out = checkouts.loc[parsed_out.idxmax(), 'Time']
                
            # Calculate hours and overtime
            hours = '-'
            overtime = '-'
            if first_in and last_out:
                in_dt = datetime.datetime.strptime(first_in, "%I:%M:%S %p")
                out_dt = datetime.datetime.strptime(last_out, "%I:%M:%S %p")
                work_dur = round((out_dt - in_dt).total_seconds() / 3600.0, 2)
                hours = work_dur
                total_work_hours += work_dur
                
                if work_dur > meta['shift_dur']:
                    overtime = round(work_dur - meta['shift_dur'], 2)
                    
            # Check late arrival (if check-in is after shift start and not Sunday)
            late = '-'
            if first_in and not is_sunday:
                in_t = datetime.datetime.strptime(first_in, "%I:%M:%S %p").time()
                start_t = datetime.datetime.strptime(meta['shift_start'], "%I:%M %p").time()
                if in_t > start_t:
                    late = 'YES'
                    late_arrivals += 1
                    
            days_list.append({
                's_no': idx, 'date': date_str, 'day': day_str, 'status': status,
                'first_in': first_in if first_in else '-',
                'last_out': last_out if last_out else '-',
                'hours': hours,
                'late': late,
                'overtime': overtime
            })
            
        avg_hours = round(total_work_hours / present_days, 2) if present_days > 0 else 0.0
        att_pct = round((present_days / total_working_days) * 100.0, 1)
        overtime_hours = round(sum(d['overtime'] for d in days_list if isinstance(d['overtime'], float)), 2)
        
        emp_data[emp] = {
            'days': days_list,
            'stats': {
                'total_working_days': total_working_days,
                'present_days': present_days,
                'absent_days': absent_days,
                'sundays': sundays_in_period,
                'late_arrivals': late_arrivals,
                'total_hours': round(total_work_hours, 2),
                'avg_hours': avg_hours,
                'overtime_hours': overtime_hours,
                'att_pct': att_pct
            }
        }

    # Load Template Workbook
    print(f"Loading template Excel file: {args.template}")
    wb_temp = openpyxl.load_workbook(args.template, data_only=False)
    
    # Create new workbook
    wb_new = openpyxl.Workbook()
    wb_new.remove(wb_new.active) # Remove default sheet
    
    # Create sheets in exact order
    sheet_names = ['Summary', 'Daily Combined'] + employees
    for name in sheet_names:
        wb_new.create_sheet(title=name)

    # ----------------- SUMMARY SHEET -----------------
    print("Writing Summary Sheet...")
    ws_sum_temp = wb_temp['Summary']
    ws_sum_new = wb_new['Summary']
    
    # Copy column widths
    for col in range(1, 15):
        col_letter = get_column_letter(col)
        ws_sum_new.column_dimensions[col_letter].width = ws_sum_temp.column_dimensions[col_letter].width if col_letter in ws_sum_temp.column_dimensions else 15.0

    # Copy Rows 1-3 (Title, Period, Generated Time)
    for r in [1, 2, 3]:
        ws_sum_new.row_dimensions[r].height = ws_sum_temp.row_dimensions[r].height
        for col in range(1, 15):
            cell_id = f"{get_column_letter(col)}{r}"
            src_cell = ws_sum_temp[cell_id]
            dest_cell = ws_sum_new[cell_id]
            copy_format(src_cell, dest_cell)
            if r == 1:
                dest_cell.value = "LNJ CORPORATE - ATTENDANCE SUMMARY REPORT"
            elif r == 2:
                dest_cell.value = f"Period: {min_date.strftime('%d-%b-%Y')} to {max_date.strftime('%d-%b-%Y')}"
            elif r == 3:
                dest_cell.value = f"Report Generated: {datetime.datetime.now().strftime('%d-%b-%Y %I:%M %p')}"

    # Merge title cells
    ws_sum_new.merge_cells('A1:L1')
    ws_sum_new.merge_cells('A2:L2')
    ws_sum_new.merge_cells('A3:L3')

    # Copy Header (Row 5)
    ws_sum_new.row_dimensions[5].height = ws_sum_temp.row_dimensions[5].height
    for col in range(1, 15):
        cell_id = f"{get_column_letter(col)}5"
        src_cell = ws_sum_temp[cell_id]
        dest_cell = ws_sum_new[cell_id]
        copy_format(src_cell, dest_cell)
        dest_cell.value = src_cell.value

    # Copy Employee Rows (6 onwards)
    for i, emp in enumerate(employees, 6):
        ws_sum_new.row_dimensions[i].height = ws_sum_temp.row_dimensions[6].height # Copy from sample data row 6
        stats = emp_data[emp]['stats']
        meta = employee_meta[emp]
        
        row_values = {
            1: i - 5,
            2: emp,
            3: int(meta['mobile']) if meta['mobile'] != '-' else '-',
            4: meta['dept'],
            5: meta['role'],
            6: meta['manager'] if meta['manager'] != '-' else None,
            7: stats['total_working_days'],
            8: stats['present_days'],
            9: stats['absent_days'],
            10: stats['sundays'],
            11: stats['late_arrivals'],
            12: stats['avg_hours'],
            13: stats['total_hours'],
            14: f"{stats['att_pct']}%"
        }
        
        for col in range(1, 15):
            cell_id = f"{get_column_letter(col)}{i}"
            src_cell = ws_sum_temp.cell(row=6, column=col) # Copy formatting from data row 6
            dest_cell = ws_sum_new[cell_id]
            copy_format(src_cell, dest_cell)
            dest_cell.value = row_values[col]
            
            # Apply attendance percentage colors
            if col == 14:
                att = stats['att_pct']
                if att >= 90.0:
                    dest_cell.fill = PatternFill(fill_type='solid', fgColor='C6EFCE', bgColor='C6EFCE')
                elif att < 75.0:
                    dest_cell.fill = PatternFill(fill_type='solid', fgColor='FFC7CE', bgColor='FFC7CE')
                else:
                    dest_cell.fill = PatternFill(fill_type=None)

    # Copy Legend Row
    legend_row_idx = len(employees) + 7
    ws_sum_new.row_dimensions[legend_row_idx].height = ws_sum_temp.row_dimensions[14].height
    for col in range(1, 15):
        cell_id = f"{get_column_letter(col)}{legend_row_idx}"
        src_cell = ws_sum_temp.cell(row=14, column=col) # Copy from legend row 14
        dest_cell = ws_sum_new[cell_id]
        copy_format(src_cell, dest_cell)
        dest_cell.value = src_cell.value


    # ----------------- DAILY COMBINED SHEET -----------------
    print("Writing Daily Combined Sheet...")
    ws_comb_temp = wb_temp['Daily Combined']
    ws_comb_new = wb_new['Daily Combined']

    # Column widths
    ws_comb_new.column_dimensions['A'].width = 30.0
    ws_comb_new.column_dimensions['B'].width = 12.0
    col_idx = 3
    for emp in employees:
        ws_comb_new.column_dimensions[get_column_letter(col_idx)].width = ws_comb_temp.column_dimensions[get_column_letter(col_idx)].width if get_column_letter(col_idx) in ws_comb_temp.column_dimensions else 16.0
        ws_comb_new.column_dimensions[get_column_letter(col_idx+1)].width = 11.0
        ws_comb_new.column_dimensions[get_column_letter(col_idx+2)].width = 12.0
        ws_comb_new.column_dimensions[get_column_letter(col_idx+3)].width = 8.0
        col_idx += 4

    # Row 1: Title
    ws_comb_new.row_dimensions[1].height = ws_comb_temp.row_dimensions[1].height
    for col in range(1, len(employees)*4 + 3):
        cell_id = f"{get_column_letter(col)}1"
        src_cell = ws_comb_temp[cell_id] if col <= 30 else ws_comb_temp['A1']
        dest_cell = ws_comb_new[cell_id]
        copy_format(src_cell, dest_cell)
    ws_comb_new['A1'].value = "DAILY ATTENDANCE - ALL EMPLOYEES"
    ws_comb_new.merge_cells(f"A1:{get_column_letter(len(employees)*4 + 2)}1")

    # Row 2: Employee names
    ws_comb_new.row_dimensions[2].height = ws_comb_temp.row_dimensions[2].height
    for col in range(1, len(employees)*4 + 3):
        cell_id = f"{get_column_letter(col)}2"
        src_cell = ws_comb_temp[cell_id] if col <= 30 else ws_comb_temp['C2']
        dest_cell = ws_comb_new[cell_id]
        copy_format(src_cell, dest_cell)
        
    col_idx = 3
    for emp in employees:
        start_col = get_column_letter(col_idx)
        end_col = get_column_letter(col_idx+3)
        ws_comb_new[f"{start_col}2"].value = emp
        ws_comb_new.merge_cells(f"{start_col}2:{end_col}2")
        col_idx += 4

    # Row 3: Table Headers
    ws_comb_new.row_dimensions[3].height = ws_comb_temp.row_dimensions[3].height
    for col in range(1, len(employees)*4 + 3):
        cell_id = f"{get_column_letter(col)}3"
        src_cell = ws_comb_temp[cell_id] if col <= 30 else ws_comb_temp['C3']
        dest_cell = ws_comb_new[cell_id]
        copy_format(src_cell, dest_cell)
        dest_cell.value = src_cell.value if col <= 2 or src_cell.value else ws_comb_temp.cell(row=3, column=((col-3)%4)+3).value

    # Data rows (4 onwards)
    for idx, d in enumerate(date_list, 4):
        ws_comb_new.row_dimensions[idx].height = ws_comb_temp.row_dimensions[4].height
        is_sunday = (d.weekday() == 6)
        date_str = d.strftime('%d-%b-%Y')
        day_str = d.strftime('%A')
        
        cell_a = ws_comb_new[f"A{idx}"]
        cell_b = ws_comb_new[f"B{idx}"]
        cell_a.value = date_str
        cell_b.value = day_str
        
        copy_format(ws_comb_temp[f"A4"], cell_a)
        copy_format(ws_comb_temp[f"B4"], cell_b)
        
        # Color Date/Day yellow on Sunday
        if is_sunday:
            cell_a.fill = PatternFill(fill_type='solid', fgColor='FFF2CC', bgColor='FFF2CC')
            cell_b.fill = PatternFill(fill_type='solid', fgColor='FFF2CC', bgColor='FFF2CC')
        else:
            cell_a.fill = PatternFill(fill_type=None)
            cell_b.fill = PatternFill(fill_type=None)
            
        col_idx = 3
        for emp in employees:
            emp_day = emp_data[emp]['days'][idx-4]
            
            col_status = get_column_letter(col_idx)
            col_in = get_column_letter(col_idx+1)
            col_out = get_column_letter(col_idx+2)
            col_hours = get_column_letter(col_idx+3)
            
            cell_status = ws_comb_new[f"{col_status}{idx}"]
            cell_in = ws_comb_new[f"{col_in}{idx}"]
            cell_out = ws_comb_new[f"{col_out}{idx}"]
            cell_hours = ws_comb_new[f"{col_hours}{idx}"]
            
            # Format times as H:MM AM/PM
            in_val = emp_day['first_in']
            if in_val and in_val != '-':
                in_t = datetime.datetime.strptime(in_val, "%I:%M:%S %p").strftime("%I:%M %p")
                if in_t.startswith('0'):
                    in_t = in_t[1:]
            else:
                in_t = '-'
                
            out_val = emp_day['last_out']
            if out_val and out_val != '-':
                out_t = datetime.datetime.strptime(out_val, "%I:%M:%S %p").strftime("%I:%M %p")
                if out_t.startswith('0'):
                    out_t = out_t[1:]
            else:
                out_t = '-'
                
            cell_status.value = emp_day['status']
            cell_in.value = in_t
            cell_out.value = out_t
            cell_hours.value = emp_day['hours']
            
            copy_format(ws_comb_temp[f"C4"], cell_status)
            copy_format(ws_comb_temp[f"D4"], cell_in)
            copy_format(ws_comb_temp[f"E4"], cell_out)
            copy_format(ws_comb_temp[f"F4"], cell_hours)
            
            # Status fills
            if emp_day['status'] == 'PRESENT':
                cell_status.fill = PatternFill(fill_type='solid', fgColor='C6EFCE', bgColor='C6EFCE')
            elif emp_day['status'] == 'ABSENT':
                cell_status.fill = PatternFill(fill_type='solid', fgColor='FFC7CE', bgColor='FFC7CE')
            elif emp_day['status'] == 'SUNDAY':
                cell_status.fill = PatternFill(fill_type='solid', fgColor='FFF2CC', bgColor='FFF2CC')
                
            # Late check-in fill
            if emp_day['late'] == 'YES':
                cell_in.fill = PatternFill(fill_type='solid', fgColor='FCE4D6', bgColor='FCE4D6')
            else:
                cell_in.fill = PatternFill(fill_type=None)
                
            cell_out.fill = PatternFill(fill_type=None)
            cell_hours.fill = PatternFill(fill_type=None)
            
            col_idx += 4


    # ----------------- EMPLOYEE SHEETS -----------------
    ws_emp_temp = wb_temp['Awani Kothari'] # Use Awani Kothari as style template for employee sheets
    
    for emp in employees:
        print(f"Writing sheet for employee: {emp}...")
        ws_new = wb_new[emp]
        
        # Column widths
        for col in range(1, 10):
            col_letter = get_column_letter(col)
            ws_new.column_dimensions[col_letter].width = ws_emp_temp.column_dimensions[col_letter].width if col_letter in ws_emp_temp.column_dimensions else 15.0
            
        # Row 1: Title
        ws_new.row_dimensions[1].height = ws_emp_temp.row_dimensions[1].height
        for col in range(1, 10):
            cell_id = f"{get_column_letter(col)}1"
            src_cell = ws_emp_temp[cell_id]
            dest_cell = ws_new[cell_id]
            copy_format(src_cell, dest_cell)
        ws_new['A1'].value = f"ATTENDANCE RECORD - {emp}"
        ws_new.merge_cells('A1:H1')
        
        # Row 3-6: Metadata
        meta = employee_meta[emp]
        meta_values = {
            'B3': meta['dept'], 'E3': meta['role'],
            'B4': int(meta['mobile']) if meta['mobile'] != '-' else '-', 'E4': meta['manager'] if meta['manager'] != '-' else None,
            'B5': meta['shift_start'], 'E5': meta['shift_end'],
            'B6': f"{min_date.strftime('%d-%b-%Y')} to {max_date.strftime('%d-%b-%Y')}", 'E6': f"{meta['shift_dur']} Hrs"
        }
        
        for r in [3, 4, 5, 6]:
            ws_new.row_dimensions[r].height = ws_emp_temp.row_dimensions[r].height
            for col in range(1, 10):
                cell_id = f"{get_column_letter(col)}{r}"
                src_cell = ws_emp_temp[cell_id]
                dest_cell = ws_new[cell_id]
                copy_format(src_cell, dest_cell)
                if cell_id in meta_values:
                    dest_cell.value = meta_values[cell_id]
                elif src_cell.value:
                    dest_cell.value = src_cell.value
                    
        # Row 8: Table Header
        ws_new.row_dimensions[8].height = ws_emp_temp.row_dimensions[8].height
        for col in range(1, 10):
            cell_id = f"{get_column_letter(col)}8"
            src_cell = ws_emp_temp[cell_id]
            dest_cell = ws_new[cell_id]
            copy_format(src_cell, dest_cell)
            dest_cell.value = src_cell.value
            
        # Rows 9 to End (Data)
        days_data = emp_data[emp]['days']
        for idx, day_info in enumerate(days_data, 9):
            ws_new.row_dimensions[idx].height = ws_emp_temp.row_dimensions[9].height
            
            row_vals = {
                1: day_info['s_no'],
                2: day_info['date'],
                3: day_info['day'],
                4: day_info['status'],
                5: day_info['first_in'],
                6: day_info['last_out'],
                7: day_info['hours'],
                8: day_info['late'],
                9: day_info['overtime']
            }
            
            for col in range(1, 10):
                cell_id = f"{get_column_letter(col)}{idx}"
                src_cell = ws_emp_temp.cell(row=9, column=col) # Copy from row 9
                dest_cell = ws_new[cell_id]
                copy_format(src_cell, dest_cell)
                dest_cell.value = row_vals[col]
                
                # Fills based on Status
                if day_info['status'] == 'ABSENT':
                    dest_cell.fill = PatternFill(fill_type='solid', fgColor='FFC7CE', bgColor='FFC7CE')
                elif day_info['status'] == 'SUNDAY':
                    dest_cell.fill = PatternFill(fill_type='solid', fgColor='FFF2CC', bgColor='FFF2CC')
                elif day_info['status'] == 'PRESENT':
                    dest_cell.fill = PatternFill(fill_type='solid', fgColor='C6EFCE', bgColor='C6EFCE')
                    
                    # Late check-in overrides
                    if day_info['late'] == 'YES':
                        if col == 5 or col == 8:
                            dest_cell.fill = PatternFill(fill_type='solid', fgColor='FCE4D6', bgColor='FCE4D6')

        # Empty spacing row
        spacing_row_idx = len(days_data) + 9
        
        # Monthly Statistics Block (spacing_row_idx + 1)
        stats_header_idx = spacing_row_idx + 1
        ws_new.row_dimensions[stats_header_idx].height = ws_emp_temp.row_dimensions[42].height # May stats header was row 42
        for col in range(1, 10):
            cell_id = f"{get_column_letter(col)}{stats_header_idx}"
            src_cell = ws_emp_temp.cell(row=42, column=col)
            dest_cell = ws_new[cell_id]
            copy_format(src_cell, dest_cell)
        ws_new[f"A{stats_header_idx}"].value = "── MONTHLY STATISTICS ──"
        ws_new.merge_cells(f"A{stats_header_idx}:C{stats_header_idx}")
        
        # Statistics details (rows stats_header_idx + 1 to stats_header_idx + 9)
        stats = emp_data[emp]['stats']
        stat_labels = {
            stats_header_idx + 1: ("Total Working Days (excl. Sundays):", stats['total_working_days']),
            stats_header_idx + 2: ("Days Present:", stats['present_days']),
            stats_header_idx + 3: ("Days Absent:", stats['absent_days']),
            stats_header_idx + 4: ("Sundays in Period:", stats['sundays']),
            stats_header_idx + 5: ("Late Arrivals:", stats['late_arrivals']),
            stats_header_idx + 6: ("Total Work Hours:", stats['total_hours']),
            stats_header_idx + 7: ("Average Daily Work Hours:", stats['avg_hours']),
            stats_header_idx + 8: ("Total Overtime Hours:", stats['overtime_hours']),
            stats_header_idx + 9: ("Attendance Percentage:", f"{stats['att_pct']}%")
        }
        
        for r_stat in range(stats_header_idx + 1, stats_header_idx + 10):
            ws_new.row_dimensions[r_stat].height = ws_emp_temp.row_dimensions[r_stat - stats_header_idx + 42].height
            
            # Copy template styling for columns B and D
            for col in range(1, 10):
                cell_id = f"{get_column_letter(col)}{r_stat}"
                src_cell = ws_emp_temp.cell(row=r_stat - stats_header_idx + 42, column=col)
                dest_cell = ws_new[cell_id]
                copy_format(src_cell, dest_cell)
                
            label, val = stat_labels[r_stat]
            ws_new[f"B{r_stat}"].value = label
            ws_new[f"D{r_stat}"].value = val

    # Save output Excel workbook
    print(f"Saving output Excel file: {args.output}")
    wb_new.save(args.output)
    print("Report generated successfully!")

if __name__ == "__main__":
    main()
