import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter, range_boundaries
import io
from openpyxl.styles import Font

def get_excel_info(file):
    xl = pd.ExcelFile(file)
    return xl.sheet_names

def get_column_names(file, sheet_name):
    df = pd.read_excel(file, sheet_name=sheet_name, nrows=0)
    return df.columns.tolist()

def get_column_letter_from_name(file, sheet_name, col_name):
    df = pd.read_excel(file, sheet_name=sheet_name, nrows=0)
    if col_name in df.columns:
        col_index = df.columns.get_loc(col_name) + 1
        return get_column_letter(col_index)
    return None

def run_yearly_recon(yearly_data, schema_file):
    """
    yearly_data: The dictionary from st.session_state containing 12 months of data.
    schema_file: The master template.
    """
    wb_schema = load_workbook(schema_file)
    
    # 1. Setup the Master Yearly Log
    recon_name = "Master_Yearly_Recon_Log"
    if recon_name in wb_schema.sheetnames:
        del wb_schema[recon_name]
    recon_ws = wb_schema.create_sheet(title=recon_name)
    recon_ws.freeze_panes = "A2"
    
    current_row = 1
    months_order = ["January", "February", "March", "April", "May", "June", 
                    "July", "August", "September", "October", "November", "December"]

    # 2. Outer Loop: Go through each month in order
    for month in months_order:
        month_info = yearly_data.get(month)
        
        # Skip if no file was uploaded for this month
        if not month_info or month_info.get("file") is None:
            continue
            
        src_file = month_info["file"]
        sheet_mapping = month_info["sheet_mapping"]
        col_mapping = month_info["col_mapping"]
        
        wb_source = load_workbook(src_file)

        # --- Month Header (Red) ---
        month_cell = recon_ws.cell(row=current_row, column=1)
        month_cell.value = f"📅 PERIOD: {month.upper()}"
        month_cell.font = Font(bold=True, size=14, color="FF0000") 
        current_row += 2

        # 3. Inner Loop: Process each mapped sheet for this month
        for sheet_name, target_cell_str in sheet_mapping.items():
            src_col_name = col_mapping.get(sheet_name)
            if not src_col_name:
                continue
                
            # Get driver column index for summation
            df_cols = pd.read_excel(src_file, sheet_name=sheet_name, nrows=0).columns.tolist()
            if src_col_name not in df_cols:
                continue
            
            sum_col_idx = df_cols.index(src_col_name) + 1
            col_letter = get_column_letter(sum_col_idx)

            # --- Sheet Header (Blue) ---
            header_cell = recon_ws.cell(row=current_row, column=1)
            header_cell.value = f"Source: {sheet_name}"
            header_cell.font = Font(bold=True, size=12, color="0000FF") 
            current_row += 1
            
            source_ws = wb_source[sheet_name]
            start_data_row = current_row
            last_valid_data_row = start_data_row
            
            # --- Sequential Data Transfer ---
            # Grabs all columns, but stops rows based on the sum column
            for row_idx, row_cells in enumerate(source_ws.iter_rows(min_row=1, values_only=True), start=1):
                sum_val = row_cells[sum_col_idx - 1]
                
                # Check for end of sequential data (skipping the header row)
                if row_idx > 1 and sum_val is None:
                    break
                    
                # Write row data to Master Log
                for c_idx, value in enumerate(row_cells, start=1):
                    recon_ws.cell(row=current_row, column=c_idx).value = value
                
                last_valid_data_row = current_row
                current_row += 1

            # --- Add the Total Row (Bold) ---
            sum_row = current_row
            sum_cell_ref = f"{col_letter}{sum_row}"
            
            if sum_col_idx > 1:
                recon_ws.cell(row=sum_row, column=sum_col_idx - 1).value = "TOTAL:"
                recon_ws.cell(row=sum_row, column=sum_col_idx - 1).font = Font(bold=True)
            
            recon_ws.cell(row=sum_row, column=sum_col_idx).value = (
                f"=SUM({col_letter}{start_data_row + 1}:{col_letter}{last_valid_data_row})"
            )
            recon_ws.cell(row=sum_row, column=sum_col_idx).font = Font(bold=True)
            
            current_row = sum_row + 2 
            
            # --- 4. Map back to the Yearly Schema ---
            try:
                sch_sheet_name, sch_cell = target_cell_str.split("!") if "!" in target_cell_str else ("", target_cell_str)
                target_ws = wb_schema[sch_sheet_name] if sch_sheet_name in wb_schema.sheetnames else wb_schema.active
                
                c1, r1, c2, r2 = range_boundaries(sch_cell)
                target_ws.cell(row=r1, column=c1).value = f"='{recon_name}'!{sum_cell_ref}"
                target_ws.cell(row=r1, column=c1).hyperlink = f"#'{recon_name}'!{sum_cell_ref}"
                target_ws.cell(row=r1, column=c1).style = "Hyperlink"
            except:
                pass # Safeguard against malformed target cell strings

    # 5. Finalize
    output = io.BytesIO()
    wb_schema.save(output)
    return output.getvalue()
