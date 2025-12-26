import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import xlrd
from xlrd import open_workbook
import os
import glob

def unmerge_and_fill(sheet):
    """Unmerge cells and fill with the merged cell's value"""
    merged_ranges = list(sheet.merged_cells.ranges)
    
    for merged_range in merged_ranges:
        # Get the value from the top-left cell
        min_col, min_row, max_col, max_row = merged_range.bounds
        top_left_cell_value = sheet.cell(row=min_row, column=min_col).value
        
        # Unmerge the cells
        sheet.unmerge_cells(str(merged_range))
        
        # Fill all cells in the range with the value
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                sheet.cell(row=row, column=col).value = top_left_cell_value

def read_excel_with_merged_cells(file_path, sheet_name='Detail'):
    """Read Excel file and handle merged cells"""
    file_ext = os.path.splitext(file_path)[1].lower()
    
    if file_ext == '.xls':
        # Handle old .xls format with xlrd
        try:
            workbook = open_workbook(file_path, formatting_info=True)
            
            # Find the sheet
            if sheet_name not in workbook.sheet_names():
                print(f"Sheet '{sheet_name}' not found in {os.path.basename(file_path)}")
                return None
            
            sheet = workbook.sheet_by_name(sheet_name)
            
            # Read all data into a list
            data = []
            for row_idx in range(sheet.nrows):
                row_data = []
                for col_idx in range(sheet.ncols):
                    cell = sheet.cell(row_idx, col_idx)
                    row_data.append(cell.value)
                data.append(row_data)
            
            # Handle merged cells for .xls
            for crange in sheet.merged_cells:
                rlo, rhi, clo, chi = crange
                # Get value from top-left cell
                value = sheet.cell(rlo, clo).value
                # Fill all cells in the merged range
                for row_idx in range(rlo, rhi):
                    for col_idx in range(clo, chi):
                        if row_idx < len(data) and col_idx < len(data[row_idx]):
                            data[row_idx][col_idx] = value
            
            df = pd.DataFrame(data)
            return df
            
        except Exception as e:
            print(f"Error reading .xls file: {str(e)}")
            return None
    
    else:
        # Handle .xlsx format with openpyxl
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            
            if sheet_name not in wb.sheetnames:
                print(f"Sheet '{sheet_name}' not found in {os.path.basename(file_path)}")
                return None
            
            ws = wb[sheet_name]
            
            # Unmerge cells and fill values
            unmerge_and_fill(ws)
            
            # Convert to pandas DataFrame
            data = []
            for row in ws.iter_rows(values_only=True):
                data.append(list(row))
            
            df = pd.DataFrame(data)
            wb.close()
            
            return df
        except Exception as e:
            print(f"Error reading .xlsx file: {str(e)}")
            return None

def find_header_in_row(row_values, headers):
    """Check if a row contains the specified headers and return column mapping"""
    row_str = [str(val).strip() if pd.notna(val) else '' for val in row_values]
    
    # Find which columns contain which headers
    header_positions = {}
    found_count = 0
    
    # Track duplicate headers (like 'Unit')
    header_occurrence = {}
    
    for header in headers:
        # Count how many times we've seen this header
        occurrence = header_occurrence.get(header, 0)
        
        # Find the nth occurrence of this header
        current_occurrence = 0
        for col_idx, cell_value in enumerate(row_str):
            if header.lower() in cell_value.lower():
                if current_occurrence == occurrence:
                    # Create unique key for duplicate headers
                    if occurrence > 0:
                        key = f"{header}_{occurrence + 1}"
                    else:
                        key = header
                    header_positions[key] = col_idx
                    found_count += 1
                    break
                current_occurrence += 1
        
        header_occurrence[header] = occurrence + 1
    
    # If we found at least 60% of the headers, consider it a match
    if found_count >= len(headers) * 0.6:
        return True, header_positions
    return False, {}

def extract_data_from_columns(row_values, header_positions, headers):
    """Extract data from the correct columns based on header positions"""
    data = []
    header_occurrence = {}
    
    for header in headers:
        occurrence = header_occurrence.get(header, 0)
        
        # Create the key (same logic as find_header_in_row)
        if occurrence > 0:
            key = f"{header}_{occurrence + 1}"
        else:
            key = header
        
        if key in header_positions:
            col_idx = header_positions[key]
            if col_idx < len(row_values):
                data.append(row_values[col_idx])
            else:
                data.append(None)
        else:
            data.append(None)
        
        header_occurrence[header] = occurrence + 1
    
    return data

def is_total_row(row_values):
    """Check if a row is a total row"""
    for val in row_values[:5]:  # Check first 5 columns
        if pd.notna(val):
            val_str = str(val).strip().lower()
            if 'total' in val_str or 'sum' in val_str or 'subtotal' in val_str:
                return True
    return False

def is_empty_row(row_values):
    """Check if entire row is empty"""
    return all(pd.isna(val) or str(val).strip() == '' for val in row_values)

def combine_excel_files(input_folder, output_file):
    """
    Combine Excel files with 'Detail' sheets
    """
    # Get all Excel files
    xls_files = glob.glob(os.path.join(input_folder, "*.xls"))
    xlsx_files = glob.glob(os.path.join(input_folder, "*.xlsx"))
    all_files = xls_files + xlsx_files
    
    if not all_files:
        print("No Excel files found in the specified folder.")
        return
    
    # First header columns
    header1 = ['PO Number', 'Item Qty', 'Pkg Count', 'Net Net', 'Net', 'Gross', 'Unit', 'Vol', 'Unit']
    
    # Second header columns
    header2 = ['Range', 'From', 'To', 'Serial From', 'Serial To', 'Pack Instruction Code', 
               'PO #', 'Main Line #', 'Line #', 'Buyer Item #', 'SKU #', 'Color', 'Size', 
               'Short Description', 'Vendor Last Revised CRD', 'Shipment Method', 'Label ID', 
               'Pool Code', 'TQ Agent Code', 'TQ Holder Code', 'Production Priority', 
               'Item Qty', 'Qty per Pkg/Inner Pack', 'Inner Pkg Count', 'Pkg Count', 'R', 
               'Pkg Code', 'Net Net', 'Net', 'Gross', 'Unit', 'L', 'W', 'H', 'Unit', 'Scan ID']
    
    # Collect data for both sections
    section1_data = []
    section2_data = []
    
    print(f"Processing {len(all_files)} files...")
    print("="*60)
    
    for file_path in all_files:
        try:
            print(f"\nProcessing: {os.path.basename(file_path)}")
            
            # Read the 'Detail' sheet with merged cell handling
            df = read_excel_with_merged_cells(file_path, 'Detail')
            
            if df is None:
                continue
            
            # Loop through rows to find header 1
            header1_found = False
            header1_row_idx = None
            header1_positions = {}
            
            for idx in range(len(df)):
                row_values = df.iloc[idx].values
                found, positions = find_header_in_row(row_values, header1)
                if found:
                    header1_found = True
                    header1_row_idx = idx
                    header1_positions = positions
                    print(f"  ✓ Found Header 1 at row {idx + 1}")
                    print(f"    Column mapping: {positions}")
                    break
            
            # If header 1 found, collect data until total row
            if header1_found:
                data_start = header1_row_idx + 1
                file_section1_data = []
                
                for idx in range(data_start, len(df)):
                    row_values = df.iloc[idx].values
                    
                    # Check if this is the total row - stop collecting
                    if is_total_row(row_values):
                        print(f"  ✓ Found Total row at row {idx + 1}, stopping data collection")
                        break
                    
                    # Check if row is empty - skip but continue
                    if is_empty_row(row_values):
                        continue
                    
                    # Extract data from correct columns
                    row_data = extract_data_from_columns(row_values, header1_positions, header1)
                    file_section1_data.append(row_data)
                
                print(f"  → Collected {len(file_section1_data)} rows for Section 1")
                section1_data.extend(file_section1_data)
            else:
                print(f"  ✗ Header 1 not found in this file")
            
            # Loop through rows to find header 2
            header2_found = False
            header2_row_idx = None
            header2_positions = {}
            
            for idx in range(len(df)):
                row_values = df.iloc[idx].values
                found, positions = find_header_in_row(row_values, header2)
                if found:
                    header2_found = True
                    header2_row_idx = idx
                    header2_positions = positions
                    print(f"  ✓ Found Header 2 at row {idx + 1}")
                    print(f"    Column mapping: {positions}")
                    break
            
            # If header 2 found, collect data until blank row
            if header2_found:
                data_start = header2_row_idx + 1
                file_section2_data = []
                
                for idx in range(data_start, len(df)):
                    row_values = df.iloc[idx].values
                    
                    # Check if entire row is blank - stop collecting
                    if is_empty_row(row_values):
                        print(f"  ✓ Found blank row at row {idx + 1}, stopping data collection")
                        break
                    
                    # Extract data from correct columns
                    row_data = extract_data_from_columns(row_values, header2_positions, header2)
                    file_section2_data.append(row_data)
                
                print(f"  → Collected {len(file_section2_data)} rows for Section 2")
                section2_data.extend(file_section2_data)
            else:
                print(f"  ✗ Header 2 not found in this file")
                
        except Exception as e:
            print(f"✗ Error processing {os.path.basename(file_path)}: {str(e)}")
            import traceback
            traceback.print_exc()
            continue
    
    print("\n" + "="*60)
    print("Creating combined output file...")
    print("="*60)
    
    # Create output workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Detail"
    
    # Define styles
    header_fill = PatternFill(start_color="595959", end_color="595959", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    border_style = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    
    # Write first header at row 1 (not row 7)
    current_row = 1
    for col_idx, header in enumerate(header1, start=1):
        cell = ws.cell(row=current_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border_style
    
    # Write section 1 data
    current_row += 1
    start_row_data = current_row
    
    if section1_data:
        print(f"\nWriting {len(section1_data)} rows for Section 1...")
        for row_data in section1_data:
            for col_idx, value in enumerate(row_data, start=1):
                cell = ws.cell(row=current_row, column=col_idx, value=value)
                cell.border = border_style
            current_row += 1
        
        # Add total row for section 1
        total_cell = ws.cell(row=current_row, column=1, value="Total")
        total_cell.font = header_font
        total_cell.fill = header_fill
        total_cell.border = border_style
        
        # Calculate totals for numeric columns, skip Unit columns
        for col_idx in range(2, len(header1) + 1):
            cell = ws.cell(row=current_row, column=col_idx)
            cell.border = border_style
            cell.fill = header_fill
            cell.font = header_font
            
            # Check if this is a Unit column (columns 7 and 9)
            if col_idx == 7 or col_idx == 9:
                # For Unit columns, copy the value from the last data row
                if current_row > start_row_data:
                    prev_value = ws.cell(row=current_row-1, column=col_idx).value
                    cell.value = prev_value
            else:
                # For other columns, use SUM formula
                try:
                    col_letter = openpyxl.utils.get_column_letter(col_idx)
                    formula = f"=SUM({col_letter}{start_row_data}:{col_letter}{current_row-1})"
                    cell.value = formula
                except:
                    pass
        
        current_row += 1
        print(f"✓ Total row added at row {current_row - 1}")
    else:
        print("\n⚠ Warning: No data found for Section 1")
    
    # Add 1 blank row (not 4)
    current_row += 1
    
    # Write second header
    header2_row = current_row
    for col_idx, header in enumerate(header2, start=1):
        cell = ws.cell(row=current_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = border_style
    
    # Write section 2 data
    current_row += 1
    if section2_data:
        print(f"\nWriting {len(section2_data)} rows for Section 2...")
        for row_data in section2_data:
            for col_idx, value in enumerate(row_data, start=1):
                cell = ws.cell(row=current_row, column=col_idx, value=value)
                cell.border = border_style
            current_row += 1
        print(f"✓ Section 2 data written (rows {header2_row + 1} to {current_row - 1})")
    else:
        print("\n⚠ Warning: No data found for Section 2")
    
    # Auto-adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Save the output file
    wb.save(output_file)
    
    print("\n" + "="*60)
    print(f"✓ Combined file created successfully: {output_file}")
    print(f"  Section 1 total rows: {len(section1_data)}")
    print(f"  Section 2 total rows: {len(section2_data)}")
    print("="*60)

if __name__ == "__main__":
    # Configuration
    input_folder = "."  # Current directory, change as needed
    output_file = "combined_output.xlsx"
    
    combine_excel_files(input_folder, output_file)