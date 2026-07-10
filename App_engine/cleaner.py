import os
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def get_base_path():
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.dirname(os.path.abspath(sys.executable)))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

def interactive_math_adjustment(df, rev_col):
    """
    Asks the user if they want to modify the financial amounts for the dashboard calculation.
    Operates safely on a temporary variable space without modifying the clean source master data sheet.
    """
    print("\n" + "="*50)
    print("      MOIZ'S E-COMMERCE DASHBOARD REPORT PIPELINE")
    print("="*50)
    
    report_df = df.copy()
    
    clean_title = str(rev_col).replace('_', ' ').title()
    print(f"\nDetected Financial Target Column: '{clean_title}'")
    print("Would you like to apply any mathematical operations for the Executive Summary view?")
    print("[1] Yes (e.g., Currency conversions, Add flat tax, apply discount scaling factor)")
    print("[2] No (Generate exactly as the source data indicates)")
    
    choice = input("Your choice (1 or 2): ").strip()
    
    if choice == '1':
        print("\nSelect Math Operation to apply to the financial column:")
        print("[1] Multiply (*) by a modifier factor (e.g., multiply by 1.15 to add a 15% VAT or markup)")
        print("[2] Add (+) a fixed monetary surcharge amount")
        print("[3] Subtract (-) a flat operational deduction value")
        print("[4] Divide (/) by an adjustment value (e.g. currency base conversion rate)")
        op = input("Choose operation (1-4): ").strip()
        
        try:
            factor = float(input("Enter the numerical value/factor: ").strip())
            if op == '1':
                report_df[rev_col] = report_df[rev_col] * factor
                print(f"✔️ Applied: Multiplied revenue values by {factor}")
            elif op == '2':
                report_df[rev_col] = report_df[rev_col] + factor
                print(f"✔️ Applied: Added flat amount of {factor} to revenue values")
            elif op == '3':
                report_df[rev_col] = report_df[rev_col] - factor
                print(f"✔️ Applied: Subtracted flat amount of {factor} from revenue values")
            elif op == '4' and factor != 0:
                report_df[rev_col] = report_df[rev_col] / factor
                print(f"✔️ Applied: Divided revenue values by {factor}")
        except ValueError:
            print("❌ Invalid numeric entry. Proceeding with unscaled baseline revenue figures.")
            
    return report_df

def clean_and_build_sales_report():
    base_dir = get_base_path()
    input_file = os.path.join(base_dir, "raw_data.csv")
    output_file = os.path.join(base_dir, "Automated_Ecom_Sales_Report_Replica.xlsx")
    
    if not os.path.exists(input_file):
        print("--------------------------------------------------")
        print("ERROR: 'raw_data.csv' file not found!")
        print("Please place your raw sales CSV file as 'raw_data.csv' in this folder.")
        print("--------------------------------------------------")
        os.system("pause")
        return

    print("Cleaning source transaction matrix data...")
    
    # ----------------------------------------------------
    # DATA PIPELINE PROTOCOLS & CLEANING
    # ----------------------------------------------------
    df = pd.read_csv(input_file)
    df.drop_duplicates(inplace=True)
    df.dropna(how='all', inplace=True)
    df.columns = df.columns.str.strip().str.replace(' ', '_').str.lower()

    # ----------------------------------------------------
    # SMART COLUMN RESOLVER (FAILSAFE ENGINE)
    # ----------------------------------------------------
    # 1. Revenue/Financial Column Lookup
    rev_matches = [c for c in df.columns if any(x in c for x in ['amount', 'paid', 'revenue', 'price', 'total', 'sales', 'value', 'cost'])]
    if rev_matches:
        rev_col = rev_matches[0]
    else:
        num_cols = df.select_dtypes(include=['number']).columns.tolist()
        rev_col = num_cols[0] if num_cols else df.columns[-1]

    # 2. Delivery/Status Column Lookup
    del_matches = [c for c in df.columns if any(x in c for x in ['delivery', 'status', 'ship', 'state', 'track'])]
    if del_matches:
        del_col = del_matches[0]
    else:
        obj_cols = df.select_dtypes(include=['object', 'string']).columns.tolist()
        del_col = obj_cols[0] if obj_cols else df.columns[0]

    # 3. Product/Category Column Lookup
    cat_matches = [c for c in df.columns if any(x in c for x in ['category', 'product', 'item', 'type', 'name', 'sku'])]
    if cat_matches:
        cat_col = cat_matches[0]
    else:
        obj_cols = [c for c in df.select_dtypes(include=['object', 'string']).columns if c != del_col]
        cat_col = obj_cols[0] if obj_cols else df.columns[0]

    # 4. Return Status Column Lookup
    ret_matches = [c for c in df.columns if any(x in c for x in ['return', 'refund', 'reject'])]
    if ret_matches:
        ret_col = ret_matches[0]
    else:
        df['return_status_dummy'] = 'No'
        ret_col = 'return_status_dummy'

    # Ensure financial indicators are processed purely as floating numerical dtypes
    df[rev_col] = df[rev_col].astype(str).str.replace('$', '', regex=False).str.replace(',', '', regex=False).str.strip()
    
    # FIX: Run numeric conversion step-by-step to prevent string reduction errors
    converted_numeric = pd.to_numeric(df[rev_col], errors='coerce')
    calculated_median = converted_numeric.median()
    if pd.isna(calculated_median):
        calculated_median = 0.0  # Fallback if column is entirely empty or text
    df[rev_col] = converted_numeric.fillna(calculated_median)

    # String standards tracking
    for col in df.select_dtypes(include=['object', 'string']).columns:
        df[col] = df[col].fillna("Unknown").astype(str).str.strip()

    # Get isolated modified data frame for report processing steps
    report_df = interactive_math_adjustment(df, rev_col)

    # ----------------------------------------------------
    # WORKBOOK REPLICA INITIALIZATION & LAYOUT GENERATION
    # ----------------------------------------------------
    wb = openpyxl.Workbook()
    
    # Corporate Palette Design Constants
    NAVY_BLUE = "1F4E79"
    SOFT_BLUE = "D9E1F2"
    LIGHT_GRAY = "F2F2F2"
    WHITE = "FFFFFF"
    
    title_font = Font(name="Calibri", size=16, bold=True, color=NAVY_BLUE)
    subtitle_font = Font(name="Calibri", size=11, italic=True, color="595959")
    section_font = Font(name="Calibri", size=13, bold=True, color=NAVY_BLUE)
    header_font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    bold_body = Font(name="Calibri", size=11, bold=True)
    regular_body = Font(name="Calibri", size=11)
    
    header_fill = PatternFill(start_color=NAVY_BLUE, end_color=NAVY_BLUE, fill_type="solid")
    kpi_fill = PatternFill(start_color=SOFT_BLUE, end_color=SOFT_BLUE, fill_type="solid")
    total_fill = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type="solid")
    
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    # ====================================================
    # SHEET 1: RECONSTRUCTED EXECUTIVE SUMMARY
    # ====================================================
    ws_report = wb.active
    ws_report.title = "Executive Summary"
    ws_report.views.sheetView[0].showGridLines = True
    
    # 1. Title Banner Layer
    ws_report["B2"] = "E-Commerce Automated Operational Report"
    ws_report["B2"].font = title_font
    ws_report["B3"] = "Data Pipeline Engine: Python / Pandas v2.4"
    ws_report["B3"].font = subtitle_font
    
    # 2. Key Metrics Grid Section
    ws_report["B5"] = "Key Metrics Summary"
    ws_report["B5"].font = section_font
    
    ws_report["B6"] = "Total Gross Revenue"
    ws_report["D6"] = "Total Dispatched Orders"
    ws_report["F6"] = "Total Processing Items"
    
    for header_cell in ["B6", "D6", "F6"]:
        ws_report[header_cell].font = header_font
        ws_report[header_cell].fill = header_fill
        ws_report[header_cell].alignment = Alignment(horizontal="center", vertical="center")
    
    # Calculate executive aggregates dynamically from target operational parameters
    t_rev = report_df[rev_col].sum()
    t_disp = report_df[report_df[del_col].str.lower().str.contains('delivered', na=False)].shape[0]
    t_proc = report_df[report_df[del_col].str.lower().str.contains('transit', na=False)].shape[0]
    
    ws_report["B7"] = t_rev
    ws_report["B7"].number_format = '$#,##0.00'
    ws_report["D7"] = t_disp
    ws_report["D7"].number_format = '#,##0'
    ws_report["F7"] = t_proc
    ws_report["F7"].number_format = '#,##0'
    
    for val_cell in ["B7", "D7", "F7"]:
        ws_report[val_cell].font = bold_body
        ws_report[val_cell].fill = kpi_fill
        ws_report[val_cell].alignment = Alignment(horizontal="center", vertical="center")
        ws_report[val_cell].border = thin_border
        
    # 3. Product Performance Data Grid Segment
    ws_report["B10"] = "Product Breakdown & Operational Performance"
    ws_report["B10"].font = section_font
    
    report_tbl_headers = ["Product Category", "Units Sold", "Total Revenue Generated", "Return Count"]
    for idx, h in enumerate(report_tbl_headers, 2):
        cell = ws_report.cell(row=11, column=idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        
    # Build summary metrics tables via advanced dynamic grouping operations
    prod_summary = report_df.groupby(cat_col).agg(
        Units_Sold=(report_df.columns[0], 'count'),
        Total_Revenue=(rev_col, 'sum'),
        Return_Count=(ret_col, lambda x: x.str.lower().str.strip().eq('yes').sum())
    ).reset_index()
    
    current_row = 12
    for _, row in prod_summary.iterrows():
        c1 = ws_report.cell(row=current_row, column=2, value=str(row[cat_col]).title())
        c2 = ws_report.cell(row=current_row, column=3, value=row['Units_Sold'])
        c3 = ws_report.cell(row=current_row, column=4, value=row['Total_Revenue'])
        c4 = ws_report.cell(row=current_row, column=5, value=row['Return_Count'])
        
        c1.font = regular_body
        c2.font = regular_body
        c3.font = regular_body
        c4.font = regular_body
        
        c2.number_format = '#,##0'
        c3.number_format = '$#,##0.00'
        c4.number_format = '#,##0'
        
        for cell in [c1, c2, c3, c4]:
            cell.border = thin_border
        current_row += 1
        
    # Append localized dashboard overall sum totals representation block
    t1 = ws_report.cell(row=current_row, column=2, value="Total Summary")
    t2 = ws_report.cell(row=current_row, column=3, value=prod_summary['Units_Sold'].sum())
    t3 = ws_report.cell(row=current_row, column=4, value=prod_summary['Total_Revenue'].sum())
    t4 = ws_report.cell(row=current_row, column=5, value=prod_summary['Return_Count'].sum())
    
    for cell in [t1, t2, t3, t4]:
        cell.font = bold_body
        cell.fill = total_fill
        cell.border = thin_border
    t2.number_format = '#,##0'
    t3.number_format = '$#,##0.00'
    t4.number_format = '#,##0'

    # ====================================================
    # SHEET 2: CLEANED UNTOUCHED TRANSACTIONAL SOURCE DATA
    # ====================================================
    ws_data = wb.create_sheet(title="Cleaned Sales Data")
    ws_data.views.sheetView[0].showGridLines = True
    
    display_headers = [col.replace('_', ' ').title() for col in df.columns]
    for col_idx, col_name in enumerate(display_headers, 1):
        cell = ws_data.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        
    for r_idx, row_vals in enumerate(df.values, 2):
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws_data.cell(row=r_idx, column=c_idx, value=val)
            cell.font = regular_body
            cell.border = thin_border
            
            raw_col = df.columns[c_idx - 1]
            if raw_col == rev_col:
                try:
                    cell.value = float(val)
                except:
                    pass
                cell.number_format = '$#,##0.00'

    # Auto-optimize width geometries across sheets dynamically 
    for ws in [ws_report, ws_data]:
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 4, 15)

    wb.save(output_file)
    print(f"\n✨ Generation Successful! Replicated spreadsheet file created at: {output_file}")
    print("------------------------- Created BY Moiz -------------------------")
    os.system("pause")

if __name__ == "__main__":
    clean_and_build_sales_report()