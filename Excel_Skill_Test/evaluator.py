import openpyxl
import re

def evaluate_test():
    score = 100
    deductions = []

    try:
        wb = openpyxl.load_workbook('Full_Fledged_Excel_Test.xlsx')
        wb_data = openpyxl.load_workbook('Full_Fledged_Excel_Test.xlsx', data_only=True)
        ws_sales = wb['Sales_Data']
        ws_sales_data = wb_data['Sales_Data']
        ws_dash = wb['Dashboard']
    except Exception as e:
        return 0, [f"Could not load workbook: {e}"]

    # 1. Data Cleaning
    
    # Duplicates check
    if ws_sales.max_row > 2001:
        unique_cells = [c.value for c in ws_sales['H'][1:] if c.value is not None]
        if len(unique_cells) > 0 and len(unique_cells) <= 2001:
            deductions.append("Duplicates removed via Array Formula in another column instead of in-place (-5).")
            score -= 5
        else:
            deductions.append("Duplicates were not removed correctly (-10).")
            score -= 10
            
    # Cleaned Customer Name check (Column F)
    failed_name_clean = False
    for i in range(2, min(100, ws_sales.max_row + 1)):
        val = ws_sales_data.cell(row=i, column=6).value
        if val:
            if val != str(val).strip() or val != str(val).title():
                failed_name_clean = True
                break
    if failed_name_clean:
        deductions.append("Customer Names were not trimmed and title-cased correctly (-10).")
        score -= 10

    # Date formats
    failed_date = False
    for i in range(2, min(100, ws_sales.max_row + 1)):
        val = ws_sales_data.cell(row=i, column=2).value
        if isinstance(val, str):
            failed_date = True
            break
    if failed_date:
        deductions.append("String dates were not converted correctly (-5).")
        score -= 5
        
    # Sales_Amount (Negative to positive, text to 0)
    failed_sales_clean = False
    for i in range(2, min(100, ws_sales.max_row + 1)):
        val = ws_sales_data.cell(row=i, column=5).value
        if isinstance(val, (int, float)):
            if val < 0:
                failed_sales_clean = True
                break
        elif val in ["TBD", "#N/A"]:
            failed_sales_clean = True
            break
    if failed_sales_clean:
        deductions.append("Sales amounts not cleaned (Negatives/text remain) (-10).")
        score -= 10

    # 2. Advanced Formulas
    lookup_found = False
    if ws_sales.cell(row=2, column=13).value and ("LOOKUP" in str(ws_sales.cell(row=2, column=13).value).upper() or "INDEX" in str(ws_sales.cell(row=2, column=13).value).upper() or "FILTER" in str(ws_sales.cell(row=2, column=13).value).upper()):
        lookup_found = True
    
    if not lookup_found:
        deductions.append("Lookup formulas (VLOOKUP/XLOOKUP/INDEX) not found for Region/Department (-15).")
        score -= 15
        
    if_found = False
    comm_val = ws_sales.cell(row=2, column=15).value
    if comm_val and ("IF" in str(comm_val).upper() or "IFS" in str(comm_val).upper()):
        if_found = True
    if not if_found:
        deductions.append("Logical formula (IF/IFS) not used for Commission Amount (-15).")
        score -= 15

    # 3. Dashboard
    dash_vals = []
    for r in ws_dash.iter_rows(values_only=True):
        for c in r:
            if c:
                dash_vals.append(str(c))
    
    if len(dash_vals) < 5:
        deductions.append("Dashboard appears empty or missing Pivot Table (-20).")
        score -= 20

    # 4. Formatting
    cf_rules = ws_sales.conditional_formatting
    if len(cf_rules) == 0:
        deductions.append("Conditional formatting not found in Sales_Data (-10).")
        score -= 10
        
    print(f"Final Score: {score}")
    for d in deductions:
        print(f" - {d}")
        
    if score == 100:
        print("Perfect score!")

if __name__ == "__main__":
    evaluate_test()
