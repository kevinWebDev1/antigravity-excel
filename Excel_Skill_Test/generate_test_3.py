import openpyxl
import random
from datetime import datetime, timedelta

wb = openpyxl.Workbook()
ws_trans = wb.active
ws_trans.title = "Raw_Transactions"

# Employee Data
employees = [
    ("EMP001", "John Snow", "North"),
    ("EMP002", "Daenerys T", "East"),
    ("EMP003", "Arya S", "North"),
    ("EMP004", "Tyrion L", "West"),
    ("EMP005", "Cersei L", "South")
]

# Sheet: Employee_Roster
ws_emp = wb.create_sheet(title="Employee_Roster")
ws_emp.append(["Sales_Rep_ID", "Full_Name", "Region"])
for emp in employees:
    ws_emp.append(emp)

# Sheet: Tax_Rates
ws_tax = wb.create_sheet(title="Tax_Rates")
ws_tax.append(["Region", "Tax_Rate"])
ws_tax.append(["North", 0.08])
ws_tax.append(["South", 0.05])
ws_tax.append(["East", 0.07])
ws_tax.append(["West", 0.09])

# Sheet: Raw_Transactions
headers = ["Transaction_ID", "Date_Logged", "Sales_Rep_ID", "Gross_Sale_Amount", "Product_Category"]
ws_trans.append(headers)

categories = ["Software", "Hardware", "Consulting", "Support"]

start_date = datetime(2023, 1, 1)

# Generate 5000 rows
for i in range(1, 5001):
    trans_id = f"TRX-{10000 + i}"
    
    # Dates: Mix of good dates and weird string dates
    if random.random() < 0.1:
        # Weird string format (e.g., 2023_05_12)
        random_days = random.randint(0, 365)
        dt = start_date + timedelta(days=random_days)
        date_val = dt.strftime("%Y_%m_%d")
    else:
        # Standard excel date string or object
        random_days = random.randint(0, 365)
        dt = start_date + timedelta(days=random_days)
        date_val = dt.strftime("%m/%d/%Y")

    # Rep ID: Add trailing spaces to some to force TRIM during lookup
    rep_id = random.choice(employees)[0]
    if random.random() < 0.15:
        rep_id = rep_id + "  "

    # Gross Sale: Introduce some text/errors
    if random.random() < 0.05:
        sale_amt = "TBD" # Text error
    elif random.random() < 0.05:
        sale_amt = random.randint(-500, -10) # Negative anomaly
    else:
        sale_amt = round(random.uniform(100.0, 5000.0), 2)
        
    cat = random.choice(categories)
    
    row = [trans_id, date_val, rep_id, sale_amt, cat]
    ws_trans.append(row)

# Inject 50 duplicate rows randomly
for _ in range(50):
    row_idx = random.randint(2, 5000)
    row_data = [cell.value for cell in ws_trans[row_idx]]
    ws_trans.append(row_data)

wb.save("Excel_Advanced_Assessment.xlsx")
