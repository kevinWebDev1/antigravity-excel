import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import random
from datetime import datetime, timedelta

wb = openpyxl.Workbook()

# Sheet 1: Instructions
ws_inst = wb.active
ws_inst.title = "Instructions"
instructions = [
    ["Welcome to the Full-Fledged Excel Assessment!"],
    [""],
    ["Your goal is to test your overall Excel knowledge by completing the tasks below. Please follow the instructions carefully."],
    [""],
    ["Task 1: Data Cleaning (Sales_Data sheet)"],
    ["- Remove any duplicate rows in the dataset."],
    ["- Create a new column 'Cleaned Customer Name' that removes any extra leading/trailing spaces from the 'Customer_Name' column and ensures proper capitalization (Title Case)."],
    ["- The 'Order_Date' column has inconsistent formats. Convert all string dates (e.g., YYYY_MM_DD) to a standard short date format (MM/DD/YYYY)."],
    ["- In the 'Sales_Amount' column, replace any text errors like 'TBD' or '#N/A' with 0. Change any negative numbers to positive numbers (assume they were entered incorrectly)."],
    [""],
    ["Task 2: Advanced Formulas (Sales_Data sheet)"],
    ["- Using VLOOKUP, XLOOKUP, or INDEX/MATCH, pull the 'Region' and 'Department' from the 'Lookup_Tables' sheet using the 'Employee_ID'."],
    ["- Calculate the 'Commission_Amount': If 'Department' is 'Sales', commission is 10% of 'Sales_Amount'. If 'Department' is 'Enterprise', commission is 12%. For all others, it is 5%. (Use IF or IFS function)."],
    [""],
    ["Task 3: Data Analysis & Dashboarding (Dashboard sheet)"],
    ["- Create a Pivot Table on the 'Dashboard' sheet summarizing Total Sales Amount and Total Commission by Region and Department."],
    ["- Add a Pivot Chart (e.g., Bar or Column chart) to visualize the Total Sales by Region."],
    ["- Insert a Slicer for 'Department' and connect it to your Pivot Table and Chart."],
    [""],
    ["Task 4: Formatting (Sales_Data sheet)"],
    ["- Apply Conditional Formatting to the 'Sales_Amount' column to highlight the top 10% of sales with a Green Fill and Dark Green Text."],
    ["- Format the 'Sales_Amount' and 'Commission_Amount' columns as Currency (USD)."]
]

for row in instructions:
    ws_inst.append(row)
    if row[0]:
        ws_inst.cell(row=ws_inst.max_row, column=1).font = Font(bold=True) if "Task" in row[0] or "Welcome" in row[0] else Font(bold=False)

# Formatting the Instructions sheet a bit
ws_inst.column_dimensions['A'].width = 120

# Sheet 2: Sales_Data
ws_sales = wb.create_sheet(title="Sales_Data")
headers = ["Transaction_ID", "Order_Date", "Employee_ID", "Customer_Name", "Sales_Amount"]
ws_sales.append(headers)
for cell in ws_sales[1]:
    cell.font = Font(bold=True)
    cell.fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

employees = ["EMP001", "EMP002", "EMP003", "EMP004", "EMP005", "EMP006", "EMP007"]
customers = ["  john doe ", "alice smith", "BOB  JONES", "charlie brown  ", "  diana prince", "EVE ADAMS", "frank  castle  "]

start_date = datetime(2025, 1, 1)

data_rows = []
for i in range(1, 2001):
    t_id = f"TXN-{10000 + i}"
    
    # Dates: Mix of good dates and string dates
    dt = start_date + timedelta(days=random.randint(0, 365))
    if random.random() < 0.15:
        date_val = dt.strftime("%Y_%m_%d")
    else:
        date_val = dt.date()
        
    emp_id = random.choice(employees)
    cust_name = random.choice(customers)
    
    # Sales_Amount
    if random.random() < 0.05:
        sales = "TBD"
    elif random.random() < 0.05:
        sales = "#N/A"
    elif random.random() < 0.1:
        sales = round(random.uniform(-1000.0, -10.0), 2)
    else:
        sales = round(random.uniform(100.0, 10000.0), 2)
        
    data_rows.append([t_id, date_val, emp_id, cust_name, sales])

# Add 20 duplicates randomly
for _ in range(20):
    if data_rows:
        data_rows.append(random.choice(data_rows))

# Shuffle and append
random.shuffle(data_rows)
for row in data_rows:
    ws_sales.append(row)

# Sheet 3: Lookup_Tables
ws_lookup = wb.create_sheet(title="Lookup_Tables")
lookup_headers = ["Employee_ID", "Full_Name", "Region", "Department", "Manager"]
ws_lookup.append(lookup_headers)
for cell in ws_lookup[1]:
    cell.font = Font(bold=True)
    cell.fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")

lookup_data = [
    ["EMP001", "Michael Scott", "North", "Sales", "David Wallace"],
    ["EMP002", "Jim Halpert", "East", "Sales", "Michael Scott"],
    ["EMP003", "Pam Beesly", "East", "Operations", "Michael Scott"],
    ["EMP004", "Dwight Schrute", "North", "Enterprise", "Michael Scott"],
    ["EMP005", "Stanley Hudson", "South", "Sales", "Michael Scott"],
    ["EMP006", "Angela Martin", "North", "Accounting", "Michael Scott"],
    ["EMP007", "Kelly Kapoor", "West", "Support", "Michael Scott"]
]
for row in lookup_data:
    ws_lookup.append(row)

# Sheet 4: Dashboard
ws_dash = wb.create_sheet(title="Dashboard")
ws_dash.append(["Build your Pivot Table, Charts, and Slicers on this sheet!"])
ws_dash.cell(row=1, column=1).font = Font(bold=True, size=14)

wb.save("Full_Fledged_Excel_Test.xlsx")
print("Successfully generated Full_Fledged_Excel_Test.xlsx")
