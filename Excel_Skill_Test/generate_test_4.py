import openpyxl
import random
from datetime import datetime, timedelta

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Sales_Pipeline"

headers = ["Date", "Rep_Name", "Department", "Sale_Amount", "Status"]
ws.append(headers)

reps = ["Alice", "Bob", "Charlie", "Diana", "Evan"]
departments = ["Enterprise", "SMB", "Mid-Market"]
statuses = ["Won", "Lost", "Pending"]

start_date = datetime(2026, 1, 1)

for i in range(100):
    dt = start_date + timedelta(days=random.randint(0, 180))
    rep = random.choice(reps)
    dept = random.choice(departments)
    amt = round(random.uniform(500, 5000), 2)
    status = random.choice(statuses)
    
    # Weight it so more are Won
    if random.random() < 0.5:
        status = "Won"
        
    ws.append([dt.strftime("%m/%d/%Y"), rep, dept, amt, status])

wb.save("Excel_Expert_Assessment.xlsx")
