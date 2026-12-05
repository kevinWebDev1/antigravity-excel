import openpyxl
import datetime

file_path = r'd:\Projects\Antigravity Excel\Excel_Skill_Test\Copy of Expense Tracker.xlsx'
try:
    wb = openpyxl.load_workbook(file_path)
    ws = wb['Form Responses']

    # Insert opening balance row
    ws.insert_rows(2)
    ws['A2'] = datetime.datetime(2026, 4, 2, 0, 0, 0)
    ws['B2'] = 'Income'
    ws['C2'] = datetime.datetime(2026, 4, 2, 0, 0, 0)
    ws['D2'] = 1372.79
    ws['E2'] = 'Opening Balance'
    ws['F2'] = 'Axis Bank Opening Balance'

    # Add Balance Header
    ws['G1'] = 'Balance'

    # Add formula to all rows
    max_row = ws.max_row
    for i in range(2, max_row + 1):
        ws[f'G{i}'] = f'=SUM(G{i-1}) + IF(B{i}="Income", D{i}, -D{i})'

    wb.save(file_path)
    print('Successfully updated the file!')
except Exception as e:
    print('Error:', e)
