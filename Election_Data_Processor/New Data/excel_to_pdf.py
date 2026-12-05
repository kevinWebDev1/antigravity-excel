import os
import win32com.client
import time

excel_path = os.path.abspath("D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Missing_Caste_Data_Booths.xlsx")
pdf_path = os.path.abspath("D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Missing_Caste_Data_Booths.pdf")

print(f"Converting {excel_path} to PDF...")
try:
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.EnableEvents = False
    
    time.sleep(1)
    
    wb = excel.Workbooks.Open(excel_path)
    ws = wb.Worksheets(1)
    
    # Fit to 1 page wide
    ws.PageSetup.Zoom = False
    ws.PageSetup.FitToPagesWide = 1
    ws.PageSetup.FitToPagesTall = False
    
    # 0 = xlTypePDF
    wb.ExportAsFixedFormat(0, pdf_path)
    
    wb.Close(False)
    excel.Quit()
    print(f"Successfully saved as {pdf_path}")
except Exception as e:
    print(f"Error during conversion: {e}")
    try:
        excel.Quit()
    except:
        pass
