import openpyxl

wb = openpyxl.Workbook()
ws1 = wb.active
ws1.title = "Sales_Data"

ws1.append(["Order_ID", "Product_Code", "Units_Sold", "Region"])
ws1.append(["ORD1001", "PRD-A", 15, "North"])
ws1.append(["ORD1002", "PRD-B", -5, "South"])
ws1.append(["ORD1003", "PRD-A", 20, "East"])
ws1.append(["ORD1004", "PRD-C", "ten", "West"])
ws1.append(["ORD1005", "PRD-B", 12, "North"])
ws1.append(["ORD1006", "PRD-A", 18, "South "]) 
ws1.append(["ORD1007", "PRD-C", 8, "East"])
ws1.append(["ORD1008", "PRD-B", 25, "West"])
ws1.append(["ORD1009", "PRD-A", 30, "North"])

ws2 = wb.create_sheet(title="Product_Catalog")
ws2.append(["Product_Code", "Price_Per_Unit", "Category"])
ws2.append(["PRD-A", 15.50, "Electronics"])
ws2.append(["PRD-B", 22.00, "Home Goods"])
ws2.append(["PRD-C", 8.75, "Office Supplies"])

wb.save("Excel_Intermediate_Assessment.xlsx")
