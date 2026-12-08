# 1. Import libraries
import openpyxl


#2. Lists and Data
workbook = openpyxl.Workbook()
sheet = workbook.active
seen_orders = []

sheet.title = "Inventory"

sheet["A1"] = "Order ID"
sheet["B1"] = "Item"
sheet["C1"] = "Department"
sheet["D1"] = "Quantity"
sheet["E1"] = "Unit Cost"
sheet["F1"] = "Total Value"

orders = [
    (1001, "Paper", "Office A", 25, 25.00),
    (1002, "Toner", "Office B", 8, 85.00),
    (1001, "Paper", "Office A", 25, 25.00)
]





# 3. Process orders

for order in orders:
    if order[0] not in seen_orders:
        sheet.append(order)
        seen_orders.append(order[0])
    else:
        print(f"Duplicate order detected: {order[0]}")

for row in range(2, sheet.max_row + 1):
    sheet [f"F{row}"] = f"=D{row}*E{row}"

for row in range(2, sheet.max_row + 1):
    sheet[f"E{row}"].number_format = "$#,##0.00"
    sheet[f"F{row}"].number_format = "$#,##0.00"







# 4. Display results
print("Inventory spreadsheet created!")






# 5. Save Output
workbook.save("inventory.xlsx")