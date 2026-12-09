import openpyxl

workbook = openpyxl.Workbook()
sheet = workbook.active

sheet.title = "Incoming Orders"

sheet["A1"] = "Order ID"
sheet["B1"] = "Item"
sheet["C1"] = "Department"
sheet["D1"] = "Quantity"
sheet["E1"] = "Unit Cost"


orders = [
    (2001, "Paper", "Office A", 15, 25.00),
    (2001, "Pens", "Office A", 30, 2.50),
    (2001, "Paper", "Office A", 10, 25.00),
    (2002, "Toner", "Office B", 5, 85.00)
]


for order in orders:
    sheet.append(order)
    
    
workbook.save("incoming_orders.xlsx")


print("Sample order spreadsheet created!")