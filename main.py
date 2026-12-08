# 1. Import libraries
import openpyxl
from typing import Union, Tuple 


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

orders: list[Order] = [
    (1001, "Paper", "Office A", 25, 25.00),
    (1002, "Toner", "Office B", 8, 85.00),
]

OrderQuantity = Union[int, str]
Order = Tuple[int, str, str, OrderQuantity, float]


# 3. Process orders

for order in orders:
    try:
        quantity = int(order[3])
    except ValueError:
        print(f"Invalid quantity for order: {order[0]}")
        continue
    
    clean_order = [
        order[0],
        order[1],
        order[2],
        quantity,
        order[4]
    ]
        
    if quantity < 0:
        print(f"Invalid quantity for order: {order[0]}")
        continue
    
    if order[4] < 0:
        print(f"Invalid unit cost for order: {order[0]}")
        continue
    
    if order[0] not in seen_orders:
        sheet.append(clean_order)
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