"""
Excel Office Assistant

Reads incoming Excel workbooks, validates order data,
and generates inventory and manual review reports.
"""


#=======================================================
# 1. IMPORTS
#=======================================================

import openpyxl
from typing import Union, Tuple 


#=======================================================
# 2. DATA TYPES AND CONFIGURATION
#=======================================================

OrderQuantity = Union[int, str]
Order = Tuple[int, str, str, OrderQuantity, float]


#=======================================================
# 3. LOAD INPUT DATA
#=======================================================


def load_orders():
    workbook = openpyxl.load_workbook("data/incoming_orders.xlsx")
    sheet = workbook.active
    
    orders = []
    
    for row in sheet.iter_rows(min_row=2, values_only=True):
        orders.append(row)
        
    return orders


#=======================================================
# 4. VALIDATE AND PROCESS ORDERS
#=======================================================


def count_order_lines(orders):
    order_counts = {}
    
    for order in orders:
        order_key = (order[0], order[1])
    
        if order_key not in order_counts:
            order_counts[order_key] = 1
        else:
            order_counts[order_key] += 1
        
    return order_counts


def process_orders(orders, order_counts):
    approved_orders = []
    review_orders = []
    
    for order in orders:
        try:
            quantity = int(order[3])
        except (ValueError, TypeError):
            print(f"Invalid quantity for order: {order[0]}")
            review_orders.append((order, "Invalid quantity"))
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
            review_orders.append((order, "Invalid quantity"))
            continue
    
        if order[4] < 0:
            print(f"Invalid unit cost for order: {order[0]}")
            review_orders.append((order, "Invalid unit cost"))
            continue
    
        order_key = (order[0], order[1])
    
        if order_counts[order_key] > 1:
            print(f"Duplicate order line: {order_key}")
            review_orders.append((order, "Duplicate order line"))
            continue
    
        approved_orders.append(clean_order)
    
    
    return approved_orders, review_orders    
    

#=======================================================
# 5. CREATE AND POPULATE REPORTS
#=======================================================


def create_report():
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Inventory"
    
    review_sheet = workbook.create_sheet("Manual Review")
    
    sheet.append(["Order ID", "Item", "Department",
                  "Quantity", "Unit Cost", "Total Value"])
    
    review_sheet.append(["Order ID", "Item", "Department",
                         "Quantity", "Unit Cost", "Review Reason"])
    
    return workbook, sheet, review_sheet


def populate_report(sheet, review_sheet, approved_orders, review_orders):
    
    for order in approved_orders:
        sheet.append(order)
    
    for review in review_orders:
        review_sheet.append([
            review[0][0],
            review[0][1],
            review[0][2],
            review[0][3],
            review[0][4],
            review[1]
        ])   


#=======================================================
# 6. FORMAT AND SAVE REPORTS
#=======================================================


def format_report(sheet, review_sheet):
    
    for row in range(2, review_sheet.max_row + 1):
        review_sheet[f"E{row}"].number_format = "$#,##0.00"

    for row in range(2, sheet.max_row + 1):
        sheet[f"F{row}"] = f"=D{row}*E{row}"

    for row in range(2, sheet.max_row + 1):
        sheet[f"E{row}"].number_format = "$#,##0.00"
        sheet[f"F{row}"].number_format = "$#,##0.00"
        
        
def save_report(workbook):
    workbook.save("output/inventory.xlsx")
    print("Inventory spreadsheet saved successfully")


#=======================================================
# 7. MAIN PROGRAM
#=======================================================


orders = load_orders()

print(orders)

order_counts = count_order_lines(orders)

print(order_counts)

approved_orders, review_orders = process_orders(orders, order_counts)

workbook, sheet, review_sheet = create_report()

populate_report(sheet, review_sheet, approved_orders, review_orders)

format_report(sheet, review_sheet)

print("Inventory spreadsheet created!")

save_report(workbook)