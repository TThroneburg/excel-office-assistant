"""
Excel Office Assistant

Reads incoming Excel workbooks, validates order data,
and generates inventory and manual review reports.
"""


#=======================================================
# 1. IMPORTS
#=======================================================

import openpyxl
import math
from typing import Union, Tuple
from pathlib import Path
from zipfile import BadZipFile
from datetime import datetime

#=======================================================
# 2. DATA TYPES AND CONFIGURATION
#=======================================================

OrderQuantity = Union[int, str]
Order = Tuple[int, str, str, OrderQuantity, float]

BASE_DIR = Path(__file__).resolve().parent
INPUT_FILE = BASE_DIR / "data" / "incoming_orders.xlsx"
OUTPUT_DIR = BASE_DIR / "output"

EXPECTED_HEADERS = (
    "Order ID",
    "Item",
    "Department",
    "Quantity",
    "Unit Cost"
)

#=======================================================
# 3. LOAD INPUT DATA
#=======================================================


def load_orders() -> list[Order]:
    try:
        workbook = openpyxl.load_workbook(INPUT_FILE)
    except FileNotFoundError:
        print(f"Error: {INPUT_FILE.name} was not found.")
        return []
    except PermissionError:
        print("Error: Unable to access the input file.")
        return []
    except BadZipFile:
        print("Error: The input workbook is corrupted or invalid")
        return []
    
    sheet = workbook.active
    
    headers = next(sheet.values, ())
    
    if headers != EXPECTED_HEADERS:
        print("Error: Invalid column headers.")
        print(f"Expected: {EXPECTED_HEADERS}")
        print(f"Received: {headers}")
        workbook.close()
        return []
    
    orders = []
    
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if all(value is None for value in row):
            continue
        
        orders.append(row)
    
    workbook.close()
    
    return orders


#=======================================================
# 4. VALIDATE AND PROCESS ORDERS
#=======================================================


def count_order_lines(orders: list[Order]) -> dict[tuple[int,str], int]:
    order_counts = {}
    
    for order in orders:
        order_key = (order[0], order[1])
    
        if order_key not in order_counts:
            order_counts[order_key] = 1
        else:
            order_counts[order_key] += 1
        
    return order_counts


def process_orders(
    orders: list[Order],
    order_counts: dict[tuple[int,str], int]
) -> tuple[list[Order], list[tuple[Order, str]]]:    
    approved_orders = []
    review_orders = []
    
    for order in orders:
        if order[0] is None or str(order[0]).strip() == "":
            print("Missing Order ID")
            review_orders.append((order, "Missing Order ID"))
            continue
        if order[1] is None or str(order[1]).strip() == "":
            print("Missing Item name")
            review_orders.append((order, "Missing Item name"))
            continue
        if order[2] is None or str(order[2]).strip() == "":
            print("Missing Department name")
            review_orders.append((order, "Missing Department name"))
            continue
        try:
            quantity = float(order[3])
        except (ValueError, TypeError):
            print(f"Invalid quantity for order: {order[0]}")
            review_orders.append((order, "Invalid quantity"))
            continue
        
        if not quantity.is_integer():
            print(f"Invalid quantity for order: {order[0]}")
            review_orders.append((order, "Invalid quantity"))
            continue
        
        quantity = int(quantity)
    
        try:
            unit_cost = float(order[4])
        except (ValueError, TypeError):
            print(f"Invalid unit cost for order: {order[0]}")
            review_orders.append((order, "Invalid unit cost"))
            continue
        
        clean_order = (
            order[0],
            order[1],
            order[2],
            quantity,
            unit_cost
        )
        
        if quantity < 0:
            print(f"Invalid quantity for order: {order[0]}")
            review_orders.append((order, "Invalid quantity"))
            continue
    
        if unit_cost < 0 or not math.isfinite(unit_cost):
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


def create_report() -> tuple[
    openpyxl.Workbook,
    openpyxl.worksheet.worksheet.Worksheet,
    openpyxl.worksheet.worksheet.Worksheet
]:
    
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Inventory"
    
    review_sheet = workbook.create_sheet("Manual Review")
    
    sheet.append(["Order ID", "Item", "Department",
                  "Quantity", "Unit Cost", "Total Value"])
    
    review_sheet.append(["Order ID", "Item", "Department",
                         "Quantity", "Unit Cost", "Review Reason"])
    
    return workbook, sheet, review_sheet


def populate_report(
    sheet: openpyxl.worksheet.worksheet.Worksheet,
    review_sheet: openpyxl.worksheet.worksheet.Worksheet,
    approved_orders: list[Order],
    review_orders: list[tuple[Order, str]]) -> None:
    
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


def auto_fit_columns(
    sheet: openpyxl.worksheet.worksheet.Worksheet
) -> None:
    
    for column in sheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
    
        for cell in column:
            if cell.value is None:
                continue
           
            length = len(str(cell.value))
            
            if max_length < length:
                max_length = length
    
        sheet.column_dimensions[column_letter].width = max_length + 2

def format_report(
    sheet: openpyxl.worksheet.worksheet.Worksheet,
    review_sheet: openpyxl.worksheet.worksheet.Worksheet
)-> None:
    
    for row in range(2, review_sheet.max_row + 1):
        review_sheet[f"E{row}"].number_format = "$#,##0.00"

    for row in range(2, sheet.max_row + 1):
        sheet[f"F{row}"] = f"=D{row}*E{row}"

    for row in range(2, sheet.max_row + 1):
        sheet[f"E{row}"].number_format = "$#,##0.00"
        sheet[f"F{row}"].number_format = "$#,##0.00"
        
    auto_fit_columns(sheet)
    auto_fit_columns(review_sheet)
        
        

def save_report(workbook: openpyxl.Workbook) -> bool:
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S_%f")
    filename = f"inventory_{timestamp}.xlsx"
    output_file = OUTPUT_DIR / filename
    
    counter = 1
    
    try:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        
        while output_file.exists():
            filename = f"inventory_{timestamp}_{counter}.xlsx"
            output_file = OUTPUT_DIR / filename
            counter += 1
        
        workbook.save(output_file)
        
    except OSError:
        print("Spreadsheet did not save")
        return False
    
    print(f"Inventory spreadsheet saved successfully: {filename}")
    return True
    
    
#=======================================================
# 7. MAIN PROGRAM
#=======================================================


def display_summary(
    orders: list[Order],
    approved_orders: list[Order],
    review_orders: list[tuple[Order, str]]
) -> None:
    
    total_orders = len(orders)
    
    approved_count = len(approved_orders)
    
    review_count = len(review_orders)
    
    if total_orders > 0:
        approval_rate = (approved_count / total_orders) * 100
    else:
        approval_rate = 0
        
    total_value = 0
    
    for order in approved_orders:
        quantity = order[3]
        unit_cost = order[4]
        line_value = quantity * unit_cost
        total_value += line_value
    
    print(f"Total order lines: {total_orders}")
    print(f"Approved order lines: {approved_count}")
    print(f"Manual review: {review_count}")
    print(f"Approval rate: {approval_rate:.1f}%")
    print(f"Total value: ${total_value:,.2f}")
    

def main() -> None:
    orders = load_orders()
    
    if not orders:
        print("No orders to process.")
        return

    order_counts = count_order_lines(orders)

    approved_orders, review_orders = process_orders(orders, order_counts)

    workbook, sheet, review_sheet = create_report()

    populate_report(sheet, review_sheet, approved_orders, review_orders)

    format_report(sheet, review_sheet)

    saved = save_report(workbook)
    
    workbook.close()
    
    if not saved:
        print("Spreadsheet not saved")
        return
    
    print("Inventory spreadsheet created!")
    
    display_summary(orders, approved_orders, review_orders)
    
    
def main_menu() -> None:
    while True:
        print("===========================")
        print("EXCEL OFFICE ASSISTANT V1.0")
        print("===========================")
        print("1. Process incoming orders")
        print("2. Exit program")
    
        choice = input("Select an option: ")
    
        if choice == "1":
            main()
            input("\nPress Enter to return to the main menu...")
        
        elif choice == "2":
            print("Exiting Excel Office Assistant.")
            break
        else:
            print("Invalid selection. Please try again.")
            

    
    
if __name__ == "__main__":
    main_menu()
        