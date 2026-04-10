"""
create_sample_excel.py
Run this once to generate a sample Excel file you can use with Excel Form Manager.
"""

from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                               GradientFill)
from openpyxl.utils import get_column_letter
import os


# ─── Helper ──────────────────────────────────────────────────────────────────

def _header_style(ws, row_num, num_cols, bg="1E3A5F", fg="FFFFFF"):
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.font      = Font(bold=True, color=fg, name="Calibri", size=11)
        cell.fill      = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                    wrap_text=True)
        cell.border    = border
    ws.row_dimensions[row_num].height = 28


def _data_style(ws, row_num, num_cols):
    thin = Side(style="thin", color="E2E8F0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    alt = row_num % 2 == 0
    bg = "EFF6FF" if alt else "FFFFFF"
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.fill      = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.border    = border
        cell.font      = Font(name="Calibri", size=10)
    ws.row_dimensions[row_num].height = 22


def _set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ─── Sheet 1 : Employee Master ───────────────────────────────────────────────

def _sheet_employees(wb):
    ws = wb.create_sheet("Employee Master")
    headers = ["Employee ID", "Full Name", "Date of Birth", "Gender",
               "Department", "Designation", "Date of Joining",
               "Phone", "Email", "City", "Status", "Remarks"]
    ws.append(headers)
    _header_style(ws, 1, len(headers))
    _set_col_widths(ws, [14, 22, 14, 10, 16, 20, 14, 14, 28, 14, 12, 28])

    rows = [
        ["EMP001", "Arun Kumar",       "15/06/1990", "Male",   "IT",      "Software Engineer",  "01/04/2020", "9876543210", "arun@example.com",   "Hyderabad", "Active",   ""],
        ["EMP002", "Priya Sharma",      "22/09/1988", "Female", "HR",      "HR Manager",         "15/07/2018", "9123456780", "priya@example.com",  "Bangalore", "Active",   "Team Lead"],
        ["EMP003", "Ravi Reddy",        "03/03/1995", "Male",   "Finance", "Accountant",         "10/01/2022", "9345678901", "ravi@example.com",   "Chennai",   "Active",   ""],
        ["EMP004", "Deepa Nair",        "18/11/1992", "Female", "IT",      "QA Engineer",        "05/08/2021", "9234567890", "deepa@example.com",  "Pune",      "Active",   ""],
        ["EMP005", "Suresh Babu",       "07/07/1985", "Male",   "Sales",   "Sales Manager",      "20/03/2015", "9456789012", "suresh@example.com", "Mumbai",    "Inactive", "On leave"],
    ]
    for i, row in enumerate(rows, 2):
        ws.append(row)
        _data_style(ws, i, len(headers))
    ws.freeze_panes = "A2"


# ─── Sheet 2 : Student Records ───────────────────────────────────────────────

def _sheet_students(wb):
    ws = wb.create_sheet("Student Records")
    headers = ["Student ID", "Student Name", "Date of Birth", "Gender",
               "Course", "Year / Semester", "Phone", "Email",
               "City", "Blood Group", "Status", "Address"]
    ws.append(headers)
    _header_style(ws, 1, len(headers), bg="1A4731")
    _set_col_widths(ws, [13, 22, 14, 10, 18, 16, 14, 28, 14, 12, 12, 32])

    rows = [
        ["STU001", "Kavya Reddy",    "12/05/2003", "Female", "B.Tech CSE",  "3rd Year",   "9876123456", "kavya@mail.com",  "Kadapa",     "B+", "Active",   "12-3-45 MG Road, Kadapa"],
        ["STU002", "Manoj Kumar",    "08/11/2002", "Male",   "MBA",         "2nd Year",   "9812345670", "manoj@mail.com",  "Hyderabad",  "O+", "Active",   "Flat 4B, HiTech City"],
        ["STU003", "Sonal Gupta",    "30/01/2004", "Female", "B.Com",       "1st Year",   "9801234567", "sonal@mail.com",  "Tirupati",   "A+", "Active",   ""],
        ["STU004", "Vignesh S",      "17/07/2001", "Male",   "M.Sc Maths",  "1st Year",   "9790123456", "vignesh@mail.com","Chennai",    "AB-","Active",   ""],
        ["STU005", "Anitha Devi",    "25/03/2003", "Female", "B.Tech ECE",  "2nd Year",   "9778901234", "anitha@mail.com", "Nellore",    "O-", "Inactive", "Left college"],
    ]
    for i, row in enumerate(rows, 2):
        ws.append(row)
        _data_style(ws, i, len(headers))
    ws.freeze_panes = "A2"


# ─── Sheet 3 : Product Inventory ─────────────────────────────────────────────

def _sheet_inventory(wb):
    ws = wb.create_sheet("Product Inventory")
    headers = ["Product Code", "Product Name", "Category", "Quantity",
               "Unit Price", "Supplier", "Last Updated Date", "Status", "Remarks"]
    ws.append(headers)
    _header_style(ws, 1, len(headers), bg="4A1942")
    _set_col_widths(ws, [15, 26, 16, 10, 12, 22, 18, 12, 28])

    rows = [
        ["PRD001", "Laptop Pro 15",      "Electronics",  25,  55000, "TechSupply Co",   "01/04/2025", "Active",   ""],
        ["PRD002", "Office Chair",       "Furniture",    40,  8500,  "FurnishPlus",     "15/03/2025", "Active",   "Ergonomic"],
        ["PRD003", "A4 Paper (500 Sht)", "Stationery",  200,  280,   "PaperWorld",      "10/04/2025", "Active",   ""],
        ["PRD004", "HP Printer 107A",    "Electronics",   8,  12500, "PrintMart",       "20/02/2025", "Low Stock","Reorder needed"],
        ["PRD005", "Whiteboard Marker",  "Stationery",  500,  35,    "OfficeKart",      "05/04/2025", "Active",   "Set of 4 colours"],
    ]
    for i, row in enumerate(rows, 2):
        ws.append(row)
        _data_style(ws, i, len(headers))
    ws.freeze_panes = "A2"


# ─── Sheet 4 : Customer Details ──────────────────────────────────────────────

def _sheet_customers(wb):
    ws = wb.create_sheet("Customer Details")
    headers = ["Customer ID", "Company Name", "Contact Person", "Phone",
               "Email", "City", "Type", "Date of Registration", "Status", "Notes"]
    ws.append(headers)
    _header_style(ws, 1, len(headers), bg="7C2D12")
    _set_col_widths(ws, [14, 26, 22, 14, 28, 14, 14, 20, 12, 32])

    rows = [
        ["CUS001", "ABC Enterprises",    "Ramesh Gupta",  "9911223344", "abc@biz.com",   "Delhi",     "Corporate", "05/01/2023", "Active",   ""],
        ["CUS002", "Star Retail Pvt Ltd","Meena Joshi",   "9922334455", "star@biz.com",  "Mumbai",    "Retail",    "20/06/2022", "Active",   "Bulk orders"],
        ["CUS003", "Sri Vari Traders",   "Venkat Rao",    "9933445566", "svt@biz.com",   "Kadapa",    "Wholesale", "14/09/2021", "Active",   "Long-term"],
        ["CUS004", "TechNova Solutions", "Amit Shah",     "9944556677", "tn@biz.com",    "Bangalore", "Corporate", "01/03/2024", "Active",   ""],
        ["CUS005", "GreenLeaf Org",      "Prabhakaran K", "9955667788", "gl@biz.com",    "Chennai",   "NGO",       "11/11/2020", "Inactive", "Account closed"],
    ]
    for i, row in enumerate(rows, 2):
        ws.append(row)
        _data_style(ws, i, len(headers))
    ws.freeze_panes = "A2"


# ─── MAIN ─────────────────────────────────────────────────────────────────────

def create_sample():
    wb = Workbook()
    # Remove default sheet
    del wb[wb.sheetnames[0]]

    _sheet_employees(wb)
    _sheet_students(wb)
    _sheet_inventory(wb)
    _sheet_customers(wb)

    out = "Sample_Master_Excel.xlsx"
    wb.save(out)
    print(f"✅  Sample Excel created: {out}")
    print("    Sheets: Employee Master | Student Records | Product Inventory | Customer Details")
    return out


if __name__ == "__main__":
    create_sample()
