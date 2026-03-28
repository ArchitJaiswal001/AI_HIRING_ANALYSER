#!/usr/bin/env python3
import openpyxl
from openpyxl.styles import Font, PatternFill

# Your 10 companies
COMPANIES = [
    "IPL Biologicals Limited",
    "PROHED",
    "Oxper",
    "Partnr",
    "Arata",
    "Eucloid Data Solutions",
    "Hindustan Wellness",
    "CareCone Australia",
    "Amantya Technologies",
    "LCI Group"
]

# Create workbook
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Companies"

# Add header
ws.append(["Company Name"])
header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
header_font = Font(bold=True, color="FFFFFF")
ws[1][0].fill = header_fill
ws[1][0].font = header_font

# Add companies
for company in COMPANIES:
    ws.append([company])

ws.column_dimensions['A'].width = 30

# Save file
wb.save("companies.xlsx")
print("✅ Created companies.xlsx with 10 companies")