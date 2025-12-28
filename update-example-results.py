#!/usr/bin/env python3
"""
Update example-results.xlsx to use single Results sheet with Division Type column
"""

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

def update_workbook():
    """Update existing workbook to new format"""
    
    # Load existing workbook
    wb = load_workbook('example-results.xlsx')
    
    print(f"Current sheets: {wb.sheetnames}")
    
    # Get the Novice sheet
    if 'Novice' not in wb.sheetnames:
        print("Error: 'Novice' sheet not found!")
        return
    
    ws = wb['Novice']
    
    # Insert new column A for Division Type
    ws.insert_cols(1)
    
    # Set header for Division Type
    header_cell = ws.cell(row=1, column=1, value="Division Type")
    header_cell.font = Font(bold=True, color="FFFFFF")
    header_cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_cell.alignment = Alignment(horizontal="center")
    
    # Populate Division Type for all data rows
    max_row = ws.max_row
    print(f"Updating {max_row - 1} data rows with Division Type 'Novice'")
    
    for row in range(2, max_row + 1):
        ws.cell(row=row, column=1, value="Novice")
    
    # Adjust column width for Division Type
    ws.column_dimensions['A'].width = 15
    
    # Rename sheet from "Novice" to "Results"
    ws.title = "Results"
    
    print(f"Renamed sheet 'Novice' to 'Results'")
    print(f"Updated sheets: {wb.sheetnames}")
    
    # Verify headers
    headers = [cell.value for cell in ws[1]][:10]
    print(f"New headers: {headers}")
    
    # Verify first data row
    first_row = [cell.value for cell in ws[2]][:10]
    print(f"First data row: {first_row}")
    
    # Save workbook
    wb.save('example-results.xlsx')
    print("✅ Successfully updated example-results.xlsx")

if __name__ == "__main__":
    update_workbook()

