#!/usr/bin/env python3
"""
Convert example-results.json to Excel workbook format
Based on the EXCEL_TEMPLATE_GUIDE.md structure
"""

import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

def create_workbook_from_json(json_file, output_file):
    """Convert JSON to Excel workbook"""
    
    # Load JSON data
    with open(json_file, 'r') as f:
        data = json.load(f)
    
    wb = Workbook()
    
    # Remove default sheet
    if 'Sheet' in wb.sheetnames:
        wb.remove(wb['Sheet'])
    
    # Create Event Info sheet
    create_event_info_sheet(wb, data['event'])

    # Create single Results sheet with all divisions
    create_results_sheet(wb, data['event']['divisions'])

    # Save workbook
    wb.save(output_file)
    print(f"✅ Created {output_file} from {json_file}")

def create_event_info_sheet(wb, event_data):
    """Create Event Info sheet with event details and staff list"""
    ws = wb.create_sheet("Event Info", 0)
    
    # Event Information (vertical key-value pairs)
    event_info = [
        ["Event Name", event_data['eventName']],
        ["Event Start Date", event_data['eventStartDate']],
        ["Event End Date", event_data['eventEndDate']],
        ["Event Location", event_data['eventLocation']],
        ["Score Capture Type", event_data['scoreCaptureType']]
    ]
    
    for i, (label, value) in enumerate(event_info, start=1):
        ws.cell(row=i, column=1, value=label).font = Font(bold=True)
        ws.cell(row=i, column=2, value=value)
    
    # Staff List (starting row 7)
    headers = ["Staff ID", "Staff Type", "Staff Name", "Staff Email", "Staff Phone"]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=7, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    
    # Staff data
    for i, staff in enumerate(event_data['staff'], start=8):
        ws.cell(row=i, column=1, value=staff.get('id', ''))
        ws.cell(row=i, column=2, value=staff['type'])
        ws.cell(row=i, column=3, value=staff['name'])
        ws.cell(row=i, column=4, value=staff.get('email', ''))
        ws.cell(row=i, column=5, value=staff.get('phone', ''))
    
    # Adjust column widths
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 30
    ws.column_dimensions['E'].width = 15

def create_results_sheet(wb, divisions_data):
    """Create a single Results sheet with all divisions"""
    ws = wb.create_sheet("Results")

    # Determine max number of judges from all competitors across all divisions
    max_judges = 0
    for division_data in divisions_data:
        for round_data in division_data['rounds']:
            for competitor in round_data['competitors']:
                max_judges = max(max_judges, len(competitor['judges']))

    # Create headers
    headers = [
        "Division Type",
        "Round Type",
        "Participant1 ID", "Participant1 Type", "Participant1 Name",
        "Participant2 ID", "Participant2 Type", "Participant2 Name",
        "Callback"
    ]

    # Add judge columns
    for j in range(1, max_judges + 1):
        headers.extend([
            f"Judge{j} ID", f"Judge{j} Name", f"Judge{j} Score", f"Judge{j} Violation"
        ])

    # Write headers
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    # Write data for all divisions
    current_row = 2
    for division_data in divisions_data:
        division_type = division_data['type']

        for round_data in division_data['rounds']:
            round_type = round_data['type']

            for competitor in round_data['competitors']:
                participants = competitor['participants']

                # Division Type
                ws.cell(row=current_row, column=1, value=division_type)

                # Round Type
                ws.cell(row=current_row, column=2, value=round_type)

                # Participant 1 (always present)
                p1 = participants[0]
                ws.cell(row=current_row, column=3, value=p1.get('id', ''))
                ws.cell(row=current_row, column=4, value=p1['type'])
                ws.cell(row=current_row, column=5, value=p1['name'])

                # Participant 2 (for Finals)
                if len(participants) > 1:
                    p2 = participants[1]
                    ws.cell(row=current_row, column=6, value=p2.get('id', ''))
                    ws.cell(row=current_row, column=7, value=p2['type'])
                    ws.cell(row=current_row, column=8, value=p2['name'])
                else:
                    ws.cell(row=current_row, column=6, value='')
                    ws.cell(row=current_row, column=7, value='')
                    ws.cell(row=current_row, column=8, value='')

                # Callback
                ws.cell(row=current_row, column=9, value=competitor.get('callback', ''))

                # Judges
                col_offset = 10
                for judge in competitor['judges']:
                    ws.cell(row=current_row, column=col_offset, value=judge.get('id', ''))
                    ws.cell(row=current_row, column=col_offset + 1, value=judge['name'])
                    ws.cell(row=current_row, column=col_offset + 2, value=judge['score'])
                    ws.cell(row=current_row, column=col_offset + 3, value=judge.get('violation', ''))
                    col_offset += 4

                current_row += 1

    # Adjust column widths
    from openpyxl.utils import get_column_letter
    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 15

if __name__ == '__main__':
    create_workbook_from_json('example-results.json', 'example-results.xlsx')

