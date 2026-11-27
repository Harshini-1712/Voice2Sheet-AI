"""Append validated records to a dedicated worksheet without touching other sheets."""
from datetime import datetime, timezone
from openpyxl.styles import Font

COLUMNS = ['Recorded At (UTC)', 'Name', 'Item', 'Quantity', 'Unit Price', 'Date', 'Identifier', 'Notes']

def append_record(excel, record):
    sheet = excel.workbook['Voice2Sheet Records'] if 'Voice2Sheet Records' in excel.workbook else excel.workbook.create_sheet('Voice2Sheet Records')
    if sheet.max_row == 1 and sheet['A1'].value is None:
        sheet.append(COLUMNS)
        for cell in sheet[1]: cell.font = Font(bold=True)
        sheet.freeze_panes = 'A2'
    sheet.append([datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S'),record['name'],record['item'],record['quantity'],record['unit_price'],record['date'],record['identifier'],record['notes']])
    row = sheet.max_row
    return row
