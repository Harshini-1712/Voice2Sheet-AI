"""Power BI Desktop can import the exported CSV; live cloud refresh is not configured."""
import csv
import io
from structured_data import COLUMNS

def csv_bytes(excel):
    out = io.StringIO()
    writer = csv.writer(out)
    if 'Voice2Sheet Records' in excel.workbook:
        writer.writerows(excel.workbook['Voice2Sheet Records'].values)
    else:
        writer.writerow(COLUMNS)
    return out.getvalue().encode('utf-8-sig')
