import { ExcelAutomation, getMaxCol, getMaxRow, unwrapCellValue } from './excelAutomation.js';

export const COLUMNS = ['Recorded At (UTC)', 'Name', 'Item', 'Quantity', 'Unit Price', 'Date', 'Identifier', 'Notes'];

export function appendRecord(excel: ExcelAutomation, record: Record<string, any>): number {
  let sheet = excel.workbook.worksheets.find((s) => s.name === 'Voice2Sheet Records');
  if (!sheet) {
    sheet = excel.workbook.addWorksheet('Voice2Sheet Records');
  }
  const a1 = unwrapCellValue(sheet.getCell('A1').value);
  if ((sheet.actualRowCount || 0) <= 1 && (a1 === null || a1 === undefined)) {
    sheet.addRow(COLUMNS);
    for (let c = 1; c <= COLUMNS.length; c++) {
      sheet.getCell(1, c).font = { bold: true };
    }
    sheet.views = [{ state: 'frozen', xSplit: 0, ySplit: 1 }];
  }

  const ts = new Date().toISOString().replace('T', ' ').slice(0, 19);
  sheet.addRow([
    ts,
    record.name ?? null,
    record.item ?? null,
    record.quantity ?? null,
    record.unit_price ?? null,
    record.date ?? null,
    record.identifier ?? null,
    record.notes ?? null,
  ]);
  return getMaxRow(sheet);
}

function csvEscape(v: any): string {
  if (v === null || v === undefined) return '';
  const s = String(v);
  if (/[",\r\n]/.test(s)) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
}

export function csvBytes(excel: ExcelAutomation): Buffer {
  const sheet = excel.workbook.worksheets.find((s) => s.name === 'Voice2Sheet Records');
  const lines: string[] = [];
  if (sheet) {
    const maxRow = getMaxRow(sheet);
    const maxCol = getMaxCol(sheet);
    for (let r = 1; r <= maxRow; r++) {
      const row: string[] = [];
      for (let c = 1; c <= maxCol; c++) {
        row.push(csvEscape(unwrapCellValue(sheet.getCell(r, c).value)));
      }
      lines.push(row.join(','));
    }
  } else {
    lines.push(COLUMNS.map(csvEscape).join(','));
  }
  return Buffer.from('\uFEFF' + lines.join('\r\n') + '\r\n', 'utf-8');
}
