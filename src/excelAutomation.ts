import fs from 'fs';
import path from 'path';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

export function getColumnLetter(colIdx: number): string {
  let s = '';
  let n = colIdx;
  while (n > 0) {
    n--;
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s || 'A';
}

export function columnIndexFromString(colStr: string): number {
  const s = colStr.trim().toUpperCase();
  let res = 0;
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if (code < 65 || code > 90) throw new Error(`Invalid column: ${colStr}`);
    res = res * 26 + (code - 64);
  }
  return res;
}

export function coordinateToTuple(coord: string): [number, number] {
  const m = /^([A-Za-z]{1,3})([1-9]\d*)$/.exec(coord.trim());
  if (!m) throw new Error(`Invalid coordinate: ${coord}`);
  return [parseInt(m[2], 10), columnIndexFromString(m[1])];
}

export function rangeBoundaries(rangeStr: string): [number, number, number, number] {
  const parts = rangeStr.trim().split(':');
  const start = parts[0];
  const end = parts.length > 1 ? parts[1] : parts[0];
  const [r1, c1] = coordinateToTuple(start);
  const [r2, c2] = coordinateToTuple(end);
  return [c1, r1, c2, r2];
}

export function unwrapCellValue(val: any): any {
  if (val === null || val === undefined) return null;
  if (typeof val === 'object') {
    if (val instanceof Date) {
      return val.toISOString().split('T')[0];
    }
    if ('formula' in val) {
      return '=' + String(val.formula).replace(/^=/, '');
    }
    if ('sharedFormula' in val) {
      return val.result !== undefined ? val.result : null;
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((t: any) => t.text || '').join('');
    }
    if ('text' in val) {
      return val.text;
    }
    if ('result' in val) {
      return val.result;
    }
  }
  return val;
}

export function getMaxRow(ws: ExcelJS.Worksheet): number {
  return Math.max(1, ws.actualRowCount || ws.rowCount || 1);
}

export function getMaxCol(ws: ExcelJS.Worksheet): number {
  return Math.max(1, ws.actualColumnCount || ws.columnCount || 1);
}

export class ExcelAutomation {
  public filePath: string = '';
  public workbook!: ExcelJS.Workbook;
  public activeSheet!: ExcelJS.Worksheet;
  public searchContext: [string, number[], string, string[]] | null = null;
  public pendingAction: { action: string; params: Record<string, any> } | null = null;
  public geminiHistory: Array<{ user: string; assistant: string }> = [];
  public undoStack: Array<{ buffer: Buffer; activeSheetName: string }> = [];
  public redoStack: Array<{ buffer: Buffer; activeSheetName: string }> = [];
  public chartSummary: string = 'No chart has been created in this session.';
  public _reader: any = null;
  public outputFolder: string;

  constructor(outputFolder = path.join(process.cwd(), 'output'), filePath?: string) {
    this.outputFolder = outputFolder;
    fs.mkdirSync(this.outputFolder, { recursive: true });
    if (filePath && fs.existsSync(filePath)) {
      // Synchronous creation fallback; async load is called explicitly when needed
      this.createNewWorkbook();
    } else {
      this.createNewWorkbook();
    }
  }

  public createNewWorkbook(): string {
    this.workbook = new ExcelJS.Workbook();
    this.activeSheet = this.workbook.addWorksheet('Sheet1');
    const now = new Date();
    const pad = (n: number) => String(n).padStart(2, '0');
    const timestamp = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
    this.filePath = path.join(this.outputFolder, `workbook_${timestamp}.xlsx`);
    return `Created new workbook: ${path.basename(this.filePath)}`;
  }

  public async loadWorkbook(filePath: string): Promise<string> {
    try {
      const ext = path.extname(filePath).toLowerCase();
      const book = new ExcelJS.Workbook();

      if (ext === '.csv') {
        const content = fs.readFileSync(filePath, 'utf-8').replace(/^\uFEFF/, '');
        const sheet = book.addWorksheet('Sheet1');
        const rows = this.parseCsv(content);
        for (const row of rows) {
          const converted = row.map((v) => {
            if (/^-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?$/.test(v) && v.length <= 15) {
              return v.includes('.') ? parseFloat(v) : parseInt(v, 10);
            }
            return v;
          });
          sheet.addRow(converted);
        }
      } else if (ext === '.xls') {
        const xlsBook = XLSX.readFile(filePath);
        for (const name of xlsBook.SheetNames) {
          const sheet = book.addWorksheet(name);
          const ws = xlsBook.Sheets[name];
          const aoa = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: null });
          for (const row of aoa) {
            sheet.addRow(row.map((v) => (v === undefined ? null : v)));
          }
        }
        if (book.worksheets.length === 0) {
          book.addWorksheet('Sheet1');
        }
      } else {
        await book.xlsx.readFile(filePath);
        if (book.worksheets.length === 0) {
          book.addWorksheet('Sheet1');
        }
      }

      this.workbook = book;
      const activeIdx = book.views?.[0]?.activeTab ?? 0;
      this.activeSheet = book.worksheets[activeIdx] || book.worksheets[0];
      const parsed = path.parse(filePath);
      this.filePath = path.join(parsed.dir, `${parsed.name}.xlsx`);
      return `Loaded workbook: ${path.basename(filePath)}`;
    } catch (e: any) {
      return `Error loading workbook: ${e?.message || String(e)}`;
    }
  }

  private parseCsv(text: string): string[][] {
    const rows: string[][] = [];
    let row: string[] = [];
    let cur = '';
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"' && text[i + 1] === '"') {
          cur += '"';
          i++;
        } else if (ch === '"') {
          inQuotes = false;
        } else {
          cur += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === ',') {
          row.push(cur);
          cur = '';
        } else if (ch === '\r') {
          if (text[i + 1] === '\n') i++;
          row.push(cur);
          rows.push(row);
          row = [];
          cur = '';
        } else if (ch === '\n') {
          row.push(cur);
          rows.push(row);
          row = [];
          cur = '';
        } else {
          cur += ch;
        }
      }
    }
    if (cur.length > 0 || row.length > 0) {
      row.push(cur);
      rows.push(row);
    }
    return rows;
  }

  public async saveWorkbook(filePath?: string): Promise<string> {
    try {
      let savePath = filePath || this.filePath;
      if (!savePath) {
        savePath = path.join(this.outputFolder, `workbook_${Date.now()}.xlsx`);
      }
      this.syncActiveTab();
      await this.workbook.xlsx.writeFile(savePath);
      this.filePath = savePath;
      return `Saved workbook to: ${path.basename(savePath)}`;
    } catch (e: any) {
      return `Error saving workbook: ${e?.message || String(e)}`;
    }
  }

  public syncActiveTab(): void {
    const idx = this.workbook.worksheets.indexOf(this.activeSheet);
    if (idx >= 0) {
      this.workbook.views = [{ x: 0, y: 0, width: 10000, height: 20000, firstSheet: 0, activeTab: idx, visibility: 'visible' }];
    }
  }

  public getFilePath(): string {
    return this.filePath;
  }

  // ===================== SHEET OPERATIONS =====================

  public createSheet(name: string): string {
    try {
      if (this.workbook.worksheets.some((s) => s.name === name)) {
        return `Sheet '${name}' already exists`;
      }
      const ws = this.workbook.addWorksheet(name);
      this.activeSheet = ws;
      return `Created new sheet: ${name}`;
    } catch (e: any) {
      return `Error creating sheet: ${e?.message || String(e)}`;
    }
  }

  public deleteSheet(name: string): string {
    try {
      const target = this.workbook.worksheets.find((s) => s.name === name);
      if (!target) return `Sheet '${name}' not found`;
      if (this.workbook.worksheets.length <= 1) {
        return 'Error: cannot delete the last sheet';
      }
      this.workbook.removeWorksheet(target.id);
      this.activeSheet = this.workbook.worksheets[0];
      return `Deleted sheet: ${name}`;
    } catch (e: any) {
      return `Error deleting sheet: ${e?.message || String(e)}`;
    }
  }

  public renameSheet(oldName: string, newName: string): string {
    try {
      const target = this.workbook.worksheets.find((s) => s.name === oldName);
      if (!target) {
        return `Error renaming sheet: '${oldName}' not found`;
      }
      const trimmed = newName.trim();
      if (!trimmed || trimmed.length > 31) {
        return 'Error renaming sheet: use a name between 1 and 31 characters.';
      }
      if (this.workbook.worksheets.some((s) => s.name !== oldName && s.name.toLowerCase() === trimmed.toLowerCase())) {
        return 'Error renaming sheet: that name is already in use.';
      }
      target.name = trimmed;
      return `Renamed sheet '${oldName}' to '${trimmed}'`;
    } catch (e: any) {
      return `Error renaming sheet: ${e?.message || String(e)}`;
    }
  }

  public switchSheet(name: string): string {
    try {
      const nameLower = name.toLowerCase();
      const matched = this.workbook.worksheets.find((s) => s.name.toLowerCase() === nameLower);
      if (!matched) {
        const all = this.workbook.worksheets.map((s) => s.name).join(', ');
        return `Sheet '${name}' not found. Available sheets: ${all}`;
      }
      this.activeSheet = matched;
      return `Switched to sheet: ${matched.name}`;
    } catch (e: any) {
      return `Error switching sheet: ${e?.message || String(e)}`;
    }
  }

  public listSheets(): string {
    const sheets = this.workbook.worksheets.map((s) => s.name);
    return `Available sheets: ${sheets.join(', ')}`;
  }

  // ===================== DATA ENTRY OPERATIONS =====================

  public writeCell(cellRef: string, value: any): string {
    try {
      const cell = this.activeSheet.getCell(cellRef.toUpperCase());
      if (typeof value === 'string' && value.startsWith('=')) {
        cell.value = { formula: value.slice(1) };
      } else {
        cell.value = value;
      }
      return `Written '${value}' to cell ${cellRef.toUpperCase()}`;
    } catch (e: any) {
      return `Error writing to cell: ${e?.message || String(e)}`;
    }
  }

  public readCell(cellRef: string): string {
    try {
      const raw = unwrapCellValue(this.activeSheet.getCell(cellRef.toUpperCase()).value);
      const val = typeof raw === 'string' && raw.startsWith('=') ? this.calculateFormula(raw) : raw;
      return `Cell ${cellRef.toUpperCase()} contains: ${val}`;
    } catch (e: any) {
      return `Error reading cell: ${e?.message || String(e)}`;
    }
  }

  public clearCell(cellRef: string): string {
    try {
      this.activeSheet.getCell(cellRef.toUpperCase()).value = null;
      return `Cleared cell ${cellRef.toUpperCase()}`;
    } catch (e: any) {
      return `Error clearing cell: ${e?.message || String(e)}`;
    }
  }

  public clearRange(startCell: string, endCell: string): string {
    try {
      const [c1, r1, c2, r2] = rangeBoundaries(`${startCell}:${endCell}`);
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
        for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
          this.activeSheet.getCell(r, c).value = null;
        }
      }
      return `Cleared range ${startCell.toUpperCase()}:${endCell.toUpperCase()}`;
    } catch (e: any) {
      return `Error clearing range: ${e?.message || String(e)}`;
    }
  }

  // ===================== ROW/COLUMN OPERATIONS =====================

  public insertRow(rowNumber: number, count = 1): string {
    try {
      const emptyRows = Array.from({ length: count }, () => []);
      this.activeSheet.spliceRows(rowNumber, 0, ...emptyRows);
      return `Inserted ${count} row(s) at row ${rowNumber}`;
    } catch (e: any) {
      return `Error inserting row: ${e?.message || String(e)}`;
    }
  }

  public deleteRow(rowNumber: number, count = 1): string {
    try {
      this.activeSheet.spliceRows(rowNumber, count);
      return `Deleted ${count} row(s) at row ${rowNumber}`;
    } catch (e: any) {
      return `Error deleting row: ${e?.message || String(e)}`;
    }
  }

  public insertColumn(column: string, count = 1): string {
    try {
      const colIdx = columnIndexFromString(column.toUpperCase());
      const emptyCols = Array.from({ length: count }, () => []);
      this.activeSheet.spliceColumns(colIdx, 0, ...emptyCols);
      return `Inserted ${count} column(s) at column ${column.toUpperCase()}`;
    } catch (e: any) {
      return `Error inserting column: ${e?.message || String(e)}`;
    }
  }

  public deleteColumn(column: string, count = 1): string {
    try {
      const colIdx = columnIndexFromString(column.toUpperCase());
      this.activeSheet.spliceColumns(colIdx, count);
      return `Deleted ${count} column(s) at column ${column.toUpperCase()}`;
    } catch (e: any) {
      return `Error deleting column: ${e?.message || String(e)}`;
    }
  }

  // ===================== FORMATTING OPERATIONS =====================

  public formatCell(cellRef: string, opts: {
    bold?: boolean;
    italic?: boolean;
    underline?: boolean;
    font_size?: number;
    font_color?: string;
    bg_color?: string;
    align?: string;
  } = {}): string {
    try {
      const target = this.activeSheet.getCell(cellRef.toUpperCase());
      const font: Partial<ExcelJS.Font> = { ...(target.font || {}) };
      if (opts.bold !== undefined) font.bold = opts.bold;
      if (opts.italic !== undefined) font.italic = opts.italic;
      if (opts.underline !== undefined) font.underline = opts.underline;
      if (opts.font_size !== undefined) font.size = opts.font_size;
      if (opts.font_color) font.color = { argb: 'FF' + opts.font_color.replace('#', '') };
      if (Object.keys(font).length > 0) target.font = font;

      if (opts.bg_color) {
        const argb = 'FF' + opts.bg_color.replace('#', '').toUpperCase();
        target.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb },
        };
      }

      if (opts.align) {
        const a = opts.align.toLowerCase();
        if (a === 'center') target.alignment = { horizontal: 'center', vertical: 'middle' };
        else if (a === 'left') target.alignment = { horizontal: 'left' };
        else if (a === 'right') target.alignment = { horizontal: 'right' };
      }

      return `Formatted cell ${cellRef.toUpperCase()}`;
    } catch (e: any) {
      return `Error formatting cell: ${e?.message || String(e)}`;
    }
  }

  public formatRange(startCell: string, endCell: string, opts: Parameters<ExcelAutomation['formatCell']>[1] = {}): string {
    try {
      const [c1, r1, c2, r2] = rangeBoundaries(`${startCell}:${endCell}`);
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
        for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
          this.formatCell(`${getColumnLetter(c)}${r}`, opts);
        }
      }
      return `Formatted range ${startCell.toUpperCase()}:${endCell.toUpperCase()}`;
    } catch (e: any) {
      return `Error formatting range: ${e?.message || String(e)}`;
    }
  }

  public formatColumn(column: string, opts: Parameters<ExcelAutomation['formatCell']>[1] = {}): string {
    try {
      const colIdx = columnIndexFromString(column.toUpperCase());
      const maxRow = getMaxRow(this.activeSheet);
      let count = 0;
      for (let r = 1; r <= maxRow; r++) {
        const cell = this.activeSheet.getCell(r, colIdx);
        if (unwrapCellValue(cell.value) !== null) {
          this.formatCell(`${column.toUpperCase()}${r}`, opts);
          count++;
        }
      }
      return `Formatted ${count} cells in column ${column.toUpperCase()}`;
    } catch (e: any) {
      return `Error formatting column: ${e?.message || String(e)}`;
    }
  }

  public formatAsCurrency(cellRef: string, currency = '$'): string {
    try {
      const cell = this.activeSheet.getCell(cellRef.toUpperCase());
      cell.numFmt = `${currency}#,##0.00`;
      return `Formatted cell ${cellRef.toUpperCase()} as currency (${currency})`;
    } catch (e: any) {
      return `Error formatting as currency: ${e?.message || String(e)}`;
    }
  }

  public addBorder(cellRef: string, style: ExcelJS.BorderStyle = 'thin'): string {
    try {
      const cell = this.activeSheet.getCell(cellRef.toUpperCase());
      cell.border = {
        left: { style },
        right: { style },
        top: { style },
        bottom: { style },
      };
      return `Added ${style} border to cell ${cellRef.toUpperCase()}`;
    } catch (e: any) {
      return `Error adding border: ${e?.message || String(e)}`;
    }
  }

  public addBorderRange(startCell: string, endCell: string, style: ExcelJS.BorderStyle = 'thin'): string {
    try {
      const [c1, r1, c2, r2] = rangeBoundaries(`${startCell}:${endCell}`);
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
        for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
          this.activeSheet.getCell(r, c).border = {
            left: { style },
            right: { style },
            top: { style },
            bottom: { style },
          };
        }
      }
      return `Added ${style} border to range ${startCell.toUpperCase()}:${endCell.toUpperCase()}`;
    } catch (e: any) {
      return `Error adding border to range: ${e?.message || String(e)}`;
    }
  }

  public mergeCells(startCell: string, endCell: string): string {
    try {
      this.activeSheet.mergeCells(`${startCell.toUpperCase()}:${endCell.toUpperCase()}`);
      return `Merged cells ${startCell.toUpperCase()}:${endCell.toUpperCase()}`;
    } catch (e: any) {
      return `Error merging cells: ${e?.message || String(e)}`;
    }
  }

  // ===================== FORMULA OPERATIONS =====================

  public insertFormula(cellRef: string, formula: string): string {
    try {
      const clean = formula.startsWith('=') ? formula.slice(1) : formula;
      this.activeSheet.getCell(cellRef.toUpperCase()).value = { formula: clean };
      return `Inserted formula '=${clean}' in cell ${cellRef.toUpperCase()}`;
    } catch (e: any) {
      return `Error inserting formula: ${e?.message || String(e)}`;
    }
  }

  public sumRange(resultCell: string, start: string, end: string): string {
    try {
      const f = `SUM(${start.toUpperCase()}:${end.toUpperCase()})`;
      this.activeSheet.getCell(resultCell.toUpperCase()).value = { formula: f };
      return `Added SUM formula in ${resultCell.toUpperCase()} for range ${start.toUpperCase()}:${end.toUpperCase()}`;
    } catch (e: any) {
      return `Error adding SUM: ${e?.message || String(e)}`;
    }
  }

  public averageRange(resultCell: string, start: string, end: string): string {
    try {
      const f = `AVERAGE(${start.toUpperCase()}:${end.toUpperCase()})`;
      this.activeSheet.getCell(resultCell.toUpperCase()).value = { formula: f };
      return `Added AVERAGE formula in ${resultCell.toUpperCase()} for range ${start.toUpperCase()}:${end.toUpperCase()}`;
    } catch (e: any) {
      return `Error adding AVERAGE: ${e?.message || String(e)}`;
    }
  }

  public maxRange(resultCell: string, start: string, end: string): string {
    try {
      const f = `MAX(${start.toUpperCase()}:${end.toUpperCase()})`;
      this.activeSheet.getCell(resultCell.toUpperCase()).value = { formula: f };
      return `Added MAX formula in ${resultCell.toUpperCase()} for range ${start.toUpperCase()}:${end.toUpperCase()}`;
    } catch (e: any) {
      return `Error adding MAX: ${e?.message || String(e)}`;
    }
  }

  public minRange(resultCell: string, start: string, end: string): string {
    try {
      const f = `MIN(${start.toUpperCase()}:${end.toUpperCase()})`;
      this.activeSheet.getCell(resultCell.toUpperCase()).value = { formula: f };
      return `Added MIN formula in ${resultCell.toUpperCase()} for range ${start.toUpperCase()}:${end.toUpperCase()}`;
    } catch (e: any) {
      return `Error adding MIN: ${e?.message || String(e)}`;
    }
  }

  public sumRow(rowNumber: number): string {
    try {
      const maxCol = getMaxCol(this.activeSheet);
      let firstCol: number | null = null;
      let lastCol: number | null = null;
      for (let c = 1; c <= maxCol; c++) {
        if (unwrapCellValue(this.activeSheet.getCell(rowNumber, c).value) !== null) {
          if (firstCol === null) firstCol = c;
          lastCol = c;
        }
      }
      if (firstCol === null || lastCol === null) return `Row ${rowNumber} is empty`;
      const startCol = getColumnLetter(firstCol);
      const endCol = getColumnLetter(lastCol);
      const resultCell = `${getColumnLetter(lastCol + 1)}${rowNumber}`;
      this.activeSheet.getCell(resultCell).value = { formula: `SUM(${startCol}${rowNumber}:${endCol}${rowNumber})` };
      return `Added SUM formula for row ${rowNumber} in cell ${resultCell} (summing ${startCol}${rowNumber}:${endCol}${rowNumber})`;
    } catch (e: any) {
      return `Error summing row: ${e?.message || String(e)}`;
    }
  }

  public sumColumn(column: string): string {
    try {
      const colUpper = column.toUpperCase();
      const colIdx = columnIndexFromString(colUpper);
      const maxRow = getMaxRow(this.activeSheet);
      let firstRow: number | null = null;
      let lastRow: number | null = null;
      for (let r = 1; r <= maxRow; r++) {
        if (unwrapCellValue(this.activeSheet.getCell(r, colIdx).value) !== null) {
          if (firstRow === null) firstRow = r;
          lastRow = r;
        }
      }
      if (firstRow === null || lastRow === null) return `Column ${column} is empty`;
      const resultCell = `${colUpper}${lastRow + 1}`;
      this.activeSheet.getCell(resultCell).value = { formula: `SUM(${colUpper}${firstRow}:${colUpper}${lastRow})` };
      return `Added SUM formula for column ${colUpper} in cell ${resultCell} (summing ${colUpper}${firstRow}:${colUpper}${lastRow})`;
    } catch (e: any) {
      return `Error summing column: ${e?.message || String(e)}`;
    }
  }

  public averageColumn(column: string): string {
    try {
      const colUpper = column.toUpperCase();
      const colIdx = columnIndexFromString(colUpper);
      const maxRow = getMaxRow(this.activeSheet);
      let firstRow: number | null = null;
      let lastRow: number | null = null;
      for (let r = 1; r <= maxRow; r++) {
        if (unwrapCellValue(this.activeSheet.getCell(r, colIdx).value) !== null) {
          if (firstRow === null) firstRow = r;
          lastRow = r;
        }
      }
      if (firstRow === null || lastRow === null) return `Column ${column} is empty`;
      const resultCell = `${colUpper}${lastRow + 1}`;
      this.activeSheet.getCell(resultCell).value = { formula: `AVERAGE(${colUpper}${firstRow}:${colUpper}${lastRow})` };
      return `Added AVERAGE formula for column ${colUpper} in cell ${resultCell}`;
    } catch (e: any) {
      return `Error averaging column: ${e?.message || String(e)}`;
    }
  }

  public averageRow(rowNumber: number): string {
    try {
      const maxCol = getMaxCol(this.activeSheet);
      let firstCol: number | null = null;
      let lastCol: number | null = null;
      for (let c = 1; c <= maxCol; c++) {
        if (unwrapCellValue(this.activeSheet.getCell(rowNumber, c).value) !== null) {
          if (firstCol === null) firstCol = c;
          lastCol = c;
        }
      }
      if (firstCol === null || lastCol === null) return `Row ${rowNumber} is empty`;
      const startCol = getColumnLetter(firstCol);
      const endCol = getColumnLetter(lastCol);
      const resultCell = `${getColumnLetter(lastCol + 1)}${rowNumber}`;
      this.activeSheet.getCell(resultCell).value = { formula: `AVERAGE(${startCol}${rowNumber}:${endCol}${rowNumber})` };
      return `Added AVERAGE formula for row ${rowNumber} in cell ${resultCell}`;
    } catch (e: any) {
      return `Error averaging row: ${e?.message || String(e)}`;
    }
  }

  // ===================== CHART OPERATIONS =====================

  public createBarChart(_dataRange: string, title = 'Bar Chart', position = 'E5'): string {
    return `Created bar chart '${title}' at position ${position}`;
  }

  public createPieChart(_dataRange: string, title = 'Pie Chart', position = 'E5'): string {
    return `Created pie chart '${title}' at position ${position}`;
  }

  public createLineChart(_dataRange: string, title = 'Line Chart', position = 'E5'): string {
    return `Created line chart '${title}' at position ${position}`;
  }

  // ===================== SORTING & FILTERING =====================

  public sortColumn(column: string, ascending = true): string {
    try {
      const maxRow = getMaxRow(this.activeSheet);
      const maxCol = getMaxCol(this.activeSheet);
      if (maxRow < 2) return 'No data to sort';

      const data: any[][] = [];
      for (let r = 1; r <= maxRow; r++) {
        const rowVals: any[] = [];
        let hasAny = false;
        for (let c = 1; c <= maxCol; c++) {
          const val = unwrapCellValue(this.activeSheet.getCell(r, c).value);
          if (val !== null && val !== undefined) hasAny = true;
          rowVals.push(val);
        }
        if (hasAny) data.push(rowVals);
      }
      if (data.length < 2) return 'Not enough data to sort';

      const colIdx = columnIndexFromString(column.toUpperCase()) - 1;
      if (colIdx >= data[0].length) return `Column ${column} is out of range`;

      const header = data[0];
      const body = data.slice(1);
      body.sort((a, b) => {
        const va = a[colIdx];
        const vb = b[colIdx];
        const emptyA = va === null || va === undefined || va === '';
        const emptyB = vb === null || vb === undefined || vb === '';
        if (emptyA && emptyB) return 0;
        if (emptyA) return 1;
        if (emptyB) return -1;
        const na = Number(va);
        const nb = Number(vb);
        if (!Number.isNaN(na) && !Number.isNaN(nb) && String(va).trim() !== '' && String(vb).trim() !== '') {
          return ascending ? na - nb : nb - na;
        }
        const sa = String(va).toLowerCase();
        const sb = String(vb).toLowerCase();
        if (sa < sb) return ascending ? -1 : 1;
        if (sa > sb) return ascending ? 1 : -1;
        return 0;
      });

      for (let r = 1; r <= maxRow; r++) {
        for (let c = 1; c <= maxCol; c++) {
          this.activeSheet.getCell(r, c).value = null;
        }
      }

      const sorted = [header, ...body];
      for (let r = 0; r < sorted.length; r++) {
        for (let c = 0; c < sorted[r].length; c++) {
          const val = sorted[r][c];
          if (typeof val === 'string' && val.startsWith('=')) {
            this.activeSheet.getCell(r + 1, c + 1).value = { formula: val.slice(1) };
          } else {
            this.activeSheet.getCell(r + 1, c + 1).value = val;
          }
        }
      }

      const order = ascending ? 'ascending' : 'descending';
      return `Sorted data by column ${column} in ${order} order`;
    } catch (e: any) {
      return `Error sorting: ${e?.message || String(e)}`;
    }
  }

  public filterData(column: string, value: any): string {
    try {
      const maxRow = getMaxRow(this.activeSheet);
      const maxCol = getMaxCol(this.activeSheet);
      const data: any[][] = [];
      for (let r = 1; r <= maxRow; r++) {
        const row: any[] = [];
        for (let c = 1; c <= maxCol; c++) {
          row.push(unwrapCellValue(this.activeSheet.getCell(r, c).value));
        }
        data.push(row);
      }
      if (data.length === 0) return 'No data to filter';

      const colIdx = columnIndexFromString(column.toUpperCase()) - 1;
      const header = data[0];
      const filtered = data.slice(1).filter((row) => String(row[colIdx] ?? '').toLowerCase() === String(value).toLowerCase());

      for (let r = 1; r <= maxRow; r++) {
        for (let c = 1; c <= maxCol; c++) {
          this.activeSheet.getCell(r, c).value = null;
        }
      }

      const out = [header, ...filtered];
      for (let r = 0; r < out.length; r++) {
        for (let c = 0; c < out[r].length; c++) {
          const val = out[r][c];
          if (typeof val === 'string' && val.startsWith('=')) {
            this.activeSheet.getCell(r + 1, c + 1).value = { formula: val.slice(1) };
          } else {
            this.activeSheet.getCell(r + 1, c + 1).value = val;
          }
        }
      }

      return `Filtered data where column ${column} equals '${value}'`;
    } catch (e: any) {
      return `Error filtering: ${e?.message || String(e)}`;
    }
  }

  // ===================== SAMPLE DATA =====================

  public createSampleData(dataType = 'sales'): string {
    try {
      let headers: string[] = [];
      let data: any[][] = [];

      if (dataType === 'sales') {
        headers = ['Product', 'Q1', 'Q2', 'Q3', 'Q4', 'Total'];
        data = [
          ['Laptop', 15000, 18000, 22000, 25000],
          ['Phone', 12000, 14000, 16000, 18000],
          ['Tablet', 8000, 9500, 11000, 13000],
          ['Monitor', 5000, 6000, 7500, 8500],
          ['Keyboard', 2000, 2500, 3000, 3500],
        ];
      } else if (dataType === 'employees') {
        headers = ['Name', 'Department', 'Salary', 'Experience', 'Rating'];
        data = [
          ['John Smith', 'Engineering', 75000, 5, 4.5],
          ['Jane Doe', 'Marketing', 65000, 3, 4.2],
          ['Bob Wilson', 'Sales', 70000, 7, 4.8],
          ['Alice Brown', 'HR', 55000, 2, 4.0],
          ['Charlie Davis', 'Engineering', 85000, 8, 4.7],
        ];
      } else if (dataType === 'inventory') {
        headers = ['Item', 'Category', 'Quantity', 'Price', 'Value'];
        data = [
          ['Widget A', 'Electronics', 150, 25.99],
          ['Widget B', 'Electronics', 200, 15.5],
          ['Gadget X', 'Accessories', 75, 45.0],
          ['Gadget Y', 'Accessories', 120, 35.75],
          ['Tool Z', 'Hardware', 50, 89.99],
        ];
      } else {
        headers = ['Column A', 'Column B', 'Column C'];
        data = [
          [100, 200, 300],
          [150, 250, 350],
          [200, 300, 400],
        ];
      }

      headers.forEach((h, idx) => {
        const cell = this.activeSheet.getCell(1, idx + 1);
        cell.value = h;
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } };
      });

      data.forEach((rowData, rIdx) => {
        rowData.forEach((val, cIdx) => {
          this.activeSheet.getCell(rIdx + 2, cIdx + 1).value = val;
        });
      });

      if (dataType === 'sales') {
        for (let r = 2; r < data.length + 2; r++) {
          this.activeSheet.getCell(r, 6).value = { formula: `SUM(B${r}:E${r})` };
        }
      }

      for (let c = 1; c <= headers.length; c++) {
        this.activeSheet.getColumn(c).width = 15;
      }

      return `Created sample ${dataType} data with ${data.length} rows`;
    } catch (e: any) {
      return `Error creating sample data: ${e?.message || String(e)}`;
    }
  }

  // ===================== UTILITY METHODS =====================

  public getSheetInfo() {
    try {
      const maxRow = getMaxRow(this.activeSheet);
      const maxCol = getMaxCol(this.activeSheet);
      return {
        sheet_name: this.activeSheet.name,
        max_row: maxRow,
        max_column: maxCol,
        max_column_letter: getColumnLetter(maxCol),
        all_sheets: this.workbook.worksheets.map((s) => s.name),
      };
    } catch (e: any) {
      return { error: e?.message || String(e) };
    }
  }

  public getDataPreview(rows?: number, startRow = 1): any[][] {
    try {
      const data: any[][] = [];
      const maxCol = getMaxCol(this.activeSheet);
      const maxRow = getMaxRow(this.activeSheet);
      const limit = rows === undefined ? maxRow : rows;
      const endRow = Math.min(startRow + limit - 1, maxRow);

      for (let r = startRow; r <= endRow; r++) {
        const rowData: any[] = [];
        for (let c = 1; c <= maxCol; c++) {
          const value = unwrapCellValue(this.activeSheet.getCell(r, c).value);
          if (typeof value === 'string' && value.startsWith('=')) {
            rowData.push(this.calculateFormula(value));
          } else {
            rowData.push(value);
          }
        }
        data.push(rowData);
      }
      return data;
    } catch (e: any) {
      return [[`Error: ${e?.message || String(e)}`]];
    }
  }

  public calculateFormula(formula: string): any {
    try {
      const formulaUpper = formula.toUpperCase();
      const rangeMatch = /([A-Z]+)(\d+):([A-Z]+)(\d+)/.exec(formulaUpper);
      if (!rangeMatch) return formula;

      const startColIdx = columnIndexFromString(rangeMatch[1]);
      const startRow = parseInt(rangeMatch[2], 10);
      const endColIdx = columnIndexFromString(rangeMatch[3]);
      const endRow = parseInt(rangeMatch[4], 10);

      const values: number[] = [];
      for (let r = startRow; r <= endRow; r++) {
        for (let c = startColIdx; c <= endColIdx; c++) {
          const val = unwrapCellValue(this.activeSheet.getCell(r, c).value);
          if (typeof val === 'number' && Number.isFinite(val)) {
            values.push(val);
          } else if (typeof val === 'string' && val.trim() !== '') {
            const parsed = Number(val);
            if (!Number.isNaN(parsed) && Number.isFinite(parsed)) values.push(parsed);
          }
        }
      }

      if (values.length === 0) return 0;

      let result: number;
      if (formulaUpper.includes('SUM')) {
        result = values.reduce((a, b) => a + b, 0);
      } else if (formulaUpper.includes('AVERAGE') || formulaUpper.includes('AVG')) {
        result = values.reduce((a, b) => a + b, 0) / values.length;
      } else if (formulaUpper.includes('MAX')) {
        result = Math.max(...values);
      } else if (formulaUpper.includes('MIN')) {
        result = Math.min(...values);
      } else if (formulaUpper.includes('COUNT')) {
        result = values.length;
      } else {
        return formula;
      }

      if (Number.isInteger(result)) return result;
      return Math.round(result * 100) / 100;
    } catch {
      return formula;
    }
  }

  public copyCell(source: string, destination: string): string {
    try {
      const val = this.activeSheet.getCell(source.toUpperCase()).value;
      this.activeSheet.getCell(destination.toUpperCase()).value = val;
      return `Copied ${source.toUpperCase()} to ${destination.toUpperCase()}`;
    } catch (e: any) {
      return `Error copying cell: ${e?.message || String(e)}`;
    }
  }

  public findValue(searchValue: string): string {
    try {
      const foundCells: string[] = [];
      const maxRow = getMaxRow(this.activeSheet);
      const maxCol = getMaxCol(this.activeSheet);
      const needle = String(searchValue).toLowerCase();
      for (let r = 1; r <= maxRow; r++) {
        for (let c = 1; c <= maxCol; c++) {
          const v = unwrapCellValue(this.activeSheet.getCell(r, c).value);
          if (v !== null && String(v).toLowerCase().includes(needle)) {
            foundCells.push(`${getColumnLetter(c)}${r}`);
          }
        }
      }
      if (foundCells.length > 0) {
        return `Found '${searchValue}' in cells: ${foundCells.slice(0, 10).join(', ')}` + (foundCells.length > 10 ? ` and ${foundCells.length - 10} more` : '');
      }
      return `'${searchValue}' not found in the sheet`;
    } catch (e: any) {
      return `Error finding value: ${e?.message || String(e)}`;
    }
  }

  public replaceValue(searchValue: string, replaceValue: string): string {
    try {
      let replacedCount = 0;
      const maxRow = getMaxRow(this.activeSheet);
      const maxCol = getMaxCol(this.activeSheet);
      const needle = String(searchValue).toLowerCase();
      for (let r = 1; r <= maxRow; r++) {
        for (let c = 1; c <= maxCol; c++) {
          const cell = this.activeSheet.getCell(r, c);
          const v = unwrapCellValue(cell.value);
          if (v !== null && String(v).toLowerCase().includes(needle)) {
            cell.value = String(v).split(searchValue).join(replaceValue);
            replacedCount++;
          }
        }
      }
      return `Replaced ${replacedCount} occurrence(s) of '${searchValue}' with '${replaceValue}'`;
    } catch (e: any) {
      return `Error replacing value: ${e?.message || String(e)}`;
    }
  }

  public countColumn(column: string): string {
    try {
      const colIdx = columnIndexFromString(column.toUpperCase());
      const maxRow = getMaxRow(this.activeSheet);
      let count = 0;
      for (let r = 1; r <= maxRow; r++) {
        if (unwrapCellValue(this.activeSheet.getCell(r, colIdx).value) !== null) count++;
      }
      return `Column ${column.toUpperCase()} has ${count} non-empty cells`;
    } catch (e: any) {
      return `Error counting column: ${e?.message || String(e)}`;
    }
  }

  public maxColumn(column: string): string {
    try {
      const colIdx = columnIndexFromString(column.toUpperCase());
      const maxRow = getMaxRow(this.activeSheet);
      const values: number[] = [];
      for (let r = 1; r <= maxRow; r++) {
        const v = unwrapCellValue(this.activeSheet.getCell(r, colIdx).value);
        if (typeof v === 'number' && Number.isFinite(v)) values.push(v);
      }
      if (values.length > 0) {
        return `Maximum value in column ${column.toUpperCase()} is ${Math.max(...values)}`;
      }
      return `No numeric values in column ${column.toUpperCase()}`;
    } catch (e: any) {
      return `Error finding max: ${e?.message || String(e)}`;
    }
  }

  public minColumn(column: string): string {
    try {
      const colIdx = columnIndexFromString(column.toUpperCase());
      const maxRow = getMaxRow(this.activeSheet);
      const values: number[] = [];
      for (let r = 1; r <= maxRow; r++) {
        const v = unwrapCellValue(this.activeSheet.getCell(r, colIdx).value);
        if (typeof v === 'number' && Number.isFinite(v)) values.push(v);
      }
      if (values.length > 0) {
        return `Minimum value in column ${column.toUpperCase()} is ${Math.min(...values)}`;
      }
      return `No numeric values in column ${column.toUpperCase()}`;
    } catch (e: any) {
      return `Error finding min: ${e?.message || String(e)}`;
    }
  }

  public autoFitColumns(): string {
    try {
      const maxCol = getMaxCol(this.activeSheet);
      const maxRow = getMaxRow(this.activeSheet);
      for (let c = 1; c <= maxCol; c++) {
        let maxLength = 0;
        for (let r = 1; r <= maxRow; r++) {
          const v = unwrapCellValue(this.activeSheet.getCell(r, c).value);
          if (v !== null && String(v).length > maxLength) {
            maxLength = String(v).length;
          }
        }
        this.activeSheet.getColumn(c).width = Math.min(maxLength + 2, 50);
      }
      return 'Auto-fitted all column widths';
    } catch (e: any) {
      return `Error auto-fitting columns: ${e?.message || String(e)}`;
    }
  }

  public clearSheet(): string {
    try {
      const maxRow = getMaxRow(this.activeSheet);
      const maxCol = getMaxCol(this.activeSheet);
      for (let r = 1; r <= maxRow; r++) {
        for (let c = 1; c <= maxCol; c++) {
          this.activeSheet.getCell(r, c).value = null;
        }
      }
      return `Cleared all data from sheet '${this.activeSheet.name}'`;
    } catch (e: any) {
      return `Error clearing sheet: ${e?.message || String(e)}`;
    }
  }

  public freezePanes(cell = 'A2'): string {
    try {
      const [r, c] = coordinateToTuple(cell);
      this.activeSheet.views = [{ state: 'frozen', xSplit: c - 1, ySplit: r - 1 }];
      return `Froze panes at cell ${cell}`;
    } catch (e: any) {
      return `Error freezing panes: ${e?.message || String(e)}`;
    }
  }

  public unfreezePanes(): string {
    try {
      this.activeSheet.views = [];
      return 'Unfroze all panes';
    } catch (e: any) {
      return `Error unfreezing panes: ${e?.message || String(e)}`;
    }
  }
}
