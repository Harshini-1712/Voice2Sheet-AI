import { ExcelAutomation, columnIndexFromString, getColumnLetter, getMaxCol, getMaxRow, unwrapCellValue } from './excelAutomation.js';

const NUMBER_WORDS: Record<string, number> = {
  zero: 0, one: 1, two: 2, to: 2, too: 2, three: 3, four: 4,
  for: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10,
  eleven: 11, twelve: 12, first: 1, second: 2, third: 3, fourth: 4, fifth: 5,
};

const MAX_ROWS_PER_READ = 10;
const MAX_CELLS_PER_ROW = 12;
const CELL_RE = '([a-z]{1,2})\\s?(\\d{1,5})';

function parseNum(token: string): number | null {
  const t = token.trim().toLowerCase();
  if (/^\d+$/.test(t)) return parseInt(t, 10);
  return NUMBER_WORDS[t] ?? null;
}

export class AccessibleReader {
  private excel: ExcelAutomation;
  public row = 1;
  public col = 1;
  private moreFrom: number | null = null;

  constructor(excel: ExcelAutomation) {
    this.excel = excel;
  }

  private get ws() {
    return this.excel.activeSheet;
  }

  private maxRow(): number {
    return getMaxRow(this.ws);
  }

  private maxCol(): number {
    return getMaxCol(this.ws);
  }

  private isEmptySheet(): boolean {
    const rMax = this.ws.actualRowCount || 0;
    const cMax = this.ws.actualColumnCount || 0;
    if (rMax === 0 || cMax === 0) return true;
    for (let r = 1; r <= rMax; r++) {
      for (let c = 1; c <= cMax; c++) {
        const v = unwrapCellValue(this.ws.getCell(r, c).value);
        if (v !== null && v !== '') return false;
      }
    }
    return true;
  }

  private value(row: number, col: number): any {
    const v = unwrapCellValue(this.ws.getCell(row, col).value);
    if (typeof v === 'string' && v.startsWith('=')) {
      return this.excel.calculateFormula(v);
    }
    return v;
  }

  private say(v: any): string {
    if (v === null || v === undefined || v === '') return 'empty';
    if (typeof v === 'number' && !Number.isInteger(v)) {
      return v.toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
    }
    return String(v);
  }

  private ref(row?: number, col?: number): string {
    return `${getColumnLetter(col ?? this.col)}${row ?? this.row}`;
  }

  private headers(): string[] | null {
    if (this.maxRow() < 2) return null;
    const vals: any[] = [];
    for (let c = 1; c <= this.maxCol(); c++) {
      vals.push(this.value(1, c));
    }
    if (vals.length > 0 && vals.every((v) => typeof v === 'string' && v.trim() && !v.startsWith('='))) {
      return vals.map((v) => v.trim());
    }
    return null;
  }

  private rowText(row: number, withHeaders = true): string {
    const hdrs = withHeaders ? this.headers() : null;
    const parts: string[] = [];
    const last = Math.min(this.maxCol(), MAX_CELLS_PER_ROW);
    for (let c = 1; c <= last; c++) {
      const v = this.value(row, c);
      if (hdrs && row > 1) {
        parts.push(`${hdrs[c - 1]} ${this.say(v)}`);
      } else {
        parts.push(this.say(v));
      }
    }
    let text = parts.join(', ');
    if (this.maxCol() > MAX_CELLS_PER_ROW) {
      text += `, and ${this.maxCol() - MAX_CELLS_PER_ROW} more columns`;
    }
    return text;
  }

  private parseCol(token: string): number | null {
    const t = token.trim().toUpperCase();
    if (/^[A-Z]{1,2}$/.test(t)) {
      try {
        return columnIndexFromString(t);
      } catch {
        return null;
      }
    }
    return parseNum(t);
  }

  private cellRef(text: string): [number, number] | null {
    const m = new RegExp(`^${CELL_RE}$`, 'i').exec(text.trim());
    if (!m) return null;
    return [parseInt(m[2], 10), columnIndexFromString(m[1].toUpperCase())];
  }

  public describePosition(): string {
    const ref = this.ref();
    const v = this.value(this.row, this.col);
    const sheet = this.ws.name;
    const hdrs = this.headers();
    let head = '';
    if (hdrs && this.col <= hdrs.length && this.row > 1) {
      head = `, column ${hdrs[this.col - 1]}`;
    }
    return `Cell ${ref}${head} on sheet ${sheet}. Value: ${this.say(v)}.`;
  }

  public describeSheet(): string {
    const sheet = this.ws.name;
    if (this.isEmptySheet()) {
      return `Sheet ${sheet} is empty. You can say create sample sales data, or write a value to a cell.`;
    }
    const rows = this.maxRow();
    const cols = this.maxCol();
    let msg = `Sheet ${sheet} has ${rows} rows and ${cols} columns.`;
    const hdrs = this.headers();
    if (hdrs) {
      const named = hdrs.slice(0, MAX_CELLS_PER_ROW).map((h, i) => `${getColumnLetter(i + 1)} is ${h}`).join(', ');
      msg += ` Column headings: ${named}.`;
    }
    const names = this.excel.workbook.worksheets.map((s) => s.name);
    if (names.length > 1) {
      msg += ` The workbook has ${names.length} sheets: ${names.join(', ')}.`;
    }
    msg += ' Say read all to hear the data, or read row 2.';
    return msg;
  }

  public readRow(n: number): string {
    if (n < 1 || n > this.maxRow()) {
      return `Row ${n} does not exist. This sheet has ${this.maxRow()} rows.`;
    }
    this.row = n;
    return `Row ${n}: ${this.rowText(n)}.`;
  }

  public readColumn(col: number): string {
    if (col < 1 || col > this.maxCol()) {
      return `Column ${getColumnLetter(col)} does not exist. This sheet has ${this.maxCol()} columns, A to ${getColumnLetter(this.maxCol())}.`;
    }
    this.col = col;
    const letter = getColumnLetter(col);
    const hdrs = this.headers();
    const title = hdrs ? ` ${hdrs[col - 1]}` : '';
    const items: string[] = [];
    const start = hdrs ? 2 : 1;
    const last = Math.min(this.maxRow(), start + 19);
    for (let r = start; r <= last; r++) {
      items.push(this.say(this.value(r, col)));
    }
    let msg = `Column ${letter}${title}: ${items.join(', ')}.`;
    if (this.maxRow() > last) {
      msg += ` ${this.maxRow() - last} more rows not read.`;
    }
    return msg;
  }

  public readAll(start = 1): string {
    if (this.isEmptySheet()) return 'The sheet is empty.';
    const last = Math.min(this.maxRow(), start + MAX_ROWS_PER_READ - 1);
    const lines: string[] = [];
    for (let r = start; r <= last; r++) {
      lines.push(`Row ${r}: ${this.rowText(r)}.`);
    }
    let msg = lines.join(' ');
    if (last < this.maxRow()) {
      this.moreFrom = last + 1;
      msg += ` That was rows ${start} to ${last} of ${this.maxRow()}. Say read more to continue.`;
    } else {
      this.moreFrom = null;
      msg += ' End of data.';
    }
    return msg;
  }

  public readRange(a: string, b: string): string {
    const p1 = this.cellRef(a);
    const p2 = this.cellRef(b);
    if (!p1 || !p2) return "I couldn't understand that range.";
    const r1 = Math.min(p1[0], p2[0]);
    const r2 = Math.max(p1[0], p2[0]);
    const c1 = Math.min(p1[1], p2[1]);
    const c2 = Math.max(p1[1], p2[1]);
    if ((r2 - r1 + 1) * (c2 - c1 + 1) > 60) {
      return 'That range is large. Try reading a row, or a smaller range.';
    }
    const out: string[] = [];
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        out.push(`${this.ref(r, c)} ${this.say(this.value(r, c))}`);
      }
    }
    return out.join('; ') + '.';
  }

  public find(text: string): string {
    const needle = text.trim().toLowerCase();
    const hits: string[] = [];
    for (let r = 1; r <= this.maxRow(); r++) {
      for (let c = 1; c <= this.maxCol(); c++) {
        const v = this.value(r, c);
        if (v !== null && v !== undefined && String(v).toLowerCase().includes(needle)) {
          hits.push(this.ref(r, c));
        }
      }
    }
    if (hits.length === 0) return `I could not find ${text} on this sheet.`;
    const shown = hits.slice(0, 8).join(', ');
    const more = hits.length > 8 ? `, and ${hits.length - 8} more` : '';
    const word = hits.length === 1 ? 'place' : 'places';
    return `Found ${text} in ${hits.length} ${word}: ${shown}${more}.`;
  }

  private move(drow = 0, dcol = 0): string {
    const nr = this.row + drow;
    const nc = this.col + dcol;
    if (nr < 1) return 'You are at the top of the sheet.';
    if (nc < 1) return 'You are at the first column.';
    if (nr > this.maxRow()) return 'You are at the last row.';
    if (nc > this.maxCol()) return 'You are at the last column.';
    this.row = nr;
    this.col = nc;
    return this.shortCell();
  }

  private shortCell(): string {
    const v = this.say(this.value(this.row, this.col));
    const hdrs = this.headers();
    if (hdrs && this.row > 1 && this.col <= hdrs.length) {
      return `${this.ref()}, ${hdrs[this.col - 1]}: ${v}.`;
    }
    return `${this.ref()}: ${v}.`;
  }

  public tryHandle(command: string): string | null {
    const c = command.toLowerCase().trim().replace(/[.?!]+$/, '').replace(/\s+/g, ' ');

    if (/^(where am i|which cell am i (in|on)|current cell|what cell am i (in|on)|what is the current cell)$/.test(c)) {
      return this.describePosition();
    }
    if (/^(read )?(this|current|the current) cell$|^read it$|^read cell$/.test(c)) {
      return this.describePosition();
    }
    if ([
      'describe', 'describe sheet', 'describe the sheet', 'describe this sheet',
      'summarize', 'summarise', 'summary', 'sheet summary', 'overview',
      'summarize sheet', 'summarize the sheet', 'summarize this sheet',
      'what is in this sheet', "what's in this sheet", 'whats in this sheet',
      'what is in the sheet', "what's in the sheet", 'what is in this spreadsheet',
      'tell me about this sheet', 'tell me about the sheet',
      'tell me about this spreadsheet', 'tell me about the data',
    ].includes(c)) {
      return this.describeSheet();
    }
    if (/^(how many|number of) (rows?|columns?)( (are there|do i have))?( in (this|the) sheet)?$/.test(c)) {
      return c.includes('row') ? `${this.maxRow()} rows.` : `${this.maxCol()} columns.`;
    }
    if (/^(read )?(the )?(headers?|headings?|column (names|headers|headings))$/.test(c)) {
      const h = this.headers();
      if (!h) return 'This sheet does not have a header row.';
      return 'Column headings: ' + h.map((t, i) => `${getColumnLetter(i + 1)} ${t}`).join(', ') + '.';
    }

    if (/^read (all|everything|the (sheet|data|spreadsheet|whole sheet)|sheet|data)$|^read from the top$|^read from start$/.test(c)) {
      return this.readAll(1);
    }
    if (/^(read )?(more|next rows|continue( reading)?)$/.test(c)) {
      return this.moreFrom ? this.readAll(this.moreFrom) : 'There is nothing more to read.';
    }

    let m = /^(?:read|show|tell me|what is in|what.?s in)(?: me)?(?: the)? (?:row|raw|rho) (\w+)$/.exec(c);
    if (m && parseNum(m[1])) return this.readRow(parseNum(m[1])!);

    m = /^(?:read|show|tell me|what is in|what.?s in)(?: me)?(?: the)? (?:column|col|calm|caller) (\w+)$/.exec(c);
    if (m) {
      const col = this.parseCol(m[1]);
      if (col) return this.readColumn(col);
    }

    m = new RegExp(`^read (?:range |cells? )?(?:from )?${CELL_RE} (?:to|through|till|until|-) ${CELL_RE}$`, 'i').exec(c);
    if (m) return this.readRange(m[1] + m[2], m[3] + m[4]);

    m = new RegExp(`^${CELL_RE}$`, 'i').exec(c);
    if (m) {
      this.row = parseInt(m[2], 10);
      this.col = columnIndexFromString(m[1].toUpperCase());
      return this.shortCell();
    }

    m = new RegExp(`^(?:go to|goto|jump to|move to|select|open)(?: cell)? ${CELL_RE}$`, 'i').exec(c);
    if (m) {
      const row = parseInt(m[2], 10);
      const col = columnIndexFromString(m[1].toUpperCase());
      if (row > Math.max(this.maxRow(), 1) + 50) return 'That cell is far outside the data.';
      this.row = row;
      this.col = col;
      return this.shortCell();
    }

    m = /^(?:go to|goto|jump to|move to) row (\w+)$/.exec(c);
    if (m && parseNum(m[1])) {
      const n = parseNum(m[1])!;
      if (n > this.maxRow()) return `Row ${n} does not exist. This sheet has ${this.maxRow()} rows.`;
      this.row = n;
      return `Row ${n}: ${this.rowText(n)}.`;
    }

    m = /^(?:go to|goto|jump to|move to) (?:column|col) (\w+)$/.exec(c);
    if (m) {
      const col = this.parseCol(m[1]);
      if (col && col <= this.maxCol()) {
        this.col = col;
        return this.shortCell();
      }
      return 'That column does not exist.';
    }

    if (/^(next row|move down|go down|down|below|next line)$/.test(c)) return this.move(1, 0);
    if (/^(previous row|prior row|last row up|move up|go up|up|above|previous line)$/.test(c)) return this.move(-1, 0);
    if (/^(next column|move right|go right|right|next cell|tab)$/.test(c)) return this.move(0, 1);
    if (/^(previous column|move left|go left|left|previous cell)$/.test(c)) return this.move(0, -1);
    if (/^(go to )?(the )?(top|home|start|first cell|beginning)( of (the )?sheet)?$/.test(c)) {
      this.row = 1;
      this.col = 1;
      return this.shortCell();
    }
    if (/^(go to )?(the )?(last row|bottom|end)( of (the )?sheet)?$/.test(c)) {
      this.row = this.maxRow();
      return this.shortCell();
    }
    if (/^(go to )?(the )?last column$/.test(c)) {
      this.col = this.maxCol();
      return this.shortCell();
    }

    m = /^(?:find|search for|search|locate|where is) (.+)$/.exec(c);
    if (m && !/\b(sum|average|max|min|formula|chart|sheet)\b/.test(m[1])) {
      return this.find(m[1].replace(/^["'\s]+|["'\s]+$/g, ''));
    }

    return null;
  }
}
