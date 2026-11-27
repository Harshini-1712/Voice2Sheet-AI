import ExcelJS from 'exceljs';
import { ExcelAutomation, getColumnLetter, getMaxCol, getMaxRow, rangeBoundaries, unwrapCellValue } from './excelAutomation.js';
import { norm } from './conversation.js';

export interface Snapshot {
  buffer: Buffer;
  activeSheetName: string;
}

export async function snapshot(e: ExcelAutomation): Promise<Snapshot> {
  e.syncActiveTab();
  const ab = await e.workbook.xlsx.writeBuffer();
  return {
    buffer: Buffer.from(ab),
    activeSheetName: e.activeSheet.name,
  };
}

export async function restoreSnapshot(e: ExcelAutomation, snap: Snapshot): Promise<void> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(snap.buffer as any);
  e.workbook = wb;
  e.activeSheet = wb.worksheets.find((s) => s.name === snap.activeSheetName) || wb.worksheets[0];
  e.searchContext = null;
  e._reader = null;
}

export function remember(e: ExcelAutomation, snap: Snapshot): void {
  e.undoStack.push(snap);
  if (e.undoStack.length > 20) {
    e.undoStack.splice(0, e.undoStack.length - 20);
  }
  e.redoStack.length = 0;
}

export async function undoRedo(e: ExcelAutomation, redo = false): Promise<{ success: boolean; message: string }> {
  const src = redo ? e.redoStack : e.undoStack;
  const dst = redo ? e.undoStack : e.redoStack;
  if (src.length === 0) {
    return { success: false, message: `Nothing to ${redo ? 'redo' : 'undo'}.` };
  }
  dst.push(await snapshot(e));
  const nextSnap = src.pop()!;
  await restoreSnapshot(e, nextSnap);
  return { success: true, message: redo ? 'Redone.' : 'Undone.' };
}

export function extra(e: ExcelAutomation, command: string): { action: string; params: Record<string, any> } | null {
  const s = command.trim().replace(/[?.!]+$/, '');
  const ws = e.activeSheet;

  let m = /^(?:please )?(?:open|visit|switch to|go to|take me to|show me) (?:the )?(?:worksheet |sheet )?(.+)$/i.exec(s);
  if (m) {
    const names = e.workbook.worksheets.map((sh) => sh.name).filter((n) => norm(n) === norm(m![1]));
    if (names.length > 0) return { action: 'switch_sheet', params: { name: names[0] } };
  }

  m = /^(?:rename|change the name of|call) (?:the )?(?:current sheet|this sheet|this worksheet)(?: to| as)? (.+)$/i.exec(s);
  if (m) return { action: 'rename_sheet', params: { old_name: ws.name, new_name: m[1] } };

  m = /^rename (?:the )?(?:sheet |worksheet )?(.+?) to (.+)$/i.exec(s);
  if (m) {
    const names = e.workbook.worksheets.map((sh) => sh.name).filter((n) => n.toLowerCase() === m![1].trim().toLowerCase());
    if (names.length > 0) {
      return { action: 'rename_sheet', params: { old_name: names[0], new_name: m[2].trim() } };
    }
  }

  m = /^(?:please )?(?:create|make|draw|plot|generate) (?:a )?(bar|pie|line) (?:chart|graph)(?: (?:from|using|for) (?:range )?([A-Za-z]+[0-9]+)\s*(?::|to)\s*([A-Za-z]+[0-9]+))?$/i.exec(s);
  if (m) {
    const maxCol = getMaxCol(ws);
    if (maxCol < 2) return null;
    const maxRow = getMaxRow(ws);
    return {
      action: `chart_${m[1].toLowerCase()}`,
      params: { data_range: `${m[2] || 'A1'}:${m[3] || `B${maxRow}`}` },
    };
  }

  return null;
}

export function query(e: ExcelAutomation, command: string): { success: boolean; message: string; query_only: boolean } | null {
  const s = command.trim().replace(/[?.!]+$/, '');
  const ws = e.activeSheet;
  const maxRow = getMaxRow(ws);
  const maxCol = getMaxCol(ws);

  if (/^(?:describe|summarize|summarise|give me a summary of) (?:the |this |current )?(?:sheet|data|spreadsheet)$/i.test(s)) {
    const fields: string[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const v = unwrapCellValue(ws.getCell(1, c).value);
      fields.push(String(v ?? getColumnLetter(c)));
    }
    return {
      success: true,
      message: `${ws.name}: ${maxRow} rows, ${maxCol} columns. Fields: ${fields.join(', ')}`,
      query_only: true,
    };
  }

  if (/^(?:describe|read|summarize|summarise) (?:the |last )?chart$/i.test(s)) {
    return {
      success: true,
      message: e.chartSummary || 'No chart has been created in this session.',
      query_only: true,
    };
  }

  const m = /^(?:count|how many|number of) (.+?) (?:in|with|where|belong to|are) (.+)$/i.exec(s);
  if (m) {
    let target = m[2];
    const headers: string[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const v = unwrapCellValue(ws.getCell(1, c).value);
      headers.push(String(v ?? ''));
    }

    const explicit = /^(.+?)\s*(?:=| is )\s*(.+)$/i.exec(target);
    let cols: number[];
    if (explicit) {
      cols = headers.map((h, i) => (norm(h) === norm(explicit[1]) ? i : -1)).filter((i) => i >= 0);
      target = explicit[2];
    } else {
      cols = headers.map((_, i) => i);
    }

    if (cols.length === 0) {
      return { success: false, message: `Which category column? ${headers.join(', ')}`, query_only: true };
    }

    const hits: Record<number, number> = {};
    cols.forEach((i) => { hits[i] = 0; });

    for (let r = 2; r <= maxRow; r++) {
      for (const i of cols) {
        const val = unwrapCellValue(ws.getCell(r, i + 1).value);
        if (norm(val) === norm(target)) hits[i]++;
      }
    }

    const found = cols.filter((i) => hits[i] > 0);
    if (found.length > 1) {
      return { success: false, message: `Specify a column: ${found.map((i) => headers[i]).join(', ')}`, query_only: true };
    }
    const n = found.length > 0 ? hits[found[0]] : 0;
    return { success: true, message: `${n} matching records for ${target}.`, query_only: true };
  }

  return null;
}

export function chartData(e: ExcelAutomation, params: Record<string, any>): any[][] {
  const ws = e.activeSheet;
  const rangeStr = params.data_range || `${params.start || 'A1'}:${params.end || 'B10'}`;
  const [a, b, c, d] = rangeBoundaries(rangeStr);
  const maxRow = getMaxRow(ws);
  const rows: any[][] = [];

  for (let r = b; r <= Math.min(d, maxRow); r++) {
    const rowVals: any[] = [];
    for (let col = a; col <= c; col++) {
      let val = unwrapCellValue(ws.getCell(r, col).value);
      if (rows.length > 0 && typeof val === 'string' && val.startsWith('=')) {
        val = e.calculateFormula(val);
      }
      rowVals.push(val);
    }
    rows.push(rowVals);
  }

  const nums = rows.slice(1).map((r) => r[1]).filter((v) => typeof v === 'number' && Number.isFinite(v));
  if (nums.length > 0) {
    const total = nums.reduce((acc, n) => acc + n, 0);
    const min = Math.min(...nums);
    const max = Math.max(...nums);
    e.chartSummary = `Chart has ${nums.length} numeric values. Total ${total}, minimum ${min}, maximum ${max}.`;
  } else {
    e.chartSummary = 'Chart has 0 numeric values. No numeric values.';
  }
  return rows;
}
