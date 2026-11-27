import { ExcelAutomation, getColumnLetter, getMaxCol, getMaxRow, unwrapCellValue } from './excelAutomation.js';

export function norm(s: any): string {
  return (String(s ?? '').toLowerCase().match(/\w+/g) || []).join(' ');
}

export function answer(excel: ExcelAutomation, command: string): { success: boolean; message: string; query_only: boolean; query_data?: any[][] } | null {
  const s = command.trim().replace(/[?! .]+$/, '');
  const low = s.toLowerCase();
  let ws = excel.activeSheet;
  const maxCol = getMaxCol(ws);
  let headers: string[] = [];
  for (let c = 1; c <= maxCol; c++) {
    const v = unwrapCellValue(ws.getCell(1, c).value);
    headers.push(String(v ?? getColumnLetter(c)));
  }

  const ctx = excel.searchContext;
  const request = s.replace(/^(?:(?:please|can you|could you|would you|i want you to)\s+)+/i, '');
  const m = /^(?:find|search(?: for)?|look up|locate|look for|retrieve|fetch|check for|show me (?:the )?(?:record|entry|details)(?: for| of)?|get (?:the )?details (?:for|of))(?:\s+(?:the )?(?:number|id|record|entry|name))?\s+(.+)$/i.exec(request);

  if (m && !/^(?:and replace|(?:the )?(?:max|minimum|highest|lowest|average|total|sum|maximum))\b/i.test(m[1])) {
    const target = m[1].replace(/\s+(?:in|from) (?:the |this |current )?(?:excel |spread)?sheet$/i, '').replace(/^["'\s]+|["'\s]+$/g, '');
    const key = norm(target);

    const parseNumber = (v: any): number | null => {
      if (v === null || v === undefined) return null;
      const cleaned = String(v).trim().replace(/,/g, '');
      if (!cleaned) return null;
      const n = Number(cleaned);
      return Number.isFinite(n) ? n : null;
    };

    const spoken: Record<string, number> = {
      zero: 0, one: 1, two: 2, three: 3, four: 4, five: 5,
      six: 6, seven: 7, eight: 8, nine: 9, ten: 10,
    };

    let numeric = parseNumber(target);
    if (numeric === null && key in spoken && /\b(?:number|id|record)\b/i.test(request)) {
      numeric = spoken[key];
    }

    const matches = (v: any): boolean => {
      if (v === null || v === undefined || !key) return false;
      if (numeric !== null) return parseNumber(v) === numeric;
      const nv = norm(v);
      return nv === key || ` ${nv} `.includes(` ${key} `);
    };

    const idNames = new Set([
      'id', 'number', 'no', 's no', 'sno', 'sl no', 'slno', 'serial number',
      'identifier', 'serial no', 'record id', 'employee id', 'customer id',
      'roll number', 'roll no',
    ]);
    const explicitId = numeric !== null && /\b(?:number|id|record)\b/i.test(request);

    let rows: Array<[number, any[]]> = [];
    let fallback: [typeof ws, Array<[number, any[]]>, string[]] | null = null;
    const candidates = [ws, ...excel.workbook.worksheets.filter((sh) => sh !== ws)];

    for (const candidate of candidates) {
      const cMaxRow = getMaxRow(candidate);
      const cMaxCol = getMaxCol(candidate);
      const allRows: any[][] = [];
      for (let r = 1; r <= cMaxRow; r++) {
        const rowVals: any[] = [];
        for (let c = 1; c <= cMaxCol; c++) {
          rowVals.push(unwrapCellValue(candidate.getCell(r, c).value));
        }
        allRows.push(rowVals);
      }

      const first = allRows[0] || [];
      const hasHeaders = !first.some((val) => typeof val === 'number');
      const hits: Array<[number, any[]]> = [];
      for (let r = 2; r <= allRows.length; r++) {
        const row = allRows[r - 1];
        if (row.some(matches)) hits.push([r, row]);
      }
      if (first.some(matches) && (!hasHeaders || hits.length === 0)) {
        hits.unshift([1, first]);
      }
      if (hits.length === 0) continue;

      const fields = hasHeaders
        ? first.map((v, idx) => String(v !== null && v !== undefined ? v : getColumnLetter(idx + 1)))
        : Array.from({ length: cMaxCol }, (_, idx) => getColumnLetter(idx + 1));

      if (!explicitId) {
        ws = candidate;
        rows = hits;
        headers = fields;
        break;
      }

      const ids = fields.map((f, idx) => (idNames.has(norm(f)) ? idx : -1)).filter((idx) => idx >= 0);
      const preferred = hits.filter(([, row]) => ids.some((idx) => matches(row[idx])));
      if (preferred.length > 0) {
        ws = candidate;
        rows = preferred;
        headers = fields;
        break;
      }
      if (!fallback) fallback = [candidate, hits, fields];
    }

    if (rows.length === 0 && fallback) {
      [ws, rows, headers] = fallback;
    }

    const rowNumbers = rows.map(([r]) => r);
    excel.searchContext = rowNumbers.length > 0 ? [ws.name, rowNumbers, target, headers] : null;
    return {
      success: rowNumbers.length > 0,
      message: rowNumbers.length > 0
        ? `Match found: ${rowNumbers.length} record(s) in ${ws.name}. What specific details do you need? Available fields: ${headers.join(', ')}`
        : `No match found for ${target} in the workbook. Check the value or spelling.`,
      query_only: true,
    };
  }

  if (ctx && excel.workbook.worksheets.some((sh) => sh.name === ctx[0])) {
    const ctxWs = excel.workbook.worksheets.find((sh) => sh.name === ctx[0])!;
    const ctxHeaders = ctx[3] && ctx[3].length > 0 ? ctx[3] : headers;

    if (['cancel', 'forget search', 'clear search', 'never mind'].includes(low)) {
      excel.searchContext = null;
      return { success: true, message: 'Search cleared.', query_only: true };
    }

    const q = norm(
      low
        .replace(/'s|’s/g, '')
        .replace(/\b(?:please|only|show|me|give|tell|what|is|the|for|of|its|their|i|want|need|just|details|about|month|oda|mattum|matum|sollu|sollunga)\b/g, ' '),
    );

    const aliases: Record<string, string> = {
      jan: 'january', feb: 'february', mar: 'march', apr: 'april',
      jun: 'june', jul: 'july', aug: 'august', sep: 'september',
      sept: 'september', oct: 'october', nov: 'november', dec: 'december',
    };
    const tokens = (v: string) => new Set(norm(v).split(' ').filter(Boolean).map((t) => aliases[t] || t));
    const qt = tokens(q);
    const aliasValues = new Set(Object.values(aliases));
    const isSubset = (a: Set<string>, b: Set<string>) => [...a].every((x) => b.has(x));

    if ([...qt].some((t) => aliasValues.has(t))) {
      if (!ctxHeaders.some((h) => isSubset(qt, tokens(h)))) {
        for (const w of ['sales', 'amount', 'revenue', 'value']) qt.delete(w);
      }
    }

    let cols: number[] = [];
    if (['all', 'everything', 'all information'].includes(q)) {
      cols = Array.from({ length: ctxHeaders.length }, (_, i) => i + 1);
    } else if (qt.size > 0) {
      ctxHeaders.forEach((h, idx) => {
        const ht = tokens(h);
        if (ht.size > 0 && (isSubset(ht, qt) || isSubset(qt, ht))) {
          cols.push(idx + 1);
        }
      });
      if (cols.length > 1) {
        const exact = cols.filter((i) => {
          const ht = tokens(ctxHeaders[i - 1]);
          return ht.size === qt.size && isSubset(ht, qt);
        });
        if (exact.length > 0) cols = exact;
      }
    }

    if (cols.length > 0) {
      const data: any[][] = [cols.map((i) => ctxHeaders[i - 1])];
      for (const r of ctx[1]) {
        const vals: any[] = [];
        for (const i of cols) {
          let v = unwrapCellValue(ctxWs.getCell(r, i).value);
          if (typeof v === 'string' && v.startsWith('=')) {
            v = excel.calculateFormula(v);
          }
          vals.push(v);
        }
        data.push(vals);
      }
      const msg = data.slice(1).map((row) =>
        data[0].map((h, idx) => `${h}: ${row[idx] !== null && row[idx] !== undefined ? row[idx] : 'empty'}`).join(', ')
      ).join('; ');
      return { success: true, message: msg, query_only: true, query_data: data };
    }

    if (!/\b(?:write|put|enter|set|change|update|replace|delete|remove|clear|create|add|insert|sort|format|calculate|read|switch|save|download|sum|average|make|rename|copy|help|undo|redo|open|count|plot|describe)\b/.test(low)) {
      return { success: false, message: `Which field do you need? Available fields: ${ctxHeaders.join(', ')}`, query_only: true };
    }
    excel.searchContext = null;
  }

  return null;
}

export function shortcut(command: string): { action: string; params: Record<string, any> } | null {
  const s = command
    .trim()
    .replace(/^(?:please\s+|(?:can|could|would) you\s+|i (?:want|need) you to\s+)+/i, '')
    .replace(/[?!]+$/, '');
  const cell = '([A-Za-z]{1,3}[1-9]\\d*)';

  const pat1 = new RegExp(`^(?:change|update|modify|set|make|correct|edit)\\s+(?:cell\\s+)?${cell}\\s+(?:to|as|with|equal to)\\s+(.+)$`, 'i');
  const m1 = pat1.exec(s);
  if (m1) {
    return {
      action: 'write_cell',
      params: { cell: m1[1].toUpperCase(), value: m1[2].replace(/^["']|["']$/g, '') },
    };
  }

  const pat2 = new RegExp(`^(?:put|write|enter|type|place|store|record|fill|insert|add)\\s+(.+?)\\s+(?:in|into|at|to)\\s+(?:cell\\s+)?${cell}$`, 'i');
  const m2 = pat2.exec(s);
  if (m2) {
    return {
      action: 'write_cell',
      params: { cell: m2[2].toUpperCase(), value: m2[1].replace(/^["']|["']$/g, '') },
    };
  }

  const pat3 = new RegExp(`^(?:tell me|show me|read out|what is|what's|how much is|give me)\\s+(?:(?:the )?(?:value|content|contents|information)\\s+)?(?:in |of |at )?(?:cell )?${cell}$`, 'i');
  const m3 = pat3.exec(s);
  if (m3) {
    return { action: 'read_cell', params: { cell: m3[1].toUpperCase() } };
  }

  return null;
}
