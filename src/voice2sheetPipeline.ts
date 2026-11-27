export const FIELDS = ['name', 'item', 'quantity', 'unit_price', 'date', 'identifier', 'notes'] as const;

const WORDS: Record<string, number> = {
  zero: 0, one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9,
  ten: 10, eleven: 11, twelve: 12, twenty: 20, thirty: 30, forty: 40, fifty: 50,
  hundred: 100, thousand: 1000, lakh: 100000,
};

export function cleanText(text: string): string {
  return String(text || '')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^(?:um|uh|erm|please|okay|ok)[, ]+/i, '');
}

function parseNumber(raw: string): number | null {
  const cleaned = raw.toLowerCase().replace(/,/g, '').trim();
  if (/^-?\d+(?:\.\d+)?$/.test(cleaned)) {
    return parseFloat(cleaned);
  }
  const parts = cleaned.replace(/-/g, ' ').split(/\s+/).filter(Boolean);
  if (parts.length === 0 || parts.some((p) => !(p in WORDS) && p !== 'and')) return null;
  let total = 0;
  let chunk = 0;
  for (const p of parts) {
    if (p === 'and') continue;
    const n = WORDS[p];
    if (n >= 100) {
      if (n === 100) chunk = Math.max(chunk, 1) * n;
      else {
        total += Math.max(chunk, 1) * n;
        chunk = 0;
      }
    } else {
      chunk += n;
    }
  }
  return total + chunk;
}

const NUM = '(?:\\d[\\d,]*(?:\\.\\d+)?|(?:zero|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|twenty|thirty|forty|fifty|hundred|thousand|lakh)(?:[ -]+(?:and|zero|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|twenty|thirty|forty|fifty|hundred|thousand|lakh))*)';

export function extract(text: string): Record<string, any> {
  const raw = cleanText(text);
  const record: Record<string, any> = {};
  for (const f of FIELDS) record[f] = null;
  record.notes = raw;

  const patterns: Record<string, RegExp> = {
    name: /\b(?:customer|person|employee|name|client|respondent)\s*(?:is|:|named)?\s+([A-Za-z][A-Za-z .'-]{1,55}?)(?=\s+(?:bought|purchased|ordered|has|quantity|item|product|date|on|price|for|id)\b|[,.;]|$)/i,
    item: /\b(?:item|product|material|service)\s*(?:is|:|named)?\s+([A-Za-z][A-Za-z0-9 -]{1,55}?)(?=\s+(?:quantity|price|cost|date|on|for|id)\b|[,.;]|$)/i,
    identifier: /\b(?:id|identifier|reference|invoice|code)\s*(?:number|no\.?|is|:)?\s*([A-Za-z0-9][A-Za-z0-9_-]{1,39})/i,
  };

  for (const [field, pat] of Object.entries(patterns)) {
    const m = pat.exec(raw);
    if (m) record[field] = m[1].replace(/^[ .,-]+|[ .,-]+$/g, '');
  }

  let m = new RegExp(`\\b(?:quantity|qty|count|units)\\s*(?:is|:|of)?\\s*(${NUM})\\b`, 'i').exec(raw);
  if (!m) m = new RegExp(`\\b(?:bought|purchased|ordered|received)\\s+(${NUM})\\s+(?:[A-Za-z]+)`, 'i').exec(raw);
  if (m) record.quantity = parseNumber(m[1]);

  m = new RegExp(`\\b(?:unit price|price|cost|rate)\\s*(?:is|:|of)?\\s*(?:rs\\.?|inr|₹|rupees?)?\\s*(${NUM})\\b`, 'i').exec(raw);
  if (!m) m = new RegExp(`(?:₹|rs\\.?|inr)\\s*(${NUM})\\b`, 'i').exec(raw);
  if (m) record.unit_price = parseNumber(m[1]);

  m = /\b(?:date|dated|on)\s*(?:is|:)?\s*(\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[/-]\d{1,2}[/-]\d{4})\b/i.exec(raw);
  if (m) record.date = m[1];

  return record;
}

export function validate(data: Record<string, any>): [Record<string, any>, Record<string, string>] {
  const errors: Record<string, string> = {};
  const record: Record<string, any> = {};
  for (const k of FIELDS) record[k] = data?.[k] ?? null;

  for (const k of ['name', 'item', 'identifier', 'notes'] as const) {
    if (record[k] !== null && record[k] !== undefined) {
      const limit = k === 'notes' ? 1000 : 120;
      const s = String(record[k]).trim().slice(0, limit);
      record[k] = s || null;
    }
  }

  for (const k of ['quantity', 'unit_price'] as const) {
    if (record[k] !== null && record[k] !== undefined && record[k] !== '') {
      const cleaned = String(record[k]).replace(/,/g, '').trim();
      const val = Number(cleaned);
      if (!cleaned || !Number.isFinite(val) || val < 0 || val > 1_000_000_000) {
        errors[k] = 'Enter a nonnegative number.';
      } else if (k === 'quantity' && !Number.isInteger(val)) {
        errors[k] = 'Quantity must be a whole number.';
      } else {
        record[k] = val;
      }
    } else {
      record[k] = null;
    }
  }

  if (record.date) {
    const rawDate = String(record.date).trim();
    let iso: string | null = null;
    const ymd = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(rawDate);
    const mdy = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(rawDate);
    if (ymd) {
      const d = new Date(Date.UTC(+ymd[1], +ymd[2] - 1, +ymd[3]));
      if (d.getUTCFullYear() === +ymd[1] && d.getUTCMonth() === +ymd[2] - 1 && d.getUTCDate() === +ymd[3]) {
        iso = d.toISOString().slice(0, 10);
      }
    } else if (mdy) {
      const d = new Date(Date.UTC(+mdy[3], +mdy[1] - 1, +mdy[2]));
      if (d.getUTCFullYear() === +mdy[3] && d.getUTCMonth() === +mdy[1] - 1 && d.getUTCDate() === +mdy[2]) {
        iso = d.toISOString().slice(0, 10);
      }
    } else {
      const parsed = Date.parse(rawDate);
      if (!Number.isNaN(parsed)) {
        iso = new Date(parsed).toISOString().slice(0, 10);
      }
    }
    if (!iso) {
      errors.date = 'Use an unambiguous date such as YYYY-MM-DD.';
    } else {
      record.date = iso;
    }
  }

  if (!FIELDS.some((k) => k !== 'notes' && record[k] !== null && record[k] !== undefined)) {
    errors.record = 'No structured fields detected. Enter at least one field before saving.';
  }

  return [record, errors];
}
