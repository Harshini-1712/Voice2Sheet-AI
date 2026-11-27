"""General-purpose voice-to-structured-data extraction. No AI inference is trusted without review."""
import re
from datetime import datetime
from decimal import Decimal, InvalidOperation
from typing import Dict

FIELDS = ('name', 'item', 'quantity', 'unit_price', 'date', 'identifier', 'notes')
WORDS = {'zero':0,'one':1,'two':2,'three':3,'four':4,'five':5,'six':6,'seven':7,'eight':8,'nine':9,'ten':10,'eleven':11,'twelve':12,'twenty':20,'thirty':30,'forty':40,'fifty':50,'hundred':100,'thousand':1000,'lakh':100000}

def clean_text(text: str) -> str:
    text = re.sub(r'\s+', ' ', str(text or '')).strip()
    text = re.sub(r'^(?:um|uh|erm|please|okay|ok)[, ]+', '', text, flags=re.I)
    return text

def _number(raw):
    raw = raw.lower().replace(',', '').strip()
    try: return float(raw)
    except ValueError: pass
    parts = raw.replace('-', ' ').split()
    if not parts or any(p not in WORDS and p != 'and' for p in parts): return None
    total, chunk = 0, 0
    for p in parts:
        if p == 'and': continue
        n = WORDS[p]
        if n >= 100:
            if n == 100: chunk = max(chunk, 1)*n
            else: total += max(chunk, 1)*n; chunk = 0
        else: chunk += n
    return float(total + chunk)

NUM = r'(?:\d[\d,]*(?:\.\d+)?|(?:zero|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|twenty|thirty|forty|fifty|hundred|thousand|lakh)(?:[ -]+(?:and|zero|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|twenty|thirty|forty|fifty|hundred|thousand|lakh))*)'

def extract(text: str) -> Dict:
    """Conservative extraction: uncertain values remain blank; raw transcript retained."""
    raw = clean_text(text)
    record = {field: None for field in FIELDS}
    record['notes'] = raw
    patterns = {
        'name': r'\b(?:customer|person|employee|name|client|respondent)\s*(?:is|:|named)?\s+([A-Za-z][A-Za-z .\'-]{1,55}?)(?=\s+(?:bought|purchased|ordered|has|quantity|item|product|date|on|price|for|id)\b|[,.;]|$)',
        'item': r'\b(?:item|product|material|service)\s*(?:is|:|named)?\s+([A-Za-z][A-Za-z0-9 -]{1,55}?)(?=\s+(?:quantity|price|cost|date|on|for|id)\b|[,.;]|$)',
        'identifier': r'\b(?:id|identifier|reference|invoice|code)\s*(?:number|no\.?|is|:)?\s*([A-Za-z0-9][A-Za-z0-9_-]{1,39})',
    }
    for field, pattern in patterns.items():
        m = re.search(pattern, raw, re.I)
        if m: record[field] = m.group(1).strip(' .,-')
    m = re.search(r'\b(?:quantity|qty|count|units)\s*(?:is|:|of)?\s*('+NUM+r')\b', raw, re.I)
    if not m: m = re.search(r'\b(?:bought|purchased|ordered|received)\s+('+NUM+r')\s+(?:[A-Za-z]+)', raw, re.I)
    if m: record['quantity'] = _number(m.group(1))
    m = re.search(r'\b(?:unit price|price|cost|rate)\s*(?:is|:|of)?\s*(?:rs\.?|inr|₹|rupees?)?\s*('+NUM+r')\b', raw, re.I)
    if not m: m = re.search(r'(?:₹|rs\.?|inr)\s*('+NUM+r')\b', raw, re.I)
    if m: record['unit_price'] = _number(m.group(1))
    m = re.search(r'\b(?:date|dated|on)\s*(?:is|:)?\s*(\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[/-]\d{1,2}[/-]\d{4})\b', raw, re.I)
    if m: record['date'] = m.group(1)
    # Optional NER: used for names/dates only if explicitly available, not required to run.
    if not record['name'] or not record['date']:
        try:
            import spacy
            global _nlp
            if '_nlp' not in globals():
                try: _nlp = spacy.load('en_core_web_sm')
                except OSError: _nlp = None
            if _nlp:
                for ent in _nlp(raw).ents:
                    if ent.label_ == 'PERSON' and not record['name']: record['name'] = ent.text
                    if ent.label_ == 'DATE' and not record['date']: record['date'] = ent.text
        except ImportError: pass
    return record

def validate(data: dict):
    errors = {}
    record = {k: data.get(k) for k in FIELDS}
    for k in ('name','item','identifier','notes'):
        if record[k] is not None:
            record[k] = str(record[k]).strip()[:1000 if k == 'notes' else 120] or None
    for k in ('quantity','unit_price'):
        if record[k] not in (None, ''):
            try:
                value = Decimal(str(record[k]).replace(',', ''))
                if not value.is_finite() or value < 0 or value > 1_000_000_000: raise InvalidOperation()
                if k == 'quantity' and value != value.to_integral_value(): errors[k] = 'Quantity must be a whole number.'
                else: record[k] = int(value) if k == 'quantity' else float(value)
            except (InvalidOperation, ValueError): errors[k] = 'Enter a nonnegative number.'
        else: record[k] = None
    if record['date']:
        try:
            from dateutil import parser
            record['date'] = parser.parse(str(record['date']), dayfirst=False, fuzzy=False).date().isoformat()
        except (ValueError, TypeError, OverflowError, ImportError): errors['date'] = 'Use an unambiguous date such as YYYY-MM-DD.'
    if not any(record.get(k) is not None for k in FIELDS if k != 'notes'):
        errors['record'] = 'No structured fields detected. Enter at least one field before saving.'
    return record, errors
