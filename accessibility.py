"""
Accessibility module for the Voice-Controlled Excel Assistant.

Gives blind and low-vision users a screen-reader-like way to explore a sheet
purely by voice: read cells/rows/columns, summarise the sheet, and move a
"cursor" around (next row, left, go to C5 ...).

Every handler returns a plain, speakable sentence. The module sits in front of
the normal NLP engine: `AccessibleReader.try_handle()` returns None when the
command is not an accessibility command, so the regular flow continues.
"""
import re
from typing import Any, Dict, List, Optional

from openpyxl.utils import get_column_letter, column_index_from_string

NUMBER_WORDS = {
    'zero': 0, 'one': 1, 'two': 2, 'to': 2, 'too': 2, 'three': 3, 'four': 4,
    'for': 4, 'five': 5, 'six': 6, 'seven': 7, 'eight': 8, 'nine': 9, 'ten': 10,
    'eleven': 11, 'twelve': 12, 'first': 1, 'second': 2, 'third': 3,
    'fourth': 4, 'fifth': 5,
}

MAX_ROWS_PER_READ = 10       # keep spoken answers short; "read more" continues
MAX_CELLS_PER_ROW = 12
CELL_RE = r'([a-z]{1,2})\s?(\d{1,5})'


def _num(token: str) -> Optional[int]:
    token = token.strip().lower()
    if token.isdigit():
        return int(token)
    return NUMBER_WORDS.get(token)


class AccessibleReader:
    """Reads and navigates the active sheet of an ExcelAutomation instance."""

    def __init__(self, excel):
        self.excel = excel
        self.row = 1
        self.col = 1
        self._more_from: Optional[int] = None   # next row for "read more"

    # ------------------------------------------------------------------ helpers
    @property
    def ws(self):
        return self.excel.active_sheet

    def _max_row(self) -> int:
        return self.ws.max_row or 1

    def _max_col(self) -> int:
        return self.ws.max_column or 1

    def _is_empty_sheet(self) -> bool:
        for row in self.ws.iter_rows(values_only=True):
            if any(v is not None and v != '' for v in row):
                return False
        return True

    def _value(self, row: int, col: int) -> Any:
        v = self.ws.cell(row=row, column=col).value
        if isinstance(v, str) and v.startswith('='):
            try:
                return self.excel._calculate_formula(v)
            except Exception:
                return v
        return v

    @staticmethod
    def _say(v: Any) -> str:
        if v is None or v == '':
            return 'empty'
        if isinstance(v, float):
            return f'{v:.2f}'.rstrip('0').rstrip('.')
        return str(v)

    def _ref(self, row: Optional[int] = None, col: Optional[int] = None) -> str:
        return f'{get_column_letter(col or self.col)}{row or self.row}'

    def _headers(self) -> Optional[List[str]]:
        """Row 1 counts as a header row if it is all non-empty text."""
        if self._max_row() < 2:
            return None
        vals = [self._value(1, c) for c in range(1, self._max_col() + 1)]
        if vals and all(isinstance(v, str) and v.strip() and not v.startswith('=')
                        for v in vals):
            return [v.strip() for v in vals]
        return None

    def _row_text(self, row: int, with_headers: bool = True) -> str:
        headers = self._headers() if with_headers else None
        parts = []
        last = min(self._max_col(), MAX_CELLS_PER_ROW)
        for c in range(1, last + 1):
            v = self._value(row, c)
            if headers and row > 1:
                parts.append(f'{headers[c - 1]} {self._say(v)}')
            else:
                parts.append(self._say(v))
        text = ', '.join(parts)
        if self._max_col() > MAX_CELLS_PER_ROW:
            text += f', and {self._max_col() - MAX_CELLS_PER_ROW} more columns'
        return text

    def _parse_col(self, token: str) -> Optional[int]:
        token = token.strip().upper()
        if token.isalpha() and len(token) <= 2:
            try:
                return column_index_from_string(token)
            except ValueError:
                return None
        n = _num(token)
        return n

    def _cell_ref(self, text: str):
        m = re.fullmatch(CELL_RE, text.strip().lower())
        if not m:
            return None
        return int(m.group(2)), column_index_from_string(m.group(1).upper())

    # ---------------------------------------------------------------- describers
    def describe_position(self) -> str:
        ref = self._ref()
        v = self._value(self.row, self.col)
        sheet = self.ws.title
        headers = self._headers()
        head = ''
        if headers and self.col <= len(headers) and self.row > 1:
            head = f', column {headers[self.col - 1]}'
        return f'Cell {ref}{head} on sheet {sheet}. Value: {self._say(v)}.'

    def describe_sheet(self) -> str:
        sheet = self.ws.title
        if self._is_empty_sheet():
            return (f'Sheet {sheet} is empty. You can say create sample sales '
                    f'data, or write a value to a cell.')
        rows, cols = self._max_row(), self._max_col()
        msg = f'Sheet {sheet} has {rows} rows and {cols} columns.'
        headers = self._headers()
        if headers:
            named = ', '.join(f'{get_column_letter(i + 1)} is {h}'
                              for i, h in enumerate(headers[:MAX_CELLS_PER_ROW]))
            msg += f' Column headings: {named}.'
        names = self.excel.workbook.sheetnames
        if len(names) > 1:
            msg += f' The workbook has {len(names)} sheets: {", ".join(names)}.'
        msg += ' Say read all to hear the data, or read row 2.'
        return msg

    def read_row(self, n: int) -> str:
        if n < 1 or n > self._max_row():
            return f'Row {n} does not exist. This sheet has {self._max_row()} rows.'
        self.row = n
        return f'Row {n}: {self._row_text(n)}.'

    def read_column(self, col: int) -> str:
        if col < 1 or col > self._max_col():
            return (f'Column {get_column_letter(col)} does not exist. '
                    f'This sheet has {self._max_col()} columns, A to '
                    f'{get_column_letter(self._max_col())}.')
        self.col = col
        letter = get_column_letter(col)
        headers = self._headers()
        title = f' {headers[col - 1]}' if headers else ''
        items = []
        start = 2 if headers else 1
        last = min(self._max_row(), start + 19)
        for r in range(start, last + 1):
            items.append(self._say(self._value(r, col)))
        msg = f'Column {letter}{title}: ' + ', '.join(items) + '.'
        if self._max_row() > last:
            msg += f' {self._max_row() - last} more rows not read.'
        return msg

    def read_all(self, start: int = 1) -> str:
        if self._is_empty_sheet():
            return 'The sheet is empty.'
        last = min(self._max_row(), start + MAX_ROWS_PER_READ - 1)
        lines = [f'Row {r}: {self._row_text(r)}.' for r in range(start, last + 1)]
        msg = ' '.join(lines)
        if last < self._max_row():
            self._more_from = last + 1
            msg += (f' That was rows {start} to {last} of {self._max_row()}. '
                    f'Say read more to continue.')
        else:
            self._more_from = None
            msg += ' End of data.'
        return msg

    def read_range(self, a: str, b: str) -> str:
        p1, p2 = self._cell_ref(a), self._cell_ref(b)
        if not p1 or not p2:
            return "I couldn't understand that range."
        r1, r2 = sorted((p1[0], p2[0]))
        c1, c2 = sorted((p1[1], p2[1]))
        if (r2 - r1 + 1) * (c2 - c1 + 1) > 60:
            return 'That range is large. Try reading a row, or a smaller range.'
        out = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                out.append(f'{self._ref(r, c)} {self._say(self._value(r, c))}')
        return '; '.join(out) + '.'

    def find(self, text: str) -> str:
        needle = text.strip().lower()
        hits = []
        for r in range(1, self._max_row() + 1):
            for c in range(1, self._max_col() + 1):
                v = self._value(r, c)
                if v is not None and needle in str(v).lower():
                    hits.append(self._ref(r, c))
        if not hits:
            return f'I could not find {text} on this sheet.'
        shown = ', '.join(hits[:8])
        more = f', and {len(hits) - 8} more' if len(hits) > 8 else ''
        word = 'place' if len(hits) == 1 else 'places'
        return f'Found {text} in {len(hits)} {word}: {shown}{more}.'

    # ------------------------------------------------------------------ moving
    def _move(self, drow: int = 0, dcol: int = 0) -> str:
        nr, nc = self.row + drow, self.col + dcol
        if nr < 1:
            return 'You are at the top of the sheet.'
        if nc < 1:
            return 'You are at the first column.'
        if nr > self._max_row():
            return 'You are at the last row.'
        if nc > self._max_col():
            return 'You are at the last column.'
        self.row, self.col = nr, nc
        return self._short_cell()

    def _short_cell(self) -> str:
        v = self._say(self._value(self.row, self.col))
        headers = self._headers()
        if headers and self.row > 1 and self.col <= len(headers):
            return f'{self._ref()}, {headers[self.col - 1]}: {v}.'
        return f'{self._ref()}: {v}.'

    # --------------------------------------------------------------- dispatcher
    def try_handle(self, command: str) -> Optional[str]:
        """Return a speakable reply, or None if this is not our command."""
        c = command.lower().strip().rstrip('.?!')
        c = re.sub(r'\s+', ' ', c)

        # position / overview
        if re.fullmatch(r'(where am i|which cell am i (in|on)|current cell|what cell am i (in|on)|what is the current cell)', c):
            return self.describe_position()
        if re.fullmatch(r'(read )?(this|current|the current) cell|read it|read cell', c):
            return self.describe_position()
        if c in ('describe', 'describe sheet', 'describe the sheet', 'describe this sheet',
                 'summarize', 'summarise', 'summary', 'sheet summary', 'overview',
                 'summarize sheet', 'summarize the sheet', 'summarize this sheet',
                 'what is in this sheet', "what's in this sheet", 'whats in this sheet',
                 'what is in the sheet', "what's in the sheet", 'what is in this spreadsheet',
                 'tell me about this sheet', 'tell me about the sheet',
                 'tell me about this spreadsheet', 'tell me about the data'):
            return self.describe_sheet()
        if re.fullmatch(r'(how many|number of) (rows?|columns?)( (are there|do i have))?( in (this|the) sheet)?', c):
            return (f'{self._max_row()} rows.' if 'row' in c
                    else f'{self._max_col()} columns.')
        if re.fullmatch(r'(read )?(the )?(headers?|headings?|column (names|headers|headings))', c):
            h = self._headers()
            if not h:
                return 'This sheet does not have a header row.'
            return 'Column headings: ' + ', '.join(
                f'{get_column_letter(i + 1)} {t}' for i, t in enumerate(h)) + '.'

        # read all / more
        if re.fullmatch(r'read (all|everything|the (sheet|data|spreadsheet|whole sheet)|sheet|data)|read from the top|read from start', c):
            return self.read_all(1)
        if re.fullmatch(r'(read )?(more|next rows|continue( reading)?)', c):
            if self._more_from:
                return self.read_all(self._more_from)
            return 'There is nothing more to read.'

        # read row / column
        m = re.fullmatch(r'(?:read|show|tell me|what is in|what.?s in)(?: me)?(?: the)? (?:row|raw|rho) (\w+)', c)
        if m and _num(m.group(1)):
            return self.read_row(_num(m.group(1)))
        m = re.fullmatch(r'(?:read|show|tell me|what is in|what.?s in)(?: me)?(?: the)? (?:column|col|calm|caller) (\w+)', c)
        if m:
            col = self._parse_col(m.group(1))
            if col:
                return self.read_column(col)

        # read range
        m = re.fullmatch(rf'read (?:range |cells? )?(?:from )?{CELL_RE} (?:to|through|till|until|-) {CELL_RE}', c)
        if m:
            return self.read_range(m.group(1) + m.group(2), m.group(3) + m.group(4))

        # a bare cell reference ("a1", "c 5") jumps there
        m = re.fullmatch(CELL_RE, c)
        if m:
            self.row, self.col = int(m.group(2)), column_index_from_string(m.group(1).upper())
            return self._short_cell()

        # go to
        m = re.fullmatch(rf'(?:go to|goto|jump to|move to|select|open)(?: cell)? {CELL_RE}', c)
        if m:
            row, col = int(m.group(2)), column_index_from_string(m.group(1).upper())
            if row > max(self._max_row(), 1) + 50:
                return 'That cell is far outside the data.'
            self.row, self.col = row, col
            return self._short_cell()
        m = re.fullmatch(r'(?:go to|goto|jump to|move to) row (\w+)', c)
        if m and _num(m.group(1)):
            n = _num(m.group(1))
            if n > self._max_row():
                return f'Row {n} does not exist. This sheet has {self._max_row()} rows.'
            self.row = n
            return f'Row {n}: {self._row_text(n)}.'
        m = re.fullmatch(r'(?:go to|goto|jump to|move to) (?:column|col) (\w+)', c)
        if m:
            col = self._parse_col(m.group(1))
            if col and col <= self._max_col():
                self.col = col
                return self._short_cell()
            return 'That column does not exist.'

        # relative movement
        if re.fullmatch(r'(next row|move down|go down|down|below|next line)', c):
            return self._move(drow=1)
        if re.fullmatch(r'(previous row|prior row|last row up|move up|go up|up|above|previous line)', c):
            return self._move(drow=-1)
        if re.fullmatch(r'(next column|move right|go right|right|next cell|tab)', c):
            return self._move(dcol=1)
        if re.fullmatch(r'(previous column|move left|go left|left|previous cell)', c):
            return self._move(dcol=-1)
        if re.fullmatch(r'(go to )?(the )?(top|home|start|first cell|beginning)( of (the )?sheet)?', c):
            self.row, self.col = 1, 1
            return self._short_cell()
        if re.fullmatch(r'(go to )?(the )?(last row|bottom|end)( of (the )?sheet)?', c):
            self.row = self._max_row()
            return self._short_cell()
        if re.fullmatch(r'(go to )?(the )?last column', c):
            self.col = self._max_col()
            return self._short_cell()

        # find
        m = re.fullmatch(r'(?:find|search for|search|locate|where is) (.+)', c)
        if m and not re.search(r'\b(sum|average|max|min|formula|chart|sheet)\b', m.group(1)):
            return self.find(m.group(1).strip('"\' '))

        return None
