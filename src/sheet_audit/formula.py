"""A small formula lexer: just enough to find references, calls, literals and errors.

It does not evaluate anything and does not build a syntax tree. It splits a formula
into tokens, knows which are cell/range references (with their sheet prefix), and can
shift or relativise references. String literals and quoted sheet names are never read
as references.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

MAX_ROW = 1_048_576
MAX_COL = 16_384

_ERRORS = r"\#REF!|\#DIV/0!|\#N/A|\#NAME\?|\#NULL!|\#NUM!|\#VALUE!|\#SPILL!|\#CALC!|\#GETTING_DATA"
_SHEET = r"(?:'(?:[^']|'')+'|\[\d+\](?:[^\W]|[._])*|[^\W\d][\w.]*(?::[^\W\d][\w.]*)?)"
_CELL = r"\$?[A-Za-z]{1,3}\$?\d+"
_COLS = r"\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}"
_ROWS = r"\$?\d+:\$?\d+"
_AREA = rf"(?:{_CELL}(?::{_CELL})?|{_COLS}|{_ROWS})"

_TOKEN = re.compile(
    rf"""
    (?P<str>"(?:[^"]|"")*")
  | (?P<err>{_ERRORS})
  | (?P<ext>\[\d+\]!(?P<extname>[A-Za-z_][\w.]*))
  | (?P<ref>(?:(?P<sheet>{_SHEET})!)?(?<![\w.$])(?P<area>{_AREA})(?![\w(.]))
  | (?P<sref>(?P<ssheet>{_SHEET})!(?P<sname>[A-Za-z_][\w.]*)(?![\w(]))
  | (?P<struct>[A-Za-z_][\w.]*\[(?:[^\[\]]|\[[^\]]*\])*\])
  | (?P<func>[A-Za-z_][\w.]*(?=\())
  | (?P<num>(?<![\w.])(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)
  | (?P<name>[A-Za-z_\\][\w.]*)
  | (?P<op>.)
    """,
    re.VERBOSE | re.DOTALL,
)

_PART = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_COLPART = re.compile(r"^(\$?)([A-Za-z]{1,3})$")
_ROWPART = re.compile(r"^(\$?)(\d+)$")


def col_to_index(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def index_to_col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


@dataclass(frozen=True)
class Area:
    """A rectangle, 1-based and inclusive. Whole columns/rows use the sheet limits."""

    r1: int
    c1: int
    r2: int
    c2: int

    def contains(self, r: int, c: int) -> bool:
        return self.r1 <= r <= self.r2 and self.c1 <= c <= self.c2

    @property
    def single(self) -> bool:
        return self.r1 == self.r2 and self.c1 == self.c2


@dataclass
class Tok:
    kind: str  # str err ext ref sref struct func num name op
    text: str
    start: int
    end: int
    sheet: str | None = None  # for ref: the sheet prefix as written, unquoted
    area: Area | None = None
    external: bool = False


def unquote_sheet(s: str) -> str:
    if s.startswith("'") and s.endswith("'"):
        s = s[1:-1].replace("''", "'")
    return s


def parse_area(text: str) -> Area | None:
    parts = text.split(":")
    if len(parts) == 1:
        m = _PART.match(parts[0])
        if not m:
            return None
        c, r = col_to_index(m.group(2)), int(m.group(4))
        if not (1 <= c <= MAX_COL and 1 <= r <= MAX_ROW):
            return None
        return Area(r, c, r, c)
    if len(parts) != 2:
        return None
    a, b = parts
    ma, mb = _PART.match(a), _PART.match(b)
    if ma and mb:
        c1, r1 = col_to_index(ma.group(2)), int(ma.group(4))
        c2, r2 = col_to_index(mb.group(2)), int(mb.group(4))
    else:
        ca, cb = _COLPART.match(a), _COLPART.match(b)
        ra, rb = _ROWPART.match(a), _ROWPART.match(b)
        if ca and cb:
            c1, c2 = col_to_index(ca.group(2)), col_to_index(cb.group(2))
            r1, r2 = 1, MAX_ROW
        elif ra and rb:
            r1, r2 = int(ra.group(2)), int(rb.group(2))
            c1, c2 = 1, MAX_COL
        else:
            return None
    if not (1 <= c1 <= MAX_COL and 1 <= c2 <= MAX_COL and 1 <= r1 <= MAX_ROW and 1 <= r2 <= MAX_ROW):
        return None
    return Area(min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))


def tokenize(formula: str) -> list[Tok]:
    """Tokens of a formula (a leading '=' is optional). Whitespace is kept as 'op'."""
    text = formula[1:] if formula.startswith("=") else formula
    out: list[Tok] = []
    for m in _TOKEN.finditer(text):
        if m.group("str") is not None:
            kind = "str"
        elif m.group("err") is not None:
            kind = "err"
        elif m.group("ext") is not None:
            out.append(Tok("ext", m.group(0), m.start(), m.end(), external=True))
            continue
        elif m.group("ref") is not None:
            area = parse_area(m.group("area"))
            if area is None:
                # e.g. column letters beyond XFD: treat as a plain name
                out.append(Tok("name", m.group(0), m.start(), m.end()))
                continue
            sheet = m.group("sheet")
            ext = bool(sheet and sheet.startswith("[")) or bool(sheet and sheet.startswith("'["))
            out.append(Tok("ref", m.group(0), m.start(), m.end(),
                           sheet=unquote_sheet(sheet) if sheet else None, area=area, external=ext))
            continue
        elif m.group("sref") is not None:
            sheet = m.group("ssheet")
            ext = sheet.startswith("[") or sheet.startswith("'[")
            out.append(Tok("sref", m.group(0), m.start(), m.end(), sheet=unquote_sheet(sheet),
                           external=ext))
            continue
        elif m.group("struct") is not None:
            kind = "struct"
        elif m.group("func") is not None:
            kind = "func"
        elif m.group("num") is not None:
            kind = "num"
        elif m.group("name") is not None:
            kind = "name"
        else:
            kind = "op"
        out.append(Tok(kind, m.group(0), m.start(), m.end()))
    return out


def _split_prefix(text: str) -> tuple[str, str]:
    head, bang, body = text.rpartition("!")
    return head + bang, body


def _shift_part(part: str, dr: int, dc: int, whole: str) -> str | None:
    m = _PART.match(part)
    if m:
        cabs, letters, rabs, digits = m.groups()
        c, r = col_to_index(letters), int(digits)
        if not cabs:
            c += dc
        if not rabs:
            r += dr
        if not (1 <= c <= MAX_COL and 1 <= r <= MAX_ROW):
            return None
        return f"{cabs}{index_to_col(c)}{rabs}{r}"
    m = _COLPART.match(part)
    if m and whole == "col":
        cabs, letters = m.groups()
        c = col_to_index(letters) + (0 if cabs else dc)
        return None if not 1 <= c <= MAX_COL else f"{cabs}{index_to_col(c)}"
    m = _ROWPART.match(part)
    if m and whole == "row":
        rabs, digits = m.groups()
        r = int(digits) + (0 if rabs else dr)
        return None if not 1 <= r <= MAX_ROW else f"{rabs}{r}"
    return part


def translate(formula: str, dr: int, dc: int) -> str:
    """Move a formula by (dr, dc) the way copy-paste does: relative parts shift, $ parts stay."""
    lead = "=" if formula.startswith("=") else ""
    text = formula[len(lead):]
    out, pos = [], 0
    for t in tokenize(formula):
        if t.kind != "ref":
            continue
        prefix, body = _split_prefix(t.text)
        parts = body.split(":")
        whole = "col" if len(parts) == 2 and _COLPART.match(parts[0]) else "row" if len(parts) == 2 and _ROWPART.match(parts[0]) else ""
        new = [_shift_part(p, dr, dc, whole) for p in parts]
        out.append(text[pos:t.start])
        out.append(prefix + (":".join(new) if None not in new else "#REF!"))
        pos = t.end
    out.append(text[pos:])
    return lead + "".join(out)


def relativize(formula: str, row: int, col: int) -> str:
    """Rewrite references as offsets from the host cell (R1C1 style), so equal patterns compare equal."""
    text = formula[1:] if formula.startswith("=") else formula
    out, pos = [], 0
    for t in tokenize(formula):
        if t.kind != "ref":
            continue
        prefix, body = _split_prefix(t.text)
        pieces = []
        for p in body.split(":"):
            m = _PART.match(p)
            if m:
                cabs, letters, rabs, digits = m.groups()
                c, r = col_to_index(letters), int(digits)
                pieces.append(("R%d" % r if rabs else "R[%d]" % (r - row)) + ("C%d" % c if cabs else "C[%d]" % (c - col)))
                continue
            m = _COLPART.match(p)
            if m:
                cabs, letters = m.groups()
                c = col_to_index(letters)
                pieces.append("C%d" % c if cabs else "C[%d]" % (c - col))
                continue
            m = _ROWPART.match(p)
            if m:
                rabs, digits = m.groups()
                r = int(digits)
                pieces.append("R%d" % r if rabs else "R[%d]" % (r - row))
        out.append(text[pos:t.start])
        out.append(prefix + ":".join(pieces))
        pos = t.end
    out.append(text[pos:])
    return "".join(out)


def split_args(toks: list[Tok], open_index: int) -> tuple[list[list[Tok]], int]:
    """Given the index of the '(' token after a function name, return its arguments and the index of ')'."""
    depth, args, cur = 0, [], []
    i = open_index
    while i < len(toks):
        t = toks[i]
        if t.kind == "op" and t.text in "({":
            depth += 1
            if depth > 1:
                cur.append(t)
        elif t.kind == "op" and t.text in ")}":
            depth -= 1
            if depth == 0:
                args.append(cur)
                return args, i
            cur.append(t)
        elif t.kind == "op" and t.text in ",;" and depth == 1:
            args.append(cur)
            cur = []
        else:
            cur.append(t)
        i += 1
    args.append(cur)
    return args, len(toks) - 1


def calls(toks: list[Tok]):
    """Yield (name, args, index, end) for every function call, including nested ones."""
    for i, t in enumerate(toks):
        if t.kind == "func" and i + 1 < len(toks) and toks[i + 1].text == "(":
            args, end = split_args(toks, i + 1)
            if len(args) == 1 and not [a for a in args[0] if a.text.strip()]:
                args = []
            yield t.text, args, i, end


# ---- structured references (Table1[Qty], Table1[[#This Row],[Qty]], Table1[#All]) ------

_ITEM = re.compile(r"\[((?:'.|[^\]'])*)\]")
_SPECIALS = {"#all", "#data", "#headers", "#totals", "#this row"}


def _unescape(name: str) -> str:
    return re.sub(r"'(.)", r"\1", name).strip()


def struct_parts(text: str) -> tuple[str, list[str], list[tuple[str, str]]] | None:
    """Split `Table[...]` into (table name, special items, column spans [(first, last)]).
    None if the text is not a structured reference this reader understands."""
    i = text.find("[")
    if i <= 0 or not text.endswith("]"):
        return None
    table, inner = text[:i], text[i + 1:-1]
    if inner.strip() == "":
        return table, [], []
    if not inner.lstrip().startswith("["):
        inner = "[" + inner + "]"  # Table1[Qty] / Table1[#All]: one item without inner brackets
    specials: list[str] = []
    spans: list[tuple[str, str]] = []
    pos = 0
    pending: str | None = None
    rest = inner.strip()
    while pos < len(rest):
        m = _ITEM.match(rest, pos)
        if not m:
            return None
        item = _unescape(m.group(1))
        pos = m.end()
        sep = rest[pos:pos + 1]
        if item.lower() in _SPECIALS:
            if pending is not None:
                return None
            specials.append(item.lower())
        elif pending is not None:
            spans.append((pending, item))
            pending = None
        elif sep == ":":
            pending = item
        else:
            spans.append((item, item))
        if sep in (",", ":"):
            pos += 1
            while pos < len(rest) and rest[pos] == " ":
                pos += 1
        elif pos != len(rest):
            return None
    if pending is not None:
        return None
    return table, specials, spans


def struct_area(table, text: str, row: int | None = None) -> Area | None:
    """The cells a structured reference covers in `table` (an xlsx.Table), or None when it cannot be
    resolved (unknown column, #This Row outside the table's data rows, malformed text)."""
    parts = struct_parts(text)
    if parts is None:
        return None
    _name, specials, spans = parts
    a = table.area
    first_data = a.r1 + table.header_rows
    last_data = a.r2 - table.totals_rows
    rows: list[tuple[int, int]] = []
    for sp in specials or ["#data"]:
        if sp == "#all":
            rows.append((a.r1, a.r2))
        elif sp == "#data":
            rows.append((first_data, last_data))
        elif sp == "#headers":
            if table.header_rows:
                rows.append((a.r1, first_data - 1))
        elif sp == "#totals":
            if table.totals_rows:
                rows.append((last_data + 1, a.r2))
        elif sp == "#this row":
            if row is None or not first_data <= row <= last_data:
                return None
            rows.append((row, row))
    if not rows:
        return None
    r1, r2 = min(r for r, _ in rows), max(r for _, r in rows)
    if r1 > r2:
        return None
    lower = [c.lower() for c in table.columns]
    if spans:
        idx = []
        for first, last in spans:
            if first.lower() not in lower or last.lower() not in lower:
                return None
            idx += [lower.index(first.lower()), lower.index(last.lower())]
        c1, c2 = a.c1 + min(idx), a.c1 + max(idx)
    else:
        c1, c2 = a.c1, a.c2
    return Area(r1, c1, r2, c2)
