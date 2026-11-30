"""Read an .xlsx with the standard library only: cells, formulas, cached values, names, links.

Only what the audit needs is read. Shared formulas are expanded so that every cell
carries its own formula text, as if each had been typed.
"""

from __future__ import annotations

import posixpath
import re
import zipfile
import zlib
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

from .formula import col_to_index, parse_area, translate, Area


class XlsxError(Exception):
    pass


MAX_PART = 1 << 30  # refuse a single part that expands past 1 GiB (zip bombs)


def _local(tag: str) -> str:
    return tag.rpartition("}")[2]


_ADDR = re.compile(r"^([A-Za-z]{1,3})(\d+)$")


@dataclass
class Cell:
    row: int
    col: int
    kind: str  # n s b e str blank
    value: object = None  # number, text, bool or error text
    formula: str | None = None
    array: bool = False
    text_format: bool = False  # cell style is Text ("@") or has a quote prefix


@dataclass
class Sheet:
    name: str
    state: str = "visible"
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[int] = field(default_factory=set)


@dataclass
class DefinedName:
    name: str
    text: str
    sheet: int | None = None  # index of the sheet it is local to
    hidden: bool = False


@dataclass
class Table:
    """An Excel table (ListObject): its range, header/totals rows and column names."""

    name: str
    sheet: int  # index into Workbook.sheets
    area: Area
    header_rows: int = 1
    totals_rows: int = 0
    columns: list[str] = field(default_factory=list)


@dataclass
class Workbook:
    path: str
    sheets: list[Sheet] = field(default_factory=list)
    names: list[DefinedName] = field(default_factory=list)
    external_links: list[str] = field(default_factory=list)
    iterative: bool = False  # <calcPr iterate="1">: circular references are allowed on purpose
    tables: list[Table] = field(default_factory=list)

    def table(self, name: str) -> Table | None:
        low = name.lower()
        return next((t for t in self.tables if t.name.lower() == low), None)

    def sheet(self, name: str) -> Sheet | None:
        low = name.lower()
        for s in self.sheets:
            if s.name.lower() == low:
                return s
        return None


def _resolve(base: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base), target))


def _rels(z: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    rel_path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
    if rel_path not in z.namelist():
        return {}
    out = {}
    for el in ET.fromstring(z.read(rel_path)):
        out[el.get("Id")] = (el.get("Target", ""), el.get("Type", ""), el.get("TargetMode", ""))
    return out


def _shared_strings(z: zipfile.ZipFile, part: str) -> list[str]:
    out = []
    for si in ET.fromstring(z.read(part)):
        if _local(si.tag) not in ("si", "sstItem"):  # a few old writers used sstItem
            continue
        parts = []
        for el in si.iter():
            if _local(el.tag) == "t":
                # skip phonetic runs
                parts.append(el.text or "")
        # phonetic text lives under rPh; remove it
        ph = ""
        for rph in si.iter():
            if _local(rph.tag) == "rPh":
                ph += "".join(t.text or "" for t in rph.iter() if _local(t.tag) == "t")
        text = "".join(parts)
        if ph and text.endswith(ph):
            text = text[: len(text) - len(ph)]
        out.append(text)
    return out


def _text_styles(z: zipfile.ZipFile, part: str | None) -> set[int]:
    """Indexes of cell formats that are Text (numFmtId 49) or carry a quote prefix."""
    if not part or part not in z.namelist():
        return set()
    out: set[int] = set()
    root = ET.fromstring(z.read(part))
    for el in root:
        if _local(el.tag) == "cellXfs":
            for i, xf in enumerate(el):
                if xf.get("numFmtId") == "49" or xf.get("quotePrefix") in ("1", "true"):
                    out.add(i)
    return out


def _parse_sheet(z: zipfile.ZipFile, part: str, sst: list[str], text_styles: set[int], sheet: Sheet) -> None:
    shared: dict[str, tuple[str, int, int]] = {}
    pending: list[tuple[Cell, str]] = []
    cur_row, cur_col = 0, 0
    for event, el in ET.iterparse(z.open(part), events=("start", "end")):
        tag = _local(el.tag)
        if event == "start":
            if tag == "row":  # r= may be left out: the row is then the one after the previous
                cur_row = int(el.get("r") or cur_row + 1)
                cur_col = 0
            continue
        if tag == "col" and el.get("hidden") in ("1", "true"):
            lo, hi = int(el.get("min", "0")), int(el.get("max", "0"))
            sheet.hidden_cols.update(range(lo, min(hi, lo + 20000) + 1))
        elif tag == "row":
            if el.get("hidden") in ("1", "true"):
                sheet.hidden_rows.add(cur_row)
            el.clear()
        elif tag == "c":
            m = _ADDR.match(el.get("r", ""))
            if m:
                col, row = col_to_index(m.group(1)), int(m.group(2))
            else:  # r= may be left out: the cell is then the one after the previous in its row
                col, row = cur_col + 1, cur_row
            cur_col = col
            if row < 1 or col < 1:
                continue
            t = el.get("t", "n")
            f_el = v_el = is_el = None
            for ch in el:
                n = _local(ch.tag)
                if n == "f":
                    f_el = ch
                elif n == "v":
                    v_el = ch
                elif n == "is":
                    is_el = ch
            raw = v_el.text if v_el is not None and v_el.text is not None else None
            kind, value = "blank", None
            if t == "s" and raw is not None:
                kind, value = "s", sst[int(raw)] if int(raw) < len(sst) else ""
            elif t == "inlineStr" and is_el is not None:
                kind, value = "s", "".join(x.text or "" for x in is_el.iter() if _local(x.tag) == "t")
            elif t == "str":
                kind, value = "str", raw or ""
            elif t == "b":
                kind, value = "b", raw == "1"
            elif t == "e":
                kind, value = "e", raw
            elif t == "d":
                kind, value = "s", raw
            elif raw not in (None, ""):
                try:
                    kind, value = "n", float(raw)
                except ValueError:
                    kind, value = "s", raw
            cell = Cell(row, col, kind, value, text_format=int(el.get("s", "-1")) in text_styles)
            if f_el is not None:
                ftype = f_el.get("t", "normal")
                text = f_el.text or ""
                if ftype == "shared":
                    si = f_el.get("si", "")
                    if text:
                        shared[si] = (text, row, col)
                        cell.formula = "=" + text
                    else:
                        pending.append((cell, si))
                elif ftype == "dataTable":
                    cell.formula = None
                else:
                    cell.formula = "=" + text if text else None
                    cell.array = ftype == "array"
            sheet.cells[(row, col)] = cell
            el.clear()
    for cell, si in pending:
        if si in shared:
            text, r0, c0 = shared[si]
            cell.formula = translate("=" + text, cell.row - r0, cell.col - c0)


_XHHHH = re.compile(r"_x([0-9A-Fa-f]{4})_")


def _unescape_x(text: str) -> str:
    """OOXML writes characters that XML cannot hold as _xHHHH_ (a line break in a header is _x000a_)."""
    return _XHHHH.sub(lambda m: chr(int(m.group(1), 16)), text)


def _tables(z: zipfile.ZipFile, sheet_part: str, sheet_index: int, names: list[str]) -> list[Table]:
    """Tables attached to a sheet through its relationships. A table part that cannot be read is skipped."""
    out = []
    for target, ty, _mode in _rels(z, sheet_part).values():
        if not ty.endswith("/table"):
            continue
        part = _resolve(sheet_part, target)
        if part not in names:
            continue
        try:
            root = ET.fromstring(z.read(part))
        except ET.ParseError:
            continue
        area = parse_area((root.get("ref") or "").replace("$", ""))
        name = root.get("displayName") or root.get("name")
        if area is None or not name:
            continue
        try:
            header = int(root.get("headerRowCount", "1"))
            totals = int(root.get("totalsRowCount", "0"))
        except ValueError:
            continue
        cols = []
        for el in root:
            if _local(el.tag) == "tableColumns":
                cols = [_unescape_x(c.get("name", "")) for c in el if _local(c.tag) == "tableColumn"]
        out.append(Table(name, sheet_index, area, header, totals, cols))
    return out


def load(path: str) -> Workbook:
    try:
        return _load(path)
    except XlsxError:
        raise
    except (ET.ParseError, zipfile.BadZipFile, KeyError, ValueError, IndexError, NotImplementedError, RuntimeError, OSError, EOFError, zlib.error) as e:
        raise XlsxError(f"{path}: cannot be read ({e.__class__.__name__}: {str(e)[:120]})") from e


def _load(path: str) -> Workbook:
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, FileNotFoundError, IsADirectoryError, PermissionError) as e:
        raise XlsxError(f"{path}: not a readable .xlsx ({e.__class__.__name__}: {e})") from e
    with z:
        names = z.namelist()
        if len(set(names)) != len(names):
            raise XlsxError(f"{path}: the zip contains the same part name twice; readers disagree about which one counts, so it is refused")
        for info in z.infolist():
            if info.file_size > MAX_PART:
                raise XlsxError(f"{path}: part {info.filename} expands to {info.file_size // 2**20} MiB; refusing to read it")
        if "[Content_Types].xml" not in names:
            raise XlsxError(f"{path}: not an OOXML package (no [Content_Types].xml)")
        if any(n.startswith("xl/encrypted") for n in names) or "EncryptedPackage" in names:
            raise XlsxError(f"{path}: the workbook is encrypted")
        wb_part = "xl/workbook.xml"
        if "_rels/.rels" in names:
            for el in ET.fromstring(z.read("_rels/.rels")):
                if el.get("Type", "").endswith("/officeDocument"):
                    wb_part = el.get("Target", "").lstrip("/")
        if wb_part not in names:
            raise XlsxError(f"{path}: no workbook part ({wb_part})")
        rels = _rels(z, wb_part)
        sst_part = next((_resolve(wb_part, t) for t, ty, _m in rels.values() if ty.endswith("/sharedStrings")), None)
        sty_part = next((_resolve(wb_part, t) for t, ty, _m in rels.values() if ty.endswith("/styles")), None)
        sst = _shared_strings(z, sst_part) if sst_part and sst_part in names else []
        text_styles = _text_styles(z, sty_part)
        wb = Workbook(path)
        root = ET.fromstring(z.read(wb_part))
        sheet_parts: list[tuple[Sheet, str]] = []
        for el in root:
            n = _local(el.tag)
            if n == "sheets":
                for s in el:
                    rid = next((v for k, v in s.attrib.items() if _local(k) == "id"), None)
                    target = rels.get(rid, ("", "", ""))[0]
                    sh = Sheet(s.get("name", "?"), s.get("state", "visible"))
                    wb.sheets.append(sh)
                    if target:
                        sheet_parts.append((sh, _resolve(wb_part, target)))
            elif n == "calcPr":
                wb.iterative = el.get("iterate") in ("1", "true")
            elif n == "definedNames":
                for d in el:
                    ls = d.get("localSheetId")
                    wb.names.append(DefinedName(d.get("name", ""), d.text or "", int(ls) if ls is not None else None,
                                                d.get("hidden") in ("1", "true")))
        for sh, part in sheet_parts:
            if part in names:
                try:
                    _parse_sheet(z, part, sst, text_styles, sh)
                except ET.ParseError as e:
                    raise XlsxError(f"{path}: sheet '{sh.name}' is not valid XML ({e})") from e
                wb.tables += _tables(z, part, wb.sheets.index(sh), names)
        for rid, (target, ty, mode) in rels.items():
            if ty.endswith("/externalLink"):
                part = _resolve(wb_part, target)
                link = part
                erels = _rels(z, part) if part in names else {}
                for t2, ty2, mode2 in erels.values():
                    link = t2
                wb.external_links.append(link)
        return wb
