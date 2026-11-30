"""Write small .xlsx files by hand (standard library only) so tests do not need a spreadsheet library."""

from __future__ import annotations

import zipfile
from xml.sax.saxutils import escape

from sheet_audit.formula import index_to_col
import re

_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
_ADDR = re.compile(r"^([A-Z]+)(\d+)$")


def _cell(addr: str, v) -> str:
    """v: number, str (text), '=formula', ('=formula', cached) or ('=shared', 'si', 'master formula or empty', ref)."""
    if isinstance(v, tuple):
        f, cached = v[0], v[1]
        t, val = "", ""
        if isinstance(cached, str) and cached.startswith("#"):
            t, val = ' t="e"', cached
        elif isinstance(cached, str):
            t, val = ' t="str"', cached
        elif cached is not None:
            val = repr(cached)
        return f'<c r="{addr}"{t}><f>{escape(f[1:])}</f><v>{escape(val)}</v></c>'
    if isinstance(v, str) and v.startswith("="):
        return f'<c r="{addr}"><f>{escape(v[1:])}</f></c>'
    if isinstance(v, str):
        return f'<c r="{addr}" t="inlineStr"><is><t>{escape(v)}</t></is></c>'
    if isinstance(v, bool):
        return f'<c r="{addr}" t="b"><v>{int(v)}</v></c>'
    return f'<c r="{addr}"><v>{v}</v></c>'


def write(path, sheets: dict, names: dict | None = None, hidden: dict | None = None, iterate: bool = False,
          external: list[str] | None = None, raw_cells: dict | None = None, hidden_rows: dict | None = None,
          tables: dict | None = None):
    """sheets: {sheet name: {"A1": value, ...}}; names: {name: ref text}; hidden: {sheet: state};
    tables: {sheet name: [(table name, "A1:C5", [column names], header rows, totals rows)]}."""
    hidden = hidden or {}
    ct = ['<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>']
    wbrels = []
    sheet_tags = []
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for i, (name, cells) in enumerate(sheets.items(), 1):
            rows: dict[int, list] = {}
            for a, v in cells.items():
                m = _ADDR.match(a)
                rows.setdefault(int(m.group(2)), []).append((a, v))
            body = []
            from sheet_audit.formula import col_to_index
            for r in sorted(rows):
                cs = "".join(_cell(a, v) for a, v in sorted(rows[r], key=lambda t: col_to_index(_ADDR.match(t[0]).group(1))))
                hid = ' hidden="1"' if r in (hidden_rows or {}).get(name, ()) else ""
                body.append(f'<row r="{r}"{hid}>{cs}</row>')
            raw = (raw_cells or {}).get(name, "")
            parts = ""
            trels = []
            for k, (tname, ref, cols, hdr, tot) in enumerate((tables or {}).get(name, []), 1):
                tid = f"{i}{k}"
                tc = "".join(f'<tableColumn id="{j}" name="{escape(c, {chr(34): "&quot;"})}"/>' for j, c in enumerate(cols, 1))
                z.writestr(f"xl/tables/table{tid}.xml", f'<?xml version="1.0"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                           f'id="{tid}" name="{tname}" displayName="{tname}" ref="{ref}" headerRowCount="{hdr}" totalsRowCount="{tot}">'
                           f'<tableColumns count="{len(cols)}">{tc}</tableColumns></table>')
                ct.append(f'<Override PartName="/xl/tables/table{tid}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>')
                trels.append(f'<Relationship Id="rIdT{k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table{tid}.xml"/>')
                parts += f'<tablePart r:id="rIdT{k}"/>'
            if trels:
                z.writestr(f"xl/worksheets/_rels/sheet{i}.xml.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(trels)}</Relationships>')
                parts = f"<tableParts count=\"{len(trels)}\">{parts}</tableParts>"
            z.writestr(f"xl/worksheets/sheet{i}.xml", f'<?xml version="1.0"?><worksheet {_NS}><sheetData>{"".join(body)}{raw}</sheetData>{parts}</worksheet>')
            ct.append(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            wbrels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>')
            st = f' state="{hidden[name]}"' if name in hidden else ""
            sheet_tags.append(f'<sheet name="{escape(name, {chr(34): "&quot;"})}" sheetId="{i}"{st} r:id="rId{i}"/>')
        n = len(sheets)
        ext_tags = ""
        for k, target in enumerate(external or [], 1):
            rid = f"rId{n + k}"
            wbrels.append(f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink{k}.xml"/>')
            z.writestr(f"xl/externalLinks/externalLink{k}.xml", f'<?xml version="1.0"?><externalLink {_NS}><externalBook r:id="rId1"/></externalLink>')
            z.writestr(f"xl/externalLinks/_rels/externalLink{k}.xml.rels",
                       f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{escape(target)}" TargetMode="External"/></Relationships>')
            ext_tags += f'<externalReference r:id="{rid}"/>'
        dn = "".join(f'<definedName name="{k}">{escape(v)}</definedName>' for k, v in (names or {}).items())
        calc = '<calcPr iterate="1"/>' if iterate else ""
        z.writestr("xl/workbook.xml", f'<?xml version="1.0"?><workbook {_NS}><sheets>{"".join(sheet_tags)}</sheets>'
                   f'{"<externalReferences>" + ext_tags + "</externalReferences>" if ext_tags else ""}'
                   f'{"<definedNames>" + dn + "</definedNames>" if dn else ""}{calc}</workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(wbrels)}</Relationships>')
        z.writestr("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("[Content_Types].xml", "".join(ct) + "</Types>")
    return path
