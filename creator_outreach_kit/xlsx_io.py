"""Minimal .xlsx reader/writer using only the standard library.

An .xlsx file is a zip of XML parts. We only need flat tables (one
sheet, header row + data rows), so this module implements just that:
reading shared/inline strings and numbers, writing a styled sheet
with a frozen header row, autofilter and sensible column widths.
No third-party dependency (no openpyxl) is required.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _column_index(cell_ref: str) -> int:
    letters = re.match(r"[A-Z]+", cell_ref)
    index = 0
    for ch in letters.group() if letters else "":
        index = index * 26 + (ord(ch) - ord("A") + 1)
    return index - 1


def _column_letter(index: int) -> str:
    letters = ""
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        letters = chr(ord("A") + rem) + letters
    return letters


def _parse_sheet(root, shared: list[str]) -> list[list[str]]:
    table: list[list[str]] = []
    for row in root.iter(f"{{{_NS['m']}}}row"):
        cells: list[str] = []
        for cell in row.findall("m:c", _NS):
            idx = _column_index(cell.get("r", ""))
            while len(cells) <= idx:
                cells.append("")
            cell_type = cell.get("t", "")
            if cell_type == "inlineStr":
                value = "".join(t.text or "" for t in cell.iter(f"{{{_NS['m']}}}t"))
            else:
                v = cell.find("m:v", _NS)
                raw = v.text if v is not None and v.text is not None else ""
                if cell_type == "s" and raw:
                    value = shared[int(raw)]
                else:
                    value = raw
            cells[idx] = value.strip()
        if any(cells):
            table.append(cells)

    return table


def _table_to_rows(table: list[list[str]]) -> list[dict[str, str]]:
    if not table:
        return []
    headers = table[0]
    return [
        {headers[i]: (row[i] if i < len(row) else "") for i in range(len(headers)) if headers[i]}
        for row in table[1:]
    ]


def read_xlsx_sheets(path: str | Path) -> dict[str, list[dict[str, str]]]:
    """Read every sheet of an .xlsx file: {sheet name: row dicts}."""
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(path) as zf:
        names = zf.namelist()
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", _NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{_NS['m']}}}t")))
        targets: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            for rel in rels.findall(f"{{{rel_ns}}}Relationship"):
                target = rel.get("Target", "").lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                targets[rel.get("Id", "")] = target
        sheets: dict[str, list[dict[str, str]]] = {}
        if "xl/workbook.xml" in names:
            workbook = ET.fromstring(zf.read("xl/workbook.xml"))
            for sheet in workbook.iter(f"{{{_NS['m']}}}sheet"):
                name = sheet.get("name", "Sheet")
                target = targets.get(sheet.get(f"{{{r_ns}}}id", ""), "")
                if target in names:
                    sheets[name] = _table_to_rows(
                        _parse_sheet(ET.fromstring(zf.read(target)), shared)
                    )
        if not sheets:
            files = sorted(n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
            if not files:
                raise ValueError("这个 Excel 文件里找不到工作表。")
            for i, f in enumerate(files, 1):
                sheets[f"Sheet{i}"] = _table_to_rows(
                    _parse_sheet(ET.fromstring(zf.read(f)), shared)
                )
    return sheets


def read_xlsx_rows(path: str | Path) -> list[dict[str, str]]:
    """Read the first sheet of an .xlsx file as a list of row dicts."""
    sheets = read_xlsx_sheets(path)
    return next(iter(sheets.values())) if sheets else []


def _cell_xml(row_idx: int, col_idx: int, value) -> str:
    ref = f"{_column_letter(col_idx)}{row_idx + 1}"
    style = ' s="1"' if row_idx == 0 else ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style}><v>{value}</v></c>'
    text = escape(str(value if value is not None else ""))
    return f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">{text}</t></is></c>'


def _sheet_xml(headers: list[str], rows: list[list]) -> str:
    all_rows = [headers, *rows]
    widths = []
    for col in range(len(headers)):
        longest = max((len(str(r[col])) if col < len(r) else 0) for r in all_rows)
        widths.append(min(max(longest * 2 + 2, 10), 42))
    cols_xml = "".join(
        f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(widths)
    )
    rows_xml = "".join(
        f'<row r="{r + 1}">{"".join(_cell_xml(r, c, v) for c, v in enumerate(row))}</row>'
        for r, row in enumerate(all_rows)
    )
    last_ref = f"{_column_letter(len(headers) - 1)}{len(all_rows)}"
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<cols>{cols_xml}</cols>"
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        "</sheetView></sheetViews>"
        f"<sheetData>{rows_xml}</sheetData>"
        f'<autoFilter ref="A1:{last_ref}"/>'
        "</worksheet>"
    )


def write_workbook(path: str | Path, sheets: dict[str, tuple[list[str], list[list]]]) -> None:
    """Write one or more flat tables to .xlsx (bold frozen header, autofilter)."""
    if not sheets:
        raise ValueError("至少需要一个工作表。")
    sheet_names = list(sheets)
    sheets_xml = "".join(
        f'<sheet name="{escape(name[:31])}" sheetId="{i}" r:id="rId{i}"/>'
        for i, name in enumerate(sheet_names, 1)
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{sheets_xml}</sheets>"
        "</workbook>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )
    sheet_overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, len(sheet_names) + 1)
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + sheet_overrides
        + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    sheet_rels = "".join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheet_names) + 1)
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + sheet_rels
        + f'<Relationship Id="rId{len(sheet_names) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        for i, name in enumerate(sheet_names, 1):
            headers, rows = sheets[name]
            zf.writestr(f"xl/worksheets/sheet{i}.xml", _sheet_xml(headers, rows))
        zf.writestr("xl/styles.xml", styles_xml)


def write_xlsx(path: str | Path, headers: list[str], rows: list[list], sheet_name: str = "达人清单") -> None:
    """Write a single flat table to .xlsx."""
    write_workbook(path, {sheet_name: (headers, rows)})
