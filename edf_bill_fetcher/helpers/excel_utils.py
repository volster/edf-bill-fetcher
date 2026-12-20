"""Excel cell primitives and helpers used across the evidence workbook.

Includes:

- Cell primitives: ``hcell``, ``text``, ``num``, ``money``, ``section_hdr``
- Column-width and formula-injection guards
- Text-warning suppression queue + post-save ``<ignoredErrors>`` injection
- SAP row index map builder
- PDF hyperlink cell helper

All functions are openpyxl-based; they have no internal cross-dependencies
with ``date_utils.py``, ``formatting.py``, or ``pdf_utils.py``.
"""

from __future__ import annotations

import json
import math
import os
import re
import tempfile
import xml.etree.ElementTree as ET  # nosec B405 -- parses only this process's own just-written xlsx (see _sheet_title_by_xml_path), never an uploaded file
import zipfile
from typing import Any

import openpyxl
import openpyxl.cell
import openpyxl.worksheet.hyperlink
import openpyxl.worksheet.worksheet
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill

# CELL_BORDER moved to edf_bill_fetcher.helpers.theme.  Re-export
# here so existing call sites that import it from excel_utils keep working
# for compatibility with existing imports.
from edf_bill_fetcher.helpers.theme import CELL_BORDER  # noqa: E402,F401

_TEXT_SUPPRESSION_QUEUE: dict[str, list[tuple[str, int, int]]] = {}


def hcell(ws: Any, row: int, col: int, value: Any, bg: str = "FE5716") -> Any:
    """Header cell helper — bold white text on coloured fill."""
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
    c.fill = PatternFill("solid", start_color=bg)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = CELL_BORDER
    return c


def text(
    ws: Any,
    r: int,
    c: int,
    val: Any,
    bold: bool = False,
    fill_hex: str | None = None,
    wrap: bool = False,
    align: str = "left",
    color: str = "000000",
) -> Any:
    """Text cell with formula-injection guard.

    External text (PDF/PST/email)
    can start with ``=``, ``+``, ``-`` or ``@`` and Excel will silently
    evaluate the cell as a formula. We coerce non-strings via ``str()``
    and prefix a leading ``=``, ``+``, ``-`` or ``@`` with an apostrophe.
    """
    safe_val: str
    if val is None:
        safe_val = ""
    else:
        safe_val = str(val)
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

        safe_val = ILLEGAL_CHARACTERS_RE.sub("", safe_val)
        if safe_val and safe_val[0] in "+-=@":
            safe_val = "'" + safe_val
    cell = ws.cell(row=r, column=c, value=safe_val)
    cell.data_type = "s"
    cell.font = Font(name="Calibri", size=10, bold=bold, color=color)
    cell.border = CELL_BORDER
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fill_hex:
        cell.fill = PatternFill("solid", start_color=fill_hex)
    return cell


def num(
    ws: Any,
    r: int,
    c: int,
    val: Any,
    fmt: str = "#,##0",
    bold: bool = False,
    fill_hex: str | None = None,
) -> Any:
    """Numeric cell helper."""
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = Font(name="Calibri", size=10, bold=bold)
    cell.border = CELL_BORDER
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if fill_hex:
        cell.fill = PatternFill("solid", start_color=fill_hex)
    return cell


def money(
    ws: Any, r: int, c: int, val: Any, bold: bool = False, fill_hex: str | None = None
) -> Any:
    """Money-formatted cell (£#,##0.00)."""
    cell = ws.cell(row=r, column=c, value=val)
    cell.font = Font(name="Calibri", size=10, bold=bold)
    cell.border = CELL_BORDER
    cell.number_format = "£#,##0.00"
    cell.alignment = Alignment(horizontal="right", vertical="center")
    if fill_hex:
        cell.fill = PatternFill("solid", start_color=fill_hex)
    return cell


def section_hdr(ws: Any, r: int, label: str, ncols: int = 3, bg: str = "10367A") -> None:
    """Write a section header spanning ncols columns at row r."""
    for c in range(1, ncols + 1):
        cell = ws.cell(row=r, column=c, value=label if c == 1 else "")
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", start_color=bg)
        cell.border = CELL_BORDER
        cell.alignment = Alignment(horizontal="left", vertical="center")


def set_column_widths_from_spec(
    ws: openpyxl.worksheet.worksheet.Worksheet, widths: dict[str, float]
) -> None:
    """Apply column-width pins from a ``{col_letter: width}`` dict."""
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width


def suppress_text_warning(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    col_letter: str,
    start_row: int,
    end_row: int,
) -> None:
    """Queue a text-ID suppression for a column/row range to be injected after save."""
    key = ws.title
    _TEXT_SUPPRESSION_QUEUE.setdefault(key, []).append((col_letter, start_row, end_row))


def _sheet_title_by_xml_path(zin: zipfile.ZipFile) -> dict[str, str]:
    """Map ``xl/worksheets/sheetN.xml`` paths to their sheet titles.

    Worksheet XML parts carry no title of their own; the mapping lives in
    ``xl/workbook.xml`` (``<sheet name="..." r:id="..."/>``) joined with
    ``xl/_rels/workbook.xml.rels`` (``rId`` -> ``Target``).  Returns an
    empty dict when either part is missing or unparseable.
    """
    try:
        # nosec B314 (both lines): this process's own just-written xlsx, never an uploaded file.
        workbook = ET.fromstring(zin.read("xl/workbook.xml"))  # nosec B314
        rels = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))  # nosec B314
    except (KeyError, ET.ParseError):
        return {}

    rid_to_target: dict[str, str] = {}
    for rel in rels:
        if not rel.tag.endswith("}Relationship") and rel.tag != "Relationship":
            continue
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target")
        if rid and target:
            target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            rid_to_target[rid] = target

    title_by_path: dict[str, str] = {}
    for sheet in workbook.iter():
        if not sheet.tag.endswith("}sheet") and sheet.tag != "sheet":
            continue
        name = sheet.attrib.get("name")
        rid = sheet.attrib.get(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        )
        if name and rid and rid in rid_to_target:
            title_by_path[rid_to_target[rid]] = name
    return title_by_path


def suppress_text_warnings_post_save(output_path: str) -> None:
    """Post-save zip injection for ``<ignoredErrors>`` blocks.

    openpyxl 3.1.5 silently drops ``ws.ignored_errors`` on save, but
    the round-trip through a reopen-and-re-inject approach persists.
    """
    tmp = tempfile.NamedTemporaryFile(
        suffix=".xlsx", delete=False, dir=os.path.dirname(output_path) or "."
    )
    tmp.close()
    try:
        with zipfile.ZipFile(output_path, "r") as zin:
            title_by_path = _sheet_title_by_xml_path(zin)
            with zipfile.ZipFile(tmp.name, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item)
                    if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(
                        ".xml"
                    ):
                        xml = data.decode("utf-8")
                        sheet_title = title_by_path.get(item.filename)
                        suppressions = (
                            _TEXT_SUPPRESSION_QUEUE.get(sheet_title) if sheet_title else None
                        )
                        if suppressions:
                            children = []
                            for col_letter, start_row, end_row in suppressions:
                                sqref = f"{col_letter}{start_row}:{col_letter}{end_row}"
                                children.append(
                                    f'<ignoredError sqref="{sqref}" numberStoredAsText="1"/>'
                                )
                            existing = re.findall(r"<ignoredErrors>(.*?)</ignoredErrors>", xml)
                            xml = re.sub(r"<ignoredErrors>.*?</ignoredErrors>", "", xml)
                            block = (
                                "<ignoredErrors>"
                                + "".join(existing + children)
                                + "</ignoredErrors>"
                            )
                            # Worksheet schema places ignoredErrors before drawing,
                            # controls and tableParts, rather than after every element.
                            following = re.search(
                                r"<(?:smartTags|drawing|drawingHF|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|</worksheet>",
                                xml,
                            )
                            if following is None:
                                raise ValueError("Malformed worksheet XML")
                            xml = xml[: following.start()] + block + xml[following.start() :]
                        data = xml.encode("utf-8")
                    zout.writestr(item, data)
        os.replace(tmp.name, output_path)
        _TEXT_SUPPRESSION_QUEUE.clear()
    finally:
        if os.path.exists(tmp.name):
            os.unlink(tmp.name)


def build_sap_row_index_map(sap_financial: list[dict]) -> dict[int, int]:
    """Return a map from ``id(sap_row)`` -> Excel row on SAP Financial Transactions.

    The SAP Financial Transactions sheet writes the header at row 3
    and the first data row at row 4.
    """
    out: dict[int, int] = {}
    for i, r in enumerate(sap_financial):
        out[id(r)] = 4 + i
    return out


def build_evidence_index(df: pd.DataFrame, header_row_offset: int = 1) -> dict[str, int]:
    """Map match-key signatures to the Excel row on the Evidence Report."""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return {}
    index: dict[str, int] = {}
    ambiguous: set[str] = set()

    def add(key: str, row_no: int) -> None:
        if key in index:
            ambiguous.add(key)
        else:
            index[key] = row_no

    rows_iter = df.iterrows()
    for i, (_, r) in enumerate(rows_iter):
        row_no = header_row_offset + 1 + i  # Excel row (header row + i + 1)
        inv = r.get("Invoice #", "")
        if isinstance(inv, str) and inv and inv != "N/A":
            key = f"inv:{inv}"
            add(key, row_no)
        amt = r.get("Amount (£)", "")
        pf = pd.to_datetime(r.get("Period From"), dayfirst=True, errors="coerce")
        pt = pd.to_datetime(r.get("Period To"), dayfirst=True, errors="coerce")
        if pd.isna(pf) or pd.isna(pt):
            continue
        try:
            amt_f = float(amt)
        except (TypeError, ValueError):
            continue
        days = str((pt - pf).days)
        add(f"amt_days:{amt_f:.2f}|{days}", row_no)
    return {key: value for key, value in index.items() if key not in ambiguous}


def matching_evidence_row(evidence_df: pd.DataFrame | None, row: dict) -> tuple[int, dict] | None:
    """Find a unique compatible occurrence, never joining missing placeholders."""
    from edf_bill_fetcher.helpers.identity import account_key
    from edf_bill_fetcher.processors.preparation import identity

    if evidence_df is None or evidence_df.empty:
        return None
    candidates = []
    source_id = identity(row.get("Source ID"))
    invoice = identity(row.get("Invoice #"))
    for pos, candidate in enumerate(evidence_df.to_dict("records"), 2):
        if source_id:
            if source_id != identity(candidate.get("Source ID")):
                continue
            source_row = identity(row.get("Source Row"))
            other_row = identity(candidate.get("Source Row"))
            if source_row and source_row != other_row:
                try:
                    if float(source_row) != float(other_row):
                        continue
                except ValueError:
                    continue
        elif not invoice or invoice != identity(candidate.get("Invoice #")):
            continue
        if any(
            identity(row.get(key))
            and identity(candidate.get(key))
            and str(row[key]).casefold() != str(candidate[key]).casefold()
            for key in ("Meter", "Fuel", "Register")
        ):
            continue
        account = account_key(identity(row.get("Account")))
        other = account_key(identity(candidate.get("Account")))
        if account and other and account != other:
            continue
        if invoice and identity(candidate.get("Invoice #")) != invoice:
            continue
        candidates.append((pos, candidate))
    return candidates[0] if len(candidates) == 1 else None


def evidence_report_hyperlink_cell(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    col: int,
    evidence_df: pd.DataFrame | None,
    invoice_number: str,
) -> None:
    """Emit a ``→`` hyperlink cell at (``row``, ``col``) jumping to the matching row on EDF Evidence Report.

    ``None``/empty invoice numbers are skipped. Display is a right-arrow
    glyph; tooltip carries the invoice number for accessibility.
    """
    from edf_bill_fetcher.processors.preparation import identity

    if not identity(invoice_number):
        return
    target_row = None
    if evidence_df is not None and not evidence_df.empty and "Invoice #" in evidence_df.columns:
        matches = evidence_df[evidence_df["Invoice #"].astype(str) == str(invoice_number)]
        if len(matches) == 1:
            target_row = evidence_df.index.get_loc(matches.index[0]) + 2
    if target_row is not None:
        cell = ws.cell(row=row, column=col, value="\u2192")
        cell.hyperlink = openpyxl.worksheet.hyperlink.Hyperlink(
            ref=cell.coordinate,
            location=f"'EDF Evidence Report'!A{target_row}",
            display="\u2192",
            tooltip=f"Jump to EDF Evidence Report!A{target_row}",
        )
        cell.font = Font(name="Calibri", size=10, color="0000FF", underline="single")


def pdf_hyperlink_cell(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    col: int,
    relative_path: str,
    tooltip: str | None = None,
    display: str | None = None,
) -> None:
    """Emit a cell hyperlinking to a local file via a relative path.

    ``relative_path`` (e.g. ``evidence_files/T78701920034.pdf``) becomes a
    ``file://`` link when Excel opens the workbook.  Display defaults to the
    basename.  Textual leads that would otherwise auto-promote to a formula
    (``=``/``+``/``-``/``@``) are apostrophe-guarded and pinned to
    ``data_type="s"``.
    """
    if not relative_path:
        return
    display = display or os.path.basename(relative_path)
    cell = ws.cell(row=row, column=col, value=display)
    if display and display[0] in "+-=@":
        cell.value = "'" + display
        cell.data_type = "s"
    cell.hyperlink = openpyxl.worksheet.hyperlink.Hyperlink(
        ref=cell.coordinate,
        target=relative_path,
        display=display,
        tooltip=tooltip or relative_path,
    )
    cell.font = Font(name="Calibri", size=10, color="0000FF", underline="single")


__all__ = [
    "hcell",
    "text",
    "num",
    "money",
    "section_hdr",
    "set_column_widths_from_spec",
    "suppress_text_warning",
    "suppress_text_warnings_post_save",
    "build_sap_row_index_map",
    "evidence_report_hyperlink_cell",
    "pdf_hyperlink_cell",
    "CELL_BORDER",
]


def literal_cell(ws, row, column, value=None):
    """Write external values as data; strings can never become Excel formulas.

    Belt-and-braces, matching ``text()``: the ``data_type`` pin alone is
    not always honoured (some readers, including LibreOffice, can still
    auto-evaluate a leading ``=``/``+``/``-``/``@``), so a leading special
    character also gets an apostrophe prefix.
    """
    if isinstance(value, (dict, list, tuple, set)):
        value = json.dumps(value, default=str, ensure_ascii=False)
    if isinstance(value, float) and not math.isfinite(value):
        value = None
    if isinstance(value, str):
        from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

        value = ILLEGAL_CHARACTERS_RE.sub("", value)
        if value and value[0] in "+-=@":
            value = "'" + value
    cell = ws.cell(row=row, column=column, value=value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell
