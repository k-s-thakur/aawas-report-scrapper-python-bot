"""Formatted Excel (.xlsx) report exporter matching the reference sheet layout."""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from config import (
    EXCEL_HEADERS,
    KNOWN_BLOCKS,
    REPORT_TITLE,
    STATUS_FIELD_KEYS,
    block_to_sheet_name,
    normalize_block_name,
)
from storage import BeneficiaryRecord

# Visual styling matching the reference Google Sheet screenshot.
FONT_FAMILY = "Calibri"
HINDI_FONT_FAMILY = "Noto Sans Devanagari"

THIN_SIDE = Side(border_style="thin", color="000000")
CELL_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

HEADER_FILL = PatternFill(fill_type="solid", start_color="F3F4F6", end_color="F3F4F6")
TITLE_FILL = PatternFill(fill_type="solid", start_color="FFFFFF", end_color="FFFFFF")
RED_HIGHLIGHT_FILL = PatternFill(fill_type="solid", start_color="EA1D24", end_color="EA1D24")
SUMMARY_HEADER_FILL = PatternFill(fill_type="solid", start_color="1E3A8A", end_color="1E3A8A")
SUMMARY_TOTAL_FILL = PatternFill(fill_type="solid", start_color="E5E7EB", end_color="E5E7EB")

FONT_TITLE = Font(name=HINDI_FONT_FAMILY, size=14, bold=True, color="000000")
FONT_HEADER = Font(name=HINDI_FONT_FAMILY, size=10, bold=True, color="000000")
FONT_DATA = Font(name=FONT_FAMILY, size=10, color="000000")
FONT_YES = Font(name=FONT_FAMILY, size=10, bold=False, color="137333")
FONT_NO = Font(name=FONT_FAMILY, size=10, bold=False, color="C5221F")
FONT_REMARK = Font(name=HINDI_FONT_FAMILY, size=9, color="9A3412")
FONT_SUMMARY_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

COLUMN_WIDTHS: dict[int, float] = {
    1: 8,   # Sr. NO.
    2: 14,  # BLOCK NAME
    3: 17,  # Gram Panchayat
    4: 15,  # Reg ID
    5: 17,  # Beneficiary Name
    6: 17,  # Father's Name
    7: 10,  # Category
    8: 15,  # Geo Tagged
    9: 28,  # Job Card No. Mapped & Verified
    10: 15, # Aadhaar Seeding
    11: 18, # Aadhaar Matched With VBGRAMG
    12: 18, # Aadhaar Not Duplicate With PMAYG
    13: 18, # Aadhaar Not Duplicate With PMAY-U
    14: 15, # e-KYC Done
    15: 15, # AI Validation
}


def _apply_status_style(cell, value: str) -> None:
    low = str(value or "").strip().lower()
    if low == "yes":
        cell.value = "Yes"
        cell.font = FONT_YES
        cell.alignment = ALIGN_RIGHT
    elif low == "no":
        cell.value = "No"
        cell.font = FONT_NO
        cell.alignment = ALIGN_RIGHT
    else:
        cell.value = value
        cell.font = FONT_REMARK if value else FONT_DATA
        cell.alignment = ALIGN_LEFT


def _populate_beneficiary_sheet(
    ws: Worksheet,
    records: list[BeneficiaryRecord],
    title: str = REPORT_TITLE,
) -> None:
    total_cols = len(EXCEL_HEADERS)
    last_col_letter = get_column_letter(total_cols)

    # Row 1: blank spacing
    ws.row_dimensions[1].height = 10

    # Row 2: merged report title
    ws.merge_cells(f"A2:{last_col_letter}2")
    title_cell = ws["A2"]
    title_cell.value = title
    title_cell.font = FONT_TITLE
    title_cell.fill = TITLE_FILL
    title_cell.alignment = ALIGN_CENTER
    ws.row_dimensions[2].height = 28

    # Row 3: subtle spacer row
    ws.row_dimensions[3].height = 8

    # Row 4: column headers
    ws.row_dimensions[4].height = 76
    for col_idx, header in enumerate(EXCEL_HEADERS, start=1):
        cell = ws.cell(row=4, column=col_idx, value=header)
        cell.font = FONT_HEADER
        cell.fill = HEADER_FILL
        cell.alignment = ALIGN_CENTER
        cell.border = CELL_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = COLUMN_WIDTHS.get(col_idx, 15)

    # Rows 5+: beneficiary data
    for idx, rec in enumerate(records, start=1):
        row_num = 4 + idx
        ws.row_dimensions[row_num].height = 26

        static_vals = [
            idx,
            normalize_block_name(rec.block_name),
            rec.gram_panchayat,
            rec.reg_id,
            rec.beneficiary_name,
            rec.father_name,
            rec.category,
        ]
        for col_idx, val in enumerate(static_vals, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.font = FONT_DATA
            cell.border = CELL_BORDER
            cell.alignment = ALIGN_RIGHT if col_idx == 1 else ALIGN_LEFT
            if col_idx == 4 and rec.is_ready_except_aadhaar_seeding():
                cell.fill = RED_HIGHLIGHT_FILL

        for offset, status_key in enumerate(STATUS_FIELD_KEYS):
            col_idx = 8 + offset
            cell = ws.cell(row=row_num, column=col_idx)
            cell.border = CELL_BORDER
            _apply_status_style(cell, str(getattr(rec, status_key, "") or ""))

    last_row = max(4, 4 + len(records))
    ws.auto_filter.ref = f"A4:{last_col_letter}{last_row}"
    ws.freeze_panes = "E5"
    ws.views.sheetView[0].showGridLines = True

    # Print layout: landscape, fit all columns on one page wide.
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _populate_summary_sheet(
    ws: Worksheet,
    block_sheets: list[tuple[str, str]],
) -> None:
    """Create Summary Report tab with live Excel formulas referencing block sheets."""
    headers = [
        "Sr. No.",
        "Block Name",
        "Total Beneficiaries",
        "ST",
        "SC",
        "Geo Tagged (Yes)",
        "Job Card Mapped (Yes)",
        "Aadhaar Seeding (Yes)",
        "Aadhaar Seeding (No)",
        "Aadhaar Matched VBGRAMG (Yes)",
        "Not Dup PMAYG (Yes)",
        "Not Dup PMAY-U (Yes)",
        "e-KYC Done (Yes)",
        "AI Validation (Yes)",
        "Ready Except Aadhaar Seeding",
    ]
    last_col_letter = get_column_letter(len(headers))

    ws.merge_cells(f"A1:{last_col_letter}1")
    t = ws["A1"]
    t.value = f"{REPORT_TITLE} — Summary Report"
    t.font = FONT_TITLE
    t.alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 30

    ws.row_dimensions[2].height = 10
    ws.row_dimensions[3].height = 46

    for col_idx, header in enumerate(headers, start=1):
        c = ws.cell(row=3, column=col_idx, value=header)
        c.font = FONT_SUMMARY_HEADER
        c.fill = SUMMARY_HEADER_FILL
        c.alignment = ALIGN_CENTER
        c.border = CELL_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = 14 if col_idx > 2 else (8 if col_idx == 1 else 16)

    first_data_row = 4
    for i, (block_name, sheet_name) in enumerate(block_sheets, start=1):
        r = first_data_row + i - 1
        ws.row_dimensions[r].height = 24
        q = f"'{sheet_name}'"

        formulas = [
            i,
            block_name,
            f"=COUNTA({q}!D5:D50000)",
            f'=COUNTIF({q}!G5:G50000,"ST")',
            f'=COUNTIF({q}!G5:G50000,"SC")',
            f'=COUNTIF({q}!H5:H50000,"Yes")',
            f'=COUNTIF({q}!I5:I50000,"Yes")',
            f'=COUNTIF({q}!J5:J50000,"Yes")',
            f'=COUNTIF({q}!J5:J50000,"No")',
            f'=COUNTIF({q}!K5:K50000,"Yes")',
            f'=COUNTIF({q}!L5:L50000,"Yes")',
            f'=COUNTIF({q}!M5:M50000,"Yes")',
            f'=COUNTIF({q}!N5:N50000,"Yes")',
            f'=COUNTIF({q}!O5:O50000,"Yes")',
            (
                f'=COUNTIFS({q}!H5:H50000,"Yes",{q}!I5:I50000,"Yes",'
                f'{q}!J5:J50000,"No",{q}!K5:K50000,"Yes",{q}!L5:L50000,"Yes",'
                f'{q}!M5:M50000,"Yes",{q}!N5:N50000,"Yes",{q}!O5:O50000,"Yes")'
            ),
        ]
        for col_idx, val in enumerate(formulas, start=1):
            c = ws.cell(row=r, column=col_idx, value=val)
            c.font = FONT_DATA
            c.border = CELL_BORDER
            c.alignment = ALIGN_LEFT if col_idx == 2 else ALIGN_CENTER

    # Total row
    total_row = first_data_row + len(block_sheets)
    ws.row_dimensions[total_row].height = 24
    ws.cell(row=total_row, column=1, value="").border = CELL_BORDER
    ws.cell(row=total_row, column=1).fill = SUMMARY_TOTAL_FILL

    label_cell = ws.cell(row=total_row, column=2, value="TOTAL")
    label_cell.font = FONT_BOLD
    label_cell.fill = SUMMARY_TOTAL_FILL
    label_cell.alignment = ALIGN_LEFT
    label_cell.border = CELL_BORDER

    for col_idx in range(3, len(headers) + 1):
        col_let = get_column_letter(col_idx)
        c = ws.cell(
            row=total_row,
            column=col_idx,
            value=f"=SUM({col_let}{first_data_row}:{col_let}{total_row - 1})"
            if block_sheets
            else 0,
        )
        c.font = FONT_BOLD
        c.fill = SUMMARY_TOTAL_FILL
        c.alignment = ALIGN_CENTER
        c.border = CELL_BORDER

    # Legend note
    note_row = total_row + 2
    ws.merge_cells(f"A{note_row}:{last_col_letter}{note_row}")
    note = ws.cell(
        row=note_row,
        column=1,
        value=(
            "Legend: Red-highlighted Reg ID cells on block sheets indicate beneficiaries "
            "where all checks are 'Yes' except Aadhaar Seeding ('No'). "
            "Excel sheet names are shortened to obey the 31-character Excel tab limit."
        ),
    )
    note.font = Font(name=FONT_FAMILY, size=9, italic=True, color="4B5563")
    note.alignment = ALIGN_LEFT
    ws.row_dimensions[note_row].height = 24

    ws.freeze_panes = "C4"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1


def _ordered_blocks(grouped: dict[str, list[BeneficiaryRecord]]) -> list[str]:
    ordered: list[str] = []
    for known in KNOWN_BLOCKS:
        ordered.append(known)
    for extra in sorted(grouped.keys()):
        if extra not in ordered:
            ordered.append(extra)
    return ordered


def export_master_workbook(
    records_by_block: dict[str, list[BeneficiaryRecord]],
    output_path: Path,
) -> Path:
    """Write the combined multi-sheet Excel workbook (Summary + one tab per block)."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    summary_ws = wb.active
    summary_ws.title = "Summary Report"

    blocks = _ordered_blocks(records_by_block)
    block_sheets: list[tuple[str, str]] = []
    for block in blocks:
        sheet_name = block_to_sheet_name(block)
        ws = wb.create_sheet(title=sheet_name)
        _populate_beneficiary_sheet(ws, records_by_block.get(block, []))
        block_sheets.append((block, sheet_name))

    _populate_summary_sheet(summary_ws, block_sheets)

    # Atomic-style write via temp file to avoid corrupting output if interrupted.
    tmp_path = output_path.with_suffix(".tmp.xlsx")
    wb.save(tmp_path)
    tmp_path.replace(output_path)
    return output_path


def export_per_block_workbooks(
    records_by_block: dict[str, list[BeneficiaryRecord]],
    output_dir: Path,
) -> list[Path]:
    """Export one standalone formatted Excel workbook per block."""
    output_dir.mkdir(parents=True, exist_ok=True)
    paths: list[Path] = []
    for block in _ordered_blocks(records_by_block):
        records = records_by_block.get(block, [])
        if not records:
            continue
        wb = Workbook()
        ws = wb.active
        ws.title = block_to_sheet_name(block)
        _populate_beneficiary_sheet(ws, records)
        path = output_dir / f"{block}_Sanction_Report.xlsx"
        tmp_path = path.with_suffix(".tmp.xlsx")
        wb.save(tmp_path)
        tmp_path.replace(path)
        paths.append(path)
    return paths


def export_per_gp_workbooks(
    records_by_block: dict[str, list[BeneficiaryRecord]],
    output_dir: Path,
) -> list[Path]:
    """Export one standalone formatted Excel workbook per Gram Panchayat."""
    paths: list[Path] = []
    for block, records in sorted(records_by_block.items()):
        by_gp: dict[str, list[BeneficiaryRecord]] = {}
        for rec in records:
            by_gp.setdefault(rec.gram_panchayat.strip() or "Unknown_GP", []).append(rec)
        block_dir = output_dir / block
        block_dir.mkdir(parents=True, exist_ok=True)
        for gp, gp_records in sorted(by_gp.items()):
            safe_gp = "".join(ch if ch.isalnum() or ch in (" ", "_", "-") else "_" for ch in gp).strip()
            wb = Workbook()
            ws = wb.active
            ws.title = block_to_sheet_name(block)
            _populate_beneficiary_sheet(ws, gp_records)
            path = block_dir / f"{safe_gp}_Sanction_Report.xlsx"
            tmp_path = path.with_suffix(".tmp.xlsx")
            wb.save(tmp_path)
            tmp_path.replace(path)
            paths.append(path)
    return paths
