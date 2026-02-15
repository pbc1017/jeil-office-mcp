"""Jeil Excel MCP Server — 28 tools for Excel automation."""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

from fastmcp import FastMCP

mcp = FastMCP("Jeil Excel Server")


# ── helpers ──────────────────────────────────────────────────────────────

def _load(path: str, read_only: bool = False):
    from openpyxl import load_workbook

    return load_workbook(path, read_only=read_only, data_only=False)


def _ok(msg: str, **kw: Any) -> dict:
    return {"success": True, "message": msg, **kw}


def _err(e: Exception) -> dict:
    return {"success": False, "message": str(e)}


def _iter_range(ws, range_ref: str):
    """Iterate cells in a range, handling both single-cell and multi-cell ranges."""
    cell_range = ws[range_ref]
    if not isinstance(cell_range, tuple):
        yield cell_range
        return
    for row in cell_range:
        if isinstance(row, tuple):
            yield from row
        else:
            yield row


# ── Workbook Operations ──────────────────────────────────────────────────

@mcp.tool()
def create_workbook(file_path: str) -> dict:
    """Create a new Excel workbook (.xlsx).

    Args:
        file_path: Path where the workbook will be created (must end with .xlsx)
    """
    try:
        from openpyxl import Workbook

        p = Path(file_path)
        if p.suffix.lower() != ".xlsx":
            return _err(ValueError("File must end with .xlsx"))
        p.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        wb.save(str(p))
        wb.close()
        return _ok(f"Workbook created at {p}", file_path=str(p))
    except Exception as e:
        return _err(e)


@mcp.tool()
def get_workbook_info(file_path: str) -> dict:
    """Get information about an Excel workbook (sheets, size, etc.).

    Args:
        file_path: Path to the Excel workbook
    """
    try:
        p = Path(file_path)
        wb = _load(str(p), read_only=True)
        info = {
            "success": True,
            "file_path": str(p),
            "sheets": wb.sheetnames,
            "sheet_count": len(wb.sheetnames),
            "file_size": p.stat().st_size,
        }
        wb.close()
        return info
    except Exception as e:
        return _err(e)


@mcp.tool()
def list_sheets(file_path: str) -> dict:
    """List all worksheet names in a workbook.

    Args:
        file_path: Path to the Excel workbook
    """
    try:
        wb = _load(file_path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return _ok("Sheets listed", sheets=names, count=len(names))
    except Exception as e:
        return _err(e)


# ── Sheet Operations ─────────────────────────────────────────────────────

@mcp.tool()
def create_sheet(workbook_path: str, sheet_name: str, index: int | None = None) -> dict:
    """Create a new worksheet in the workbook.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name for the new worksheet
        index: Optional position to insert the sheet (0-based)
    """
    try:
        wb = _load(workbook_path)
        wb.create_sheet(sheet_name, index)
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Sheet '{sheet_name}' created", sheet_name=sheet_name)
    except Exception as e:
        return _err(e)


@mcp.tool()
def delete_sheet(workbook_path: str, sheet_name: str) -> dict:
    """Delete a worksheet from the workbook.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet to delete
    """
    try:
        wb = _load(workbook_path)
        if len(wb.sheetnames) <= 1:
            wb.close()
            return _err(ValueError("Cannot delete the last sheet"))
        del wb[sheet_name]
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Sheet '{sheet_name}' deleted", sheet_name=sheet_name)
    except Exception as e:
        return _err(e)


@mcp.tool()
def rename_sheet(workbook_path: str, old_name: str, new_name: str) -> dict:
    """Rename a worksheet.

    Args:
        workbook_path: Path to the Excel workbook
        old_name: Current name of the worksheet
        new_name: New name for the worksheet
    """
    try:
        wb = _load(workbook_path)
        wb[old_name].title = new_name
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Sheet renamed to '{new_name}'", sheet_name=new_name)
    except Exception as e:
        return _err(e)


@mcp.tool()
def copy_sheet(workbook_path: str, source_sheet: str, new_name: str) -> dict:
    """Copy a worksheet within the workbook.

    Args:
        workbook_path: Path to the Excel workbook
        source_sheet: Name of the worksheet to copy
        new_name: Name for the copied worksheet
    """
    try:
        wb = _load(workbook_path)
        src = wb[source_sheet]
        new_ws = wb.copy_worksheet(src)
        new_ws.title = new_name
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Sheet copied as '{new_name}'", sheet_name=new_name)
    except Exception as e:
        return _err(e)


# ── Cell Operations ──────────────────────────────────────────────────────

@mcp.tool()
def write_cell(workbook_path: str, sheet_name: str, cell: str, value: Any) -> dict:
    """Write a value to a specific cell.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        cell: Cell reference (e.g., 'A1', 'B10')
        value: Value to write (string, number, boolean)
    """
    try:
        wb = _load(workbook_path)
        wb[sheet_name][cell] = value
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Value written to {cell}", cell=cell, value=value)
    except Exception as e:
        return _err(e)


@mcp.tool()
def read_cell(workbook_path: str, sheet_name: str, cell: str) -> dict:
    """Read a value from a specific cell.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        cell: Cell reference (e.g., 'A1', 'B10')
    """
    try:
        wb = _load(workbook_path, read_only=True)
        val = wb[sheet_name][cell].value
        wb.close()
        return _ok(f"Read {cell}", cell=cell, value=val)
    except Exception as e:
        return _err(e)


@mcp.tool()
def write_range(
    workbook_path: str, sheet_name: str, start_cell: str, data: list[list[Any]]
) -> dict:
    """Write data to a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        start_cell: Top-left cell of the range (e.g., 'A1')
        data: 2D list of values [[row1_col1, row1_col2], [row2_col1, row2_col2], ...]
    """
    try:
        from openpyxl.utils import column_index_from_string, coordinate_from_string

        wb = _load(workbook_path)
        ws = wb[sheet_name]
        col_letter, start_row = coordinate_from_string(start_cell)
        start_col = column_index_from_string(col_letter)
        for r_idx, row in enumerate(data):
            for c_idx, val in enumerate(row):
                ws.cell(row=start_row + r_idx, column=start_col + c_idx, value=val)
        wb.save(workbook_path)
        wb.close()
        return _ok(
            f"Range written from {start_cell}",
            start_cell=start_cell,
            rows=len(data),
            cols=max((len(r) for r in data), default=0),
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def read_range(workbook_path: str, sheet_name: str, range_ref: str) -> dict:
    """Read data from a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range reference (e.g., 'A1:D10')
    """
    try:
        wb = _load(workbook_path, read_only=True)
        ws = wb[sheet_name]
        rows_data: list[list[Any]] = []
        cell_range = ws[range_ref]
        if not isinstance(cell_range, tuple):
            rows_data = [[cell_range.value]]
        else:
            for row in cell_range:
                if isinstance(row, tuple):
                    rows_data.append([c.value for c in row])
                else:
                    rows_data.append([row.value])
        wb.close()
        return _ok(
            f"Range read: {range_ref}",
            range=range_ref,
            rows=len(rows_data),
            cols=max((len(r) for r in rows_data), default=0),
            data=rows_data,
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def write_formula(workbook_path: str, sheet_name: str, cell: str, formula: str) -> dict:
    """Write a formula to a cell.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        cell: Cell reference (e.g., 'A1')
        formula: Excel formula (e.g., '=SUM(A1:A10)', '=B2*C2')
    """
    try:
        if not formula.startswith("="):
            formula = "=" + formula
        wb = _load(workbook_path)
        wb[sheet_name][cell] = formula
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Formula written to {cell}", cell=cell, formula=formula)
    except Exception as e:
        return _err(e)


# ── Formatting Operations ────────────────────────────────────────────────

@mcp.tool()
def format_font(
    workbook_path: str,
    sheet_name: str,
    range_ref: str,
    font_name: str | None = None,
    font_size: int | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: str | None = None,
    color: str | None = None,
) -> dict:
    """Apply font formatting to a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range to format (e.g., 'A1:B10')
        font_name: Font name (e.g., 'Arial', 'Malgun Gothic')
        font_size: Font size (8-72)
        bold: Bold text
        italic: Italic text
        underline: Underline style ('single' or 'double')
        color: Hex color code (e.g., 'FF0000' for red)
    """
    try:
        from openpyxl.styles import Font

        wb = _load(workbook_path)
        ws = wb[sheet_name]
        font_kwargs: dict[str, Any] = {}
        if font_name is not None:
            font_kwargs["name"] = font_name
        if font_size is not None:
            font_kwargs["size"] = font_size
        if bold is not None:
            font_kwargs["bold"] = bold
        if italic is not None:
            font_kwargs["italic"] = italic
        if underline is not None:
            font_kwargs["underline"] = underline
        if color is not None:
            font_kwargs["color"] = color
        font = Font(**font_kwargs)
        for cell_obj in _iter_range(ws, range_ref):
            cell_obj.font = font
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Font formatted: {range_ref}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def format_fill(
    workbook_path: str,
    sheet_name: str,
    range_ref: str,
    color: str,
    fill_type: str = "solid",
) -> dict:
    """Apply background color to a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range to format (e.g., 'A1:B10')
        color: Hex color code (e.g., 'FFFF00' for yellow)
        fill_type: Fill type ('solid' or 'pattern')
    """
    try:
        from openpyxl.styles import PatternFill

        wb = _load(workbook_path)
        ws = wb[sheet_name]
        fill = PatternFill(start_color=color, end_color=color, fill_type=fill_type)
        for cell_obj in _iter_range(ws, range_ref):
            cell_obj.fill = fill
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Fill applied: {range_ref}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def format_border(
    workbook_path: str,
    sheet_name: str,
    range_ref: str,
    style: str = "thin",
    color: str | None = None,
    sides: list[str] | None = None,
) -> dict:
    """Apply border formatting to a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range to format (e.g., 'A1:B10')
        style: Border style ('thin', 'medium', 'thick', 'double')
        color: Hex color code for border
        sides: Which sides (['top', 'bottom', 'left', 'right']). All by default.
    """
    try:
        from openpyxl.styles import Border, Side

        wb = _load(workbook_path)
        ws = wb[sheet_name]
        if sides is None:
            sides = ["top", "bottom", "left", "right"]
        side = Side(style=style, color=color)
        border = Border(
            top=side if "top" in sides else None,
            bottom=side if "bottom" in sides else None,
            left=side if "left" in sides else None,
            right=side if "right" in sides else None,
        )
        for cell_obj in _iter_range(ws, range_ref):
            cell_obj.border = border
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Border applied: {range_ref}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def format_alignment(
    workbook_path: str,
    sheet_name: str,
    range_ref: str,
    horizontal: str | None = None,
    vertical: str | None = None,
    wrap_text: bool | None = None,
    text_rotation: int | None = None,
) -> dict:
    """Apply alignment formatting to a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range to format (e.g., 'A1:B10')
        horizontal: Horizontal alignment ('left', 'center', 'right')
        vertical: Vertical alignment ('top', 'center', 'bottom')
        wrap_text: Enable text wrapping
        text_rotation: Text rotation angle (0-180)
    """
    try:
        from openpyxl.styles import Alignment

        wb = _load(workbook_path)
        ws = wb[sheet_name]
        kwargs: dict[str, Any] = {}
        if horizontal is not None:
            kwargs["horizontal"] = horizontal
        if vertical is not None:
            kwargs["vertical"] = vertical
        if wrap_text is not None:
            kwargs["wrap_text"] = wrap_text
        if text_rotation is not None:
            kwargs["text_rotation"] = text_rotation
        alignment = Alignment(**kwargs)
        for cell_obj in _iter_range(ws, range_ref):
            cell_obj.alignment = alignment
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Alignment applied: {range_ref}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def format_number(
    workbook_path: str, sheet_name: str, range_ref: str, format_string: str
) -> dict:
    """Apply number formatting to a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range to format (e.g., 'A1:B10')
        format_string: Excel number format (e.g., '#,##0', '0.00', '#,##0원', 'mm/dd/yyyy')
    """
    try:
        wb = _load(workbook_path)
        ws = wb[sheet_name]
        for cell_obj in _iter_range(ws, range_ref):
            cell_obj.number_format = format_string
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Number format applied: {range_ref}")
    except Exception as e:
        return _err(e)


# ── Layout / Structure Operations (NEW) ──────────────────────────────────

@mcp.tool()
def merge_cells(workbook_path: str, sheet_name: str, range_ref: str) -> dict:
    """Merge a range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range to merge (e.g., 'A1:D1')
    """
    try:
        wb = _load(workbook_path)
        wb[sheet_name].merge_cells(range_ref)
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Cells merged: {range_ref}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def unmerge_cells(workbook_path: str, sheet_name: str, range_ref: str) -> dict:
    """Unmerge a previously merged range of cells.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Range to unmerge (e.g., 'A1:D1')
    """
    try:
        wb = _load(workbook_path)
        wb[sheet_name].unmerge_cells(range_ref)
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Cells unmerged: {range_ref}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def set_column_width(workbook_path: str, sheet_name: str, column: str, width: float) -> dict:
    """Set the width of a column.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        column: Column letter (e.g., 'A', 'B', 'AA')
        width: Column width in character units (e.g., 15.0)
    """
    try:
        wb = _load(workbook_path)
        wb[sheet_name].column_dimensions[column].width = width
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Column {column} width set to {width}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def set_row_height(workbook_path: str, sheet_name: str, row: int, height: float) -> dict:
    """Set the height of a row.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        row: Row number (1-based)
        height: Row height in points (e.g., 20.0)
    """
    try:
        wb = _load(workbook_path)
        wb[sheet_name].row_dimensions[row].height = height
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Row {row} height set to {height}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def insert_image(
    workbook_path: str,
    sheet_name: str,
    cell: str,
    image_path: str,
    width_px: int | None = None,
    height_px: int | None = None,
) -> dict:
    """Insert an image into a worksheet, anchored to a cell.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        cell: Cell to anchor the image (e.g., 'B5')
        image_path: Path to the image file (PNG, JPEG, BMP, GIF)
        width_px: Optional image width in pixels
        height_px: Optional image height in pixels
    """
    try:
        from openpyxl.drawing.image import Image as XlImage

        if not Path(image_path).exists():
            return _err(FileNotFoundError(f"Image not found: {image_path}"))
        wb = _load(workbook_path)
        ws = wb[sheet_name]
        img = XlImage(image_path)
        if width_px is not None:
            img.width = width_px
        if height_px is not None:
            img.height = height_px
        ws.add_image(img, cell)
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Image inserted at {cell}", cell=cell, image_path=image_path)
    except Exception as e:
        return _err(e)


@mcp.tool()
def freeze_panes(workbook_path: str, sheet_name: str, cell: str) -> dict:
    """Freeze rows and columns above and to the left of the specified cell.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        cell: Cell below and right of frozen area (e.g., 'A2' freezes row 1)
    """
    try:
        wb = _load(workbook_path)
        wb[sheet_name].freeze_panes = cell
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Panes frozen at {cell}")
    except Exception as e:
        return _err(e)


@mcp.tool()
def set_print_area(workbook_path: str, sheet_name: str, range_ref: str) -> dict:
    """Set the print area for a worksheet.

    Args:
        workbook_path: Path to the Excel workbook
        sheet_name: Name of the worksheet
        range_ref: Print area range (e.g., 'A1:H50')
    """
    try:
        wb = _load(workbook_path)
        wb[sheet_name].print_area = range_ref
        wb.save(workbook_path)
        wb.close()
        return _ok(f"Print area set to {range_ref}")
    except Exception as e:
        return _err(e)


# ── Export Operations (NEW) ──────────────────────────────────────────────

@mcp.tool()
def sheets_to_pdf(
    workbook_path: str,
    output_path: str,
    sheet_names: list[str] | None = None,
) -> dict:
    """Convert Excel worksheet(s) to a single PDF file.

    On Windows with Excel installed, uses Excel COM for perfect fidelity.
    On macOS/Linux, uses LibreOffice headless mode.

    Args:
        workbook_path: Path to the Excel workbook
        output_path: Path for the output PDF file
        sheet_names: Optional list of sheet names to export. All sheets if None.
    """
    try:
        wb_path = str(Path(workbook_path).resolve())
        out_path = str(Path(output_path).resolve())
        Path(out_path).parent.mkdir(parents=True, exist_ok=True)

        if sys.platform == "win32":
            return _sheets_to_pdf_win32(wb_path, out_path, sheet_names)
        return _sheets_to_pdf_libreoffice(wb_path, out_path)
    except Exception as e:
        return _err(e)


def _sheets_to_pdf_win32(wb_path: str, out_path: str, sheet_names: list[str] | None) -> dict:
    """Windows: Use Excel COM automation for PDF export."""
    import win32com.client  # type: ignore[import-untyped]

    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        workbook = excel.Workbooks.Open(wb_path)
        if sheet_names:
            # First sheet must use Select(True) to replace selection,
            # subsequent sheets use Select(False) to add to selection.
            workbook.Sheets(sheet_names[0]).Select(True)
            for name in sheet_names[1:]:
                workbook.Sheets(name).Select(False)
        # ExportAsFixedFormat: 0 = PDF, exports selected sheets (or all if none selected)
        workbook.ExportAsFixedFormat(0, out_path)
        workbook.Close(False)
        return _ok(
            f"PDF exported to {out_path}",
            output_path=out_path,
            sheets=sheet_names or "all",
        )
    finally:
        excel.Quit()


def _sheets_to_pdf_libreoffice(wb_path: str, out_path: str) -> dict:
    """macOS/Linux: Use LibreOffice headless for PDF conversion."""
    import subprocess

    out_dir = str(Path(out_path).parent)
    result = subprocess.run(
        ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", out_dir, wb_path],
        capture_output=True,
        text=True,
        timeout=120,
    )
    if result.returncode != 0:
        return _err(RuntimeError(f"LibreOffice conversion failed: {result.stderr}"))
    # LibreOffice outputs to same filename with .pdf extension
    lo_output = Path(out_dir) / (Path(wb_path).stem + ".pdf")
    if str(lo_output) != out_path:
        lo_output.rename(out_path)
    return _ok(f"PDF exported to {out_path}", output_path=out_path)


# ── Entry Point ──────────────────────────────────────────────────────────

if __name__ == "__main__":
    mcp.run()
