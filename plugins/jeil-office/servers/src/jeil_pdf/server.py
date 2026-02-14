"""Jeil PDF MCP Server — 10 tools for PDF manipulation."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from fastmcp import FastMCP

mcp = FastMCP("Jeil PDF Server")


def _ok(msg: str, **kw: Any) -> dict:
    return {"success": True, "message": msg, **kw}


def _err(e: Exception) -> dict:
    return {"success": False, "message": str(e)}


@mcp.tool()
def get_pdf_info(file_path: str) -> dict:
    """Get information about a PDF file (page count, metadata, size).

    Args:
        file_path: Path to the PDF file
    """
    try:
        from pypdf import PdfReader

        p = Path(file_path)
        reader = PdfReader(str(p))
        meta = reader.metadata
        return _ok(
            "PDF info retrieved",
            file_path=str(p),
            page_count=len(reader.pages),
            file_size=p.stat().st_size,
            metadata={
                "title": meta.title if meta else None,
                "author": meta.author if meta else None,
                "subject": meta.subject if meta else None,
                "creator": meta.creator if meta else None,
            },
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def merge_pdfs(input_paths: list[str], output_path: str) -> dict:
    """Merge multiple PDF files into a single PDF.

    Args:
        input_paths: List of paths to PDF files to merge (in order)
        output_path: Path for the merged output PDF
    """
    try:
        from pypdf import PdfWriter

        writer = PdfWriter()
        for pdf_path in input_paths:
            writer.append(str(pdf_path))
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "wb") as f:
            writer.write(f)
        writer.close()
        return _ok(
            f"Merged {len(input_paths)} PDFs",
            output_path=output_path,
            file_count=len(input_paths),
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def extract_pages(
    input_path: str, output_path: str, pages: list[int]
) -> dict:
    """Extract specific pages from a PDF file.

    Args:
        input_path: Path to the source PDF
        output_path: Path for the extracted pages PDF
        pages: List of page numbers to extract (1-based)
    """
    try:
        from pypdf import PdfReader, PdfWriter

        reader = PdfReader(input_path)
        writer = PdfWriter()
        for page_num in pages:
            idx = page_num - 1
            if 0 <= idx < len(reader.pages):
                writer.add_page(reader.pages[idx])
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "wb") as f:
            writer.write(f)
        writer.close()
        return _ok(
            f"Extracted {len(pages)} pages",
            output_path=output_path,
            page_count=len(pages),
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def split_pdf(input_path: str, output_dir: str) -> dict:
    """Split a PDF into individual single-page PDFs.

    Args:
        input_path: Path to the source PDF
        output_dir: Directory to save individual page PDFs
    """
    try:
        from pypdf import PdfReader, PdfWriter

        reader = PdfReader(input_path)
        out = Path(output_dir)
        out.mkdir(parents=True, exist_ok=True)
        stem = Path(input_path).stem
        files: list[str] = []
        for i, page in enumerate(reader.pages, 1):
            writer = PdfWriter()
            writer.add_page(page)
            fpath = out / f"{stem}_page{i}.pdf"
            with open(fpath, "wb") as f:
                writer.write(f)
            writer.close()
            files.append(str(fpath))
        return _ok(
            f"Split into {len(files)} pages",
            output_dir=output_dir,
            files=files,
            page_count=len(files),
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def rotate_pages(
    input_path: str, output_path: str, pages: list[int], angle: int = 90
) -> dict:
    """Rotate specific pages in a PDF.

    Args:
        input_path: Path to the source PDF
        output_path: Path for the output PDF
        pages: List of page numbers to rotate (1-based)
        angle: Rotation angle (90, 180, or 270 degrees)
    """
    try:
        from pypdf import PdfReader, PdfWriter

        reader = PdfReader(input_path)
        writer = PdfWriter()
        pages_set = set(pages)
        for i, page in enumerate(reader.pages, 1):
            if i in pages_set:
                page.rotate(angle)
            writer.add_page(page)
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "wb") as f:
            writer.write(f)
        writer.close()
        return _ok(
            f"Rotated {len(pages)} pages by {angle}°",
            output_path=output_path,
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def search_pdfs(
    directory: str, pattern: str = "*.pdf", recursive: bool = True
) -> dict:
    """Search for PDF files in a directory.

    Args:
        directory: Directory to search in
        pattern: Filename pattern (default '*.pdf')
        recursive: Search subdirectories
    """
    try:
        d = Path(directory)
        if recursive:
            files = sorted(d.rglob(pattern))
        else:
            files = sorted(d.glob(pattern))
        results = [
            {"path": str(f), "name": f.name, "size": f.stat().st_size}
            for f in files
            if f.is_file()
        ]
        return _ok(f"Found {len(results)} PDF files", files=results, count=len(results))
    except Exception as e:
        return _err(e)


@mcp.tool()
def extract_text(file_path: str, pages: list[int] | None = None) -> dict:
    """Extract text from PDF pages.

    Args:
        file_path: Path to the PDF file
        pages: Optional list of page numbers (1-based). All pages if None.
    """
    try:
        from pypdf import PdfReader

        reader = PdfReader(file_path)
        texts: list[dict[str, Any]] = []
        for i, page in enumerate(reader.pages, 1):
            if pages and i not in pages:
                continue
            texts.append({"page": i, "text": page.extract_text() or ""})
        return _ok(f"Text extracted from {len(texts)} pages", pages=texts)
    except Exception as e:
        return _err(e)


@mcp.tool()
def compress_pdf(input_path: str, output_path: str) -> dict:
    """Compress a PDF to reduce file size.

    Args:
        input_path: Path to the source PDF
        output_path: Path for the compressed PDF
    """
    try:
        from pypdf import PdfReader, PdfWriter

        reader = PdfReader(input_path)
        writer = PdfWriter()
        for page in reader.pages:
            page.compress_content_streams()
            writer.add_page(page)
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "wb") as f:
            writer.write(f)
        writer.close()
        original = Path(input_path).stat().st_size
        compressed = Path(output_path).stat().st_size
        return _ok(
            f"Compressed: {original} → {compressed} bytes",
            original_size=original,
            compressed_size=compressed,
            reduction_pct=round((1 - compressed / original) * 100, 1) if original else 0,
        )
    except Exception as e:
        return _err(e)


@mcp.tool()
def add_watermark(
    input_path: str,
    output_path: str,
    text: str,
    pages: list[int] | None = None,
) -> dict:
    """Add a text watermark to PDF pages.

    Creates a semi-transparent diagonal text watermark.

    Args:
        input_path: Path to the source PDF
        output_path: Path for the watermarked PDF
        text: Watermark text
        pages: Optional list of page numbers (1-based). All pages if None.
    """
    try:
        import io

        from pypdf import PdfReader, PdfWriter
        from reportlab.lib.pagesizes import A4  # type: ignore[import-untyped]
        from reportlab.pdfgen import canvas  # type: ignore[import-untyped]

        # Create watermark PDF in memory
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=A4)
        c.setFont("Helvetica", 60)
        c.setFillAlpha(0.15)
        c.translate(A4[0] / 2, A4[1] / 2)
        c.rotate(45)
        c.drawCentredString(0, 0, text)
        c.save()
        buf.seek(0)
        watermark = PdfReader(buf).pages[0]

        reader = PdfReader(input_path)
        writer = PdfWriter()
        pages_set = set(pages) if pages else None
        for i, page in enumerate(reader.pages, 1):
            if pages_set is None or i in pages_set:
                page.merge_page(watermark)
            writer.add_page(page)
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "wb") as f:
            writer.write(f)
        writer.close()
        return _ok(f"Watermark '{text}' added", output_path=output_path)
    except ImportError:
        return _err(ImportError("reportlab is required for watermarks: pip install reportlab"))
    except Exception as e:
        return _err(e)


@mcp.tool()
def merge_pdfs_ordered(
    directory: str, filename_order: list[str], output_path: str
) -> dict:
    """Merge PDFs from a directory in a specified filename order.

    Args:
        directory: Directory containing PDF files
        filename_order: List of filenames in desired merge order
        output_path: Path for the merged output PDF
    """
    try:
        from pypdf import PdfWriter

        d = Path(directory)
        writer = PdfWriter()
        merged: list[str] = []
        for name in filename_order:
            fpath = d / name
            if fpath.exists():
                writer.append(str(fpath))
                merged.append(name)
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)
        with open(output_path, "wb") as f:
            writer.write(f)
        writer.close()
        return _ok(
            f"Merged {len(merged)} PDFs in order",
            output_path=output_path,
            merged_files=merged,
        )
    except Exception as e:
        return _err(e)


# ── Entry Point ──────────────────────────────────────────────────────────

if __name__ == "__main__":
    mcp.run()
