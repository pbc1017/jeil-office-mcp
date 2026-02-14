---
description: Convert documents to PDF or merge/split PDFs (PDF 변환)
argument-hint: [file path, 'merge', or 'split']
---

# PDF Conversion (PDF 변환)

Convert Excel files to PDF, merge multiple PDFs, split, or extract pages.

## Instructions

1. Determine the operation from `$ARGUMENTS`:
   - **Excel file path (.xlsx)**: Use `sheets_to_pdf` from jeil-excel to convert
   - **'merge'**: Ask for PDF file paths or directory, use `merge_pdfs`
   - **'split'**: Ask for PDF file path, use `split_pdf`
   - **PDF file path**: Use `get_pdf_info` to show info, ask what to do
   - **No arguments**: Ask the user what they want to do

2. For Excel to PDF:
   - Ask which sheets to include (or all)
   - Use `sheets_to_pdf` tool
   - Report output file path and size

3. For merging:
   - Use `search_pdfs` to find files if a directory is given
   - Confirm order with the user
   - Use `merge_pdfs` or `merge_pdfs_ordered`

4. For splitting:
   - Use `split_pdf` for individual pages
   - Or `extract_pages` for specific page numbers

5. Report the output file path when done.
