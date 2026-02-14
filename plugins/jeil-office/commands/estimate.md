---
description: Create a construction estimate/quote (견적서) in Excel with optional images
argument-hint: [project name or description]
---

# Create Estimate (견적서)

Create a professional construction estimate document in Excel.

## Instructions

1. If the user provided `$ARGUMENTS`, use it as the project name/description.
2. Ask the user for:
   - Client name (발주처)
   - Date (작성일)
   - Items: name, specification, unit, quantity, unit price
   - Whether to include product/material images
3. Create an Excel workbook using the **jeil-excel** MCP tools:
   - Merge cells for the header area (company name, document title)
   - Set up columns: No (번호), Item (품명), Spec (규격), Unit (단위), Qty (수량), Unit Price (단가), Amount (금액), Notes (비고)
   - Apply Korean Won formatting: `#,##0원` for price columns
   - Add formulas: Amount = Qty × Unit Price, Subtotal (소계), VAT 10% (부가세), Total (합계)
   - Apply borders (thin) to all data cells
   - Bold headers with center alignment
   - Freeze the header row
   - Set print area
4. If images are requested:
   - Ask for the folder path (local or Dropbox sync folder)
   - Use Claude Code's Glob tool to list available images
   - Use `insert_image` to place them in appropriate cells
   - Adjust row height to fit images
5. Save and report the file path.
