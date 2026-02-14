---
description: Review an AutoCAD drawing file (도면 검토)
argument-hint: [path to DWG/DXF file]
---

# Drawing Review (도면 검토)

Review an AutoCAD drawing file and provide a structured summary.

## Instructions

1. Open the drawing file provided in `$ARGUMENTS` using `open_drawing`.
2. Get an overview:
   - `list_layers` — Report all layers, which are on/off/locked
   - `get_drawing_statistics` — Entity counts by type
3. Analyze text content:
   - `search_text` with common keywords (room names, labels)
   - Report all text annotations found
4. Check block references:
   - `get_block_references` — List all block insertions and their attributes
5. Present findings in a structured format:
   - Layer summary table
   - Entity statistics
   - Text content list
   - Block reference list
6. Ask if the user wants to:
   - Modify any text (`modify_text`)
   - Add annotations (`add_text_annotation`, `add_leader_with_text`)
   - Change entity layers or colors
   - Export to PDF or DXF
