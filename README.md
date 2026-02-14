# jeil-office-mcp

Construction company (제일환경) office automation plugin for Claude Code.

## Features

| Server | Tools | Description |
|--------|-------|-------------|
| **jeil-excel** | 28 | Excel: create, edit, format, images, merge cells, PDF export |
| **jeil-cad** | 18 | AutoCAD/DXF: read layers/entities, modify text, annotations, export |
| **jeil-pdf** | 10 | PDF: merge, split, extract, compress, watermark |

### Slash Commands

- `/jeil-office:estimate` — Create a construction estimate (견적서)
- `/jeil-office:drawing-review` — Review an AutoCAD drawing (도면 검토)
- `/jeil-office:pdf-convert` — Convert to PDF, merge, split

### Skills

- **estimate-creation** — Korean construction estimate formatting
- **drawing-review** — AutoCAD drawing analysis workflow
- **pdf-conversion** — PDF manipulation workflows

## Installation

```bash
# Add marketplace
/plugin marketplace add pbc1017/jeil-office-mcp

# Install plugin
/plugin install jeil-office@jeil-office-mcp
```

## Requirements

- Python 3.11+
- **Excel/PDF tools**: Work on all platforms (openpyxl, pypdf)
- **AutoCAD DXF**: Works on all platforms (ezdxf)
- **AutoCAD DWG**: Requires Windows + AutoCAD installed (pywin32)
- **Excel-to-PDF**: Windows uses Excel COM; macOS/Linux needs LibreOffice

## Development

```bash
cd plugins/jeil-office/servers
uv sync
uv run jeil-excel    # Start Excel server
uv run jeil-cad      # Start CAD server
uv run jeil-pdf      # Start PDF server
```

## License

MIT
