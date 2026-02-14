# jeil-office-mcp 구현 계획

## Context

제일환경(건설회사) 사무 업무 자동화를 위한 Claude Code Plugin Marketplace.
Excel 견적서(이미지 포함), AutoCAD 도면 검토/수정, PDF 변환/병합을 커버.
GitHub 레포 하나로 스킬+MCP 서버를 번들링하여 다른 PC에 `/plugin install` 한 줄로 배포.

**파일시스템 접근**: 로컬 폴더/Dropbox는 Claude Code 내장 도구(Read, Glob, Bash)로 직접 접근. 별도 MCP 불필요.

## 레포 구조

```
jeil-office-mcp/
├── .claude-plugin/
│   └── marketplace.json              # 마켓플레이스 정의
├── plugins/
│   └── jeil-office/
│       ├── .claude-plugin/plugin.json
│       ├── .mcp.json                 # MCP 서버 3개 등록
│       ├── commands/
│       │   ├── estimate.md           # /jeil-office:estimate (견적서)
│       │   ├── drawing-review.md     # /jeil-office:drawing-review (도면검토)
│       │   └── pdf-convert.md        # /jeil-office:pdf-convert (PDF변환)
│       ├── skills/
│       │   ├── estimate-creation/SKILL.md
│       │   ├── drawing-review/SKILL.md
│       │   └── pdf-conversion/SKILL.md
│       ├── agents/
│       │   └── office-assistant.md
│       └── servers/
│           ├── pyproject.toml
│           └── src/
│               ├── jeil_excel/       # 28 tools
│               ├── jeil_cad/         # 18 tools
│               └── jeil_pdf/         # 10 tools
├── docs/PLAN.md
├── tests/
├── README.md
├── CLAUDE.md
└── .gitignore
```

## MCP 서버 설계 (총 56개 도구)

### 1. Excel 서버 (28 tools) — 최우선

**기존 포팅 (mort-lab 참조, 20개)**:
create_workbook, get_workbook_info, list_sheets, create_sheet, delete_sheet,
rename_sheet, copy_sheet, write_cell, read_cell, write_range, read_range,
write_formula, format_font, format_fill, format_border, format_alignment, format_number

**신규 (8개)**:
- `merge_cells` / `unmerge_cells` — 셀 병합 (견적서 헤더 필수)
- `set_column_width` / `set_row_height` — 레이아웃 조정
- `insert_image` — 이미지 삽입 (openpyxl.drawing.image.Image)
- `freeze_panes` — 틀 고정
- `set_print_area` — 인쇄 영역
- `sheets_to_pdf` — Windows: Excel COM, macOS: LibreOffice fallback

### 2. CAD 서버 (18 tools) — 가장 복잡

**듀얼 백엔드**: DXF → ezdxf (크로스플랫폼) / DWG → pywin32 COM (Windows)

**읽기 (7개, 신규 개발)**:
open_drawing, list_layers, list_entities, get_entity_properties,
search_text, get_block_references, get_drawing_statistics

**쓰기 (7개, CAD-MCP 참조 + 확장)**:
modify_text, add_text_annotation, modify_entity_layer, modify_entity_color,
create_layer, add_leader_with_text, save_drawing

**내보내기 (4개)**:
export_to_pdf, export_to_dxf, zoom_extents, zoom_to_entity

### 3. PDF 서버 (10 tools)

pypdf 기반 (PyPDF2 대신):
merge_pdfs, extract_pages, split_pdf, rotate_pages, search_pdfs,
get_pdf_info, extract_text, compress_pdf, add_watermark, merge_pdfs_ordered

## 의존성

```toml
dependencies = [
    "fastmcp>=2.0.0",
    "pydantic>=2.0.0",
    "openpyxl>=3.1.0",      # Excel
    "pypdf>=4.0.0",          # PDF
    "ezdxf>=1.0.0",          # DXF
    "Pillow>=10.0.0",        # 이미지
]
[project.optional-dependencies]
windows = ["pywin32>=306"]
```

## 배포

```bash
/plugin marketplace add pbc1017/jeil-office-mcp
/plugin install jeil-office@jeil-office-mcp
```

## 구현 순서

1. 기반 구조 — 디렉토리, 설정 파일, 서버 스켈레톤
2. Excel 서버 — 28개 도구 + 견적서 스킬/커맨드
3. PDF 서버 — 10개 도구 + PDF변환 스킬/커맨드
4. CAD 서버 — 18개 도구 + 도면검토 스킬/커맨드
5. 통합 테스트 + README
