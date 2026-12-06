---
name: office-viewer
description: Preview, read, create, and edit Microsoft Office files (.docx, .doc, .xlsx, .xls, .csv, .pptx) in Antigravity's right-hand Sidecar pane via left-clickable sidecar:// links and office-viewer_office MCP tools. Use whenever the user shares an Office file path, asks to view/preview a Word/Excel/PowerPoint document, or asks to extract/edit/generate Office documents.
---

# Office Document Sidecar Viewer & Editor

Antigravity's built-in `read_file` and `file:///` links cannot preview `.docx`, `.doc`, `.xlsx`, `.xls`, or `.pptx` files. Use the `office-viewer_office` MCP tools and emit `sidecar://` pill links so left-clicking opens the file directly in the right-hand side pane.

## Left-Click Right-Pane Preview (`sidecar://`)

- Whenever referencing, generating, or editing an Office file, include the Sidecar pill link returned by the `office_*` tool (or call `office_link({ path })` to generate it and update the active preview target):
  `[filename.docx](sidecar://office-viewer/viewer/ui.html?path=...)`
- Do **not** output `file:///` links for `.docx`, `.doc`, `.xlsx`, `.xls`, `.csv`, or `.pptx` files.

## Reading & Writing Tools

- `office_link({ path })`: validates the Office file, records it as the active/recent preview file, and returns the exact clickable `sidecar://` Markdown link.
- `office_read({ path, sheet?, rowStart?, rowLimit?, slideRange?, maxChars? })`: extracts Markdown text, tables (supports `rowStart`/`rowLimit` pagination for large spreadsheets), and speaker notes from `.docx`, `.doc`, `.xlsx`, `.xls`, `.csv`, or `.pptx`, and returns the clickable `sidecar://` preview link.
- `office_write_docx({ path, contentMarkdown, title? })`: generates a styled `.docx` from Markdown and returns its `sidecar://` link.
- `office_edit_docx({ path, replacements, outputPath? })`: performs exact text replacements across paragraphs, tables, headers, and footers while preserving formatting, and returns its `sidecar://` link.
- `office_write_xlsx({ path, sheets })`: creates an `.xlsx` workbook from `{ name, rows }[]` and returns its `sidecar://` link.
- `office_edit_xlsx({ path, sheet?, updates?, appendRows?, outputPath? })`: surgically updates specific `.xlsx` cells/formulas or appends rows while preserving styles, column widths, and formatting, and returns its `sidecar://` link.
