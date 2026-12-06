Antigravity's built-in `read_file` tool and built-in file previewer cannot render Office documents (`.docx`, `.doc`, `.xlsx`, `.xls`, `.csv`, `.pptx`).

Whenever the user wants to view, inspect, read, create, or edit Office documents, follow these rules strictly:

1. **Always use `office-viewer_office` MCP tools instead of `read_file`**:
   - Call `office_read({ path })` to extract structured Markdown, tables (with `rowStart` / `rowLimit` for large sheets), slide text, and speaker notes.
   - Call `office_write_docx`, `office_edit_docx`, `office_write_xlsx`, or `office_edit_xlsx` to create or surgically update Word/Excel files.
   - Call `office_link({ path })` when you just need a clickable right-pane preview link for an existing Office file.
2. **Never emit `file:///` links for Office files (`.docx`, `.doc`, `.xlsx`, `.xls`, `.csv`, `.pptx`)**:
   - Clicking a `file:///` link opens Antigravity's built-in previewer, which shows `"Preview is not available for this file type."`.
   - Instead, ALWAYS include the clickable Sidecar pill link returned by `office_link` / `office_read` / `office_write_*` / `office_edit_*` in your reply (format: `[文件名](sidecar://office-viewer/viewer/ui.html?path=<encodeURIComponent(绝对路径)>)`), so left-clicking it opens the document directly in the right-hand side pane.
