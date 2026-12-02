import fs from 'node:fs';
import path from 'node:path';
import * as XLSX from 'xlsx';
import {
  assertFileSizeLimit,
  atomicWriteFileSync,
  ensureParentDir,
} from '../win-helpers.js';

export interface SheetMerge {
  s: { r: number; c: number };
  e: { r: number; c: number };
}

export interface XlsxViewerPayload {
  kind: 'excel';
  sheetNames: string[];
  activeSheet: string;
  totalRows: number;
  totalCols: number;
  offset: number;
  limit: number;
  rows: string[][];
  merges: SheetMerge[];
}

const MAX_DISPLAY_COLS = 150;

function decodeCsvBuffer(buf: Buffer): string {
  // Strip UTF-8 BOM if present
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return buf.subarray(3).toString('utf-8');
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buf);
  } catch {
    try {
      return new TextDecoder('gb18030').decode(buf);
    } catch {
      return buf.toString('utf-8');
    }
  }
}

function readWorkbookSafe(filePath: string): XLSX.WorkBook {
  assertFileSizeLimit(filePath);
  const buf = fs.readFileSync(filePath);
  if (path.extname(filePath).toLowerCase() === '.csv') {
    const csvText = decodeCsvBuffer(buf);
    return XLSX.read(csvText, { type: 'string', cellDates: true });
  }
  return XLSX.read(buf, { type: 'buffer', cellDates: true, codepage: 65001 });
}

function formatCellDisplay(cell: XLSX.CellObject | undefined): string {
  if (!cell) return '';
  if (cell.t === 'd' && cell.v instanceof Date && !Number.isNaN(cell.v.getTime())) {
    if (cell.w) return cell.w;
    return cell.v.toISOString().slice(0, 10);
  }
  if (cell.w !== undefined && cell.w !== null) return String(cell.w);
  if (cell.v === undefined || cell.v === null) return '';
  return String(cell.v);
}

/**
 * Extracts a paginated window of cells and merges from an already-parsed workbook.
 */
export function loadSheetPageFromWorkbook(
  wb: XLSX.WorkBook,
  sheetName?: string,
  offset = 0,
  limit = 300,
): XlsxViewerPayload {
  const sheetNames = wb.SheetNames || [];
  if (sheetNames.length === 0) {
    return {
      kind: 'excel',
      sheetNames: [],
      activeSheet: '',
      totalRows: 0,
      totalCols: 0,
      offset: 0,
      limit,
      rows: [],
      merges: [],
    };
  }

  const activeSheet =
    sheetName && sheetNames.includes(sheetName) ? sheetName : sheetNames[0];
  const ws = wb.Sheets[activeSheet];
  const ref = ws?.['!ref'];
  if (!ws || !ref) {
    return {
      kind: 'excel',
      sheetNames,
      activeSheet,
      totalRows: 0,
      totalCols: 0,
      offset: 0,
      limit,
      rows: [],
      merges: [],
    };
  }

  const range = XLSX.utils.decode_range(ref);
  const totalRows = range.e.r + 1;
  const totalCols = Math.min(range.e.c + 1, MAX_DISPLAY_COLS);
  const startRow = Math.max(0, Math.min(offset, totalRows));
  const endRow = Math.min(totalRows, startRow + limit);

  const rows: string[][] = [];
  for (let r = startRow; r < endRow; r++) {
    const rowArr: string[] = [];
    for (let c = 0; c < totalCols; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      rowArr.push(formatCellDisplay(ws[addr]));
    }
    rows.push(rowArr);
  }

  const rawMerges = (ws['!merges'] || []) as SheetMerge[];
  const merges = rawMerges
    .filter(
      (m) =>
        m.e.r >= startRow &&
        m.s.r < endRow &&
        m.s.c < totalCols,
    )
    .map((m) => ({
      s: { r: Math.max(startRow, m.s.r) - startRow, c: m.s.c },
      e: {
        r: Math.min(endRow - 1, m.e.r) - startRow,
        c: Math.min(totalCols - 1, m.e.c),
      },
    }));

  return {
    kind: 'excel',
    sheetNames,
    activeSheet,
    totalRows,
    totalCols,
    offset: startRow,
    limit,
    rows,
    merges,
  };
}

/**
 * Loads a paginated window of cells and merges from an Excel/CSV workbook.
 */
export function loadSheetPage(
  filePath: string,
  sheetName?: string,
  offset = 0,
  limit = 300,
): XlsxViewerPayload {
  const wb = readWorkbookSafe(filePath);
  return loadSheetPageFromWorkbook(wb, sheetName, offset, limit);
}

/**
 * Extracts Markdown tables from one or all sheets of an Excel/CSV file for AI analysis,
 * parsing the workbook once and reusing it across all target sheets.
 */
export function readWorkbookText(
  filePath: string,
  sheet?: string,
  maxRows = 200,
  maxChars = 40000,
): { text: string; truncated: boolean } {
  const wb = readWorkbookSafe(filePath);
  const allSheets = wb.SheetNames || [];
  if (allSheets.length === 0) {
    return { text: '(工作簿为空，没有工作表)', truncated: false };
  }

  const targetSheets = sheet
    ? allSheets.includes(sheet)
      ? [sheet]
      : (() => {
          throw new Error(
            `找不到工作表 "${sheet}"，可用工作表: ${allSheets.join(', ')}`,
          );
        })()
    : allSheets;

  const parts: string[] = [`工作表列表 (${allSheets.length}): ${allSheets.join(', ')}`];
  let truncated = false;

  for (const name of targetSheets) {
    const page = loadSheetPageFromWorkbook(wb, name, 0, maxRows);
    parts.push(`\n## 工作表: ${name} (${page.totalRows} 行 × ${page.totalCols} 列)`);
    if (page.rows.length === 0) {
      parts.push('(空表)');
      continue;
    }

    const colCount = Math.max(1, page.totalCols);
    const formatRow = (row: string[]) =>
      `| ${Array.from({ length: colCount }, (_, c) =>
        (row[c] ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' '),
      ).join(' | ')} |`;

    parts.push(formatRow(page.rows[0]));
    parts.push(
      `| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`,
    );
    for (let r = 1; r < page.rows.length; r++) {
      parts.push(formatRow(page.rows[r]));
    }
    if (page.totalRows > page.rows.length) {
      parts.push(`...(仅展示前 ${page.rows.length} 行，共 ${page.totalRows} 行)`);
      truncated = true;
    }
  }

  let text = parts.join('\n');
  if (text.length > maxChars) {
    text = `${text.slice(0, maxChars)}\n\n...[已截断，超过 ${maxChars} 字符限制]`;
    truncated = true;
  }
  return { text, truncated };
}

/**
 * Creates or overwrites an .xlsx workbook from structured sheet arrays,
 * sanitizing and deduplicating sheet names within Excel's 31-character limit.
 */
export function writeWorkbook(
  outputPath: string,
  sheets: Array<{
    name: string;
    rows: Array<Array<string | number | boolean | null>>;
  }>,
): { path: string; sheetCount: number; bytes: number } {
  if (!sheets || sheets.length === 0) {
    throw new Error('sheets 不能为空');
  }
  const target = ensureParentDir(outputPath);
  const wb = XLSX.utils.book_new();
  const usedNames = new Set<string>();

  for (let i = 0; i < sheets.length; i++) {
    const s = sheets[i];
    let base = (s.name || `Sheet${i + 1}`)
      .replace(/[\\/*?:[\]]/g, '_')
      .trim()
      .slice(0, 31);
    if (!base) base = `Sheet${i + 1}`;
    let safeName = base;
    let suffix = 2;
    while (usedNames.has(safeName.toLowerCase())) {
      const tag = `_${suffix}`;
      safeName = `${base.slice(0, 31 - tag.length)}${tag}`;
      suffix++;
    }
    usedNames.add(safeName.toLowerCase());
    const ws = XLSX.utils.aoa_to_sheet(s.rows || []);
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  }

  const outBuf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }) as Buffer;
  atomicWriteFileSync(target, outBuf);
  return { path: target, sheetCount: sheets.length, bytes: outBuf.byteLength };
}
