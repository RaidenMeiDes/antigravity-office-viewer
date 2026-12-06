import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import * as XLSX from 'xlsx';
import {
  assertFileSizeLimit,
  atomicWriteFileSync,
  ensureParentDir,
  resolveLocalPath,
} from '../win-helpers.js';

export interface SheetMerge {
  s: { r: number; c: number };
  e: { r: number; c: number };
  spanId?: string;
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
  rowNumbers?: number[];
  filtered?: boolean;
  matchedRows?: number;
}

export interface XlsxCellUpdate {
  cell: string;
  value?: string | number | boolean | null;
  formula?: string;
}

export interface EditWorkbookCellsOptions {
  sheet?: string;
  updates?: XlsxCellUpdate[];
  appendRows?: Array<Array<string | number | boolean | null>>;
  outputPath?: string;
}

export interface EditWorkbookCellsResult {
  outputPath: string;
  sheet: string;
  updatedCells: number;
  appendedRows: number;
  bytes: number;
}

const MAX_DISPLAY_COLS = 150;
const MAX_WORKBOOK_CACHE_ENTRIES = 4;

const workbookCache = new Map<string, XLSX.WorkBook>();

const relsXmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
});

function invalidateWorkbookCache(filePath: string): void {
  const prefix = `${path.resolve(filePath).toLowerCase()}|`;
  for (const key of Array.from(workbookCache.keys())) {
    if (key.toLowerCase().startsWith(prefix)) {
      workbookCache.delete(key);
    }
  }
}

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
  const resolved = path.resolve(filePath);
  const stat = fs.statSync(resolved);
  const cacheKey = `${resolved}|${stat.size}|${stat.mtimeMs}`;
  const cached = workbookCache.get(cacheKey);
  if (cached) {
    workbookCache.delete(cacheKey);
    workbookCache.set(cacheKey, cached);
    return cached;
  }

  assertFileSizeLimit(resolved);
  const buf = fs.readFileSync(resolved);
  const wb =
    path.extname(resolved).toLowerCase() === '.csv'
      ? XLSX.read(decodeCsvBuffer(buf), { type: 'string', cellDates: true })
      : XLSX.read(buf, { type: 'buffer', cellDates: true, codepage: 65001 });

  workbookCache.set(cacheKey, wb);
  while (workbookCache.size > MAX_WORKBOOK_CACHE_ENTRIES) {
    const oldest = workbookCache.keys().next().value;
    if (oldest !== undefined) workbookCache.delete(oldest);
    else break;
  }
  return wb;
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
 * Extracts a paginated window of cells and merges from an already-parsed workbook,
 * optionally applying a case-insensitive full-sheet filter query.
 */
export function loadSheetPageFromWorkbook(
  wb: XLSX.WorkBook,
  sheetName?: string,
  offset = 0,
  limit = 300,
  filterQuery?: string,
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
      rowNumbers: [],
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
      rowNumbers: [],
    };
  }

  const range = XLSX.utils.decode_range(ref);
  const totalRows = range.e.r + 1;
  const totalCols = Math.min(range.e.c + 1, MAX_DISPLAY_COLS);
  const q = filterQuery ? filterQuery.trim().toLowerCase() : '';

  if (q) {
    const matchedIndices: number[] = [];
    const matchedRowsByIndex = new Map<number, string[]>();
    for (let r = 0; r < totalRows; r++) {
      const rowArr: string[] = [];
      let hit = false;
      for (let c = 0; c < totalCols; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const val = formatCellDisplay(ws[addr]);
        rowArr.push(val);
        if (!hit && val.toLowerCase().includes(q)) {
          hit = true;
        }
      }
      if (hit) {
        matchedIndices.push(r);
        matchedRowsByIndex.set(r, rowArr);
      }
    }

    const startIdx = Math.max(0, Math.min(offset, matchedIndices.length));
    const endIdx = Math.min(matchedIndices.length, startIdx + limit);
    const slicedIndices = matchedIndices.slice(startIdx, endIdx);

    return {
      kind: 'excel',
      sheetNames,
      activeSheet,
      totalRows,
      totalCols,
      offset: startIdx,
      limit,
      rows: slicedIndices.map((r) => matchedRowsByIndex.get(r)!),
      merges: [],
      rowNumbers: slicedIndices.map((r) => r + 1),
      filtered: true,
      matchedRows: matchedIndices.length,
    };
  }

  const startRow = Math.max(0, Math.min(offset, totalRows));
  const endRow = Math.min(totalRows, startRow + limit);

  const rows: string[][] = [];
  const rowNumbers: number[] = [];
  for (let r = startRow; r < endRow; r++) {
    const rowArr: string[] = [];
    for (let c = 0; c < totalCols; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      rowArr.push(formatCellDisplay(ws[addr]));
    }
    rows.push(rowArr);
    rowNumbers.push(r + 1);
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
      spanId: `${m.s.r}:${m.s.c}:${m.e.r}:${m.e.c}`,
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
    rowNumbers,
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
  filterQuery?: string,
): XlsxViewerPayload {
  const wb = readWorkbookSafe(filePath);
  return loadSheetPageFromWorkbook(wb, sheetName, offset, limit, filterQuery);
}

/**
 * Extracts Markdown tables from one or all sheets of an Excel/CSV file for AI analysis,
 * parsing the workbook once and reusing it across all target sheets.
 */
export function readWorkbookText(
  filePath: string,
  sheet?: string,
  maxRows = 250,
  maxChars = 40000,
  rowStart = 0,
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

  const safeStart = Math.max(0, rowStart);
  const parts: string[] = [`工作表列表 (${allSheets.length}): ${allSheets.join(', ')}`];
  let truncated = false;

  for (const name of targetSheets) {
    const page = loadSheetPageFromWorkbook(wb, name, safeStart, maxRows);
    const endRowNum = page.offset + page.rows.length;
    const rangeDesc =
      safeStart > 0 && page.rows.length > 0
        ? `第 ${page.offset + 1}–${endRowNum} 行 / 共 ${page.totalRows} 行 × ${page.totalCols} 列`
        : `${page.totalRows} 行 × ${page.totalCols} 列`;
    parts.push(`\n## 工作表: ${name} (${rangeDesc})`);

    if (page.rows.length === 0) {
      parts.push(safeStart > 0 ? `(第 ${safeStart + 1} 行起无数据)` : '(空表)');
      continue;
    }

    const colCount = Math.max(1, page.totalCols);
    const formatRow = (row: string[]) =>
      `| ${Array.from({ length: colCount }, (_, c) =>
        (row[c] ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' '),
      ).join(' | ')} |`;

    if (safeStart > 0) {
      const headerPage = loadSheetPageFromWorkbook(wb, name, 0, 1);
      const headerRow =
        headerPage.rows[0] ||
        Array.from({ length: colCount }, (_, c) => colIndexToLetters(c));
      parts.push(formatRow(headerRow));
      parts.push(`| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`);
      for (let r = 0; r < page.rows.length; r++) {
        parts.push(formatRow(page.rows[r]));
      }
    } else {
      parts.push(formatRow(page.rows[0]));
      parts.push(`| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`);
      for (let r = 1; r < page.rows.length; r++) {
        parts.push(formatRow(page.rows[r]));
      }
    }

    if (endRowNum < page.totalRows) {
      const remaining = page.totalRows - endRowNum;
      parts.push(
        `...(展示第 ${page.offset + 1}–${endRowNum} 行，共 ${page.totalRows} 行，剩余 ${remaining} 行可传 rowStart=${endRowNum} 继续读取)`,
      );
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
  invalidateWorkbookCache(target);
  return { path: target, sheetCount: sheets.length, bytes: outBuf.byteLength };
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function parseCellRef(ref: string): { row: number; col: number; normalized: string } {
  const m = ref.trim().toUpperCase().match(/^([A-Z]{1,3})([1-9]\d*)$/);
  if (!m) {
    throw new Error(`无效的单元格坐标 "${ref}"（应为如 A1、B12、AA5 格式）`);
  }
  const letters = m[1];
  const row = Number(m[2]);
  if (!Number.isSafeInteger(row) || row < 1 || row > 1048576) {
    throw new Error(`行号超出范围: ${ref}`);
  }
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  col -= 1;
  if (col < 0 || col > 16383) {
    throw new Error(`列号超出范围: ${ref}`);
  }
  return { row, col, normalized: `${letters}${row}` };
}

function colIndexToLetters(colIdx: number): string {
  let n = colIdx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function findTagEnd(xml: string, start: number): number {
  let quote: string | null = null;
  for (let i = start; i < xml.length; i++) {
    const ch = xml[i];
    if (quote) {
      if (ch === quote) quote = null;
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
  }
  return -1;
}

function readAttr(tagXml: string, attrName: string): string | undefined {
  const re = new RegExp(`\\b${attrName}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`);
  const m = tagXml.match(re);
  if (!m) return undefined;
  return m[1] ?? m[2];
}

function isTagNameChar(ch: string | undefined): boolean {
  return Boolean(ch && /[A-Za-z0-9:_-]/.test(ch));
}

function findNextTag(xml: string, tagName: string, fromIdx: number): number {
  const token = `<${tagName}`;
  let idx = fromIdx;
  while (true) {
    idx = xml.indexOf(token, idx);
    if (idx === -1) return -1;
    const nextCh = xml[idx + token.length];
    if (!isTagNameChar(nextCh)) return idx;
    idx += token.length;
  }
}

function resolveWorksheetZipPath(target: string): string {
  const clean = target.replace(/^\/+/, '');
  if (clean.startsWith('xl/')) return clean;
  return path.posix.normalize(path.posix.join('xl', clean));
}

function buildCellXml(
  ref: string,
  styleId: string | undefined,
  value: string | number | boolean | null | undefined,
  formula: string | undefined,
): { xml: string; hasFormula: boolean } {
  const styleAttr = styleId !== undefined ? ` s="${escapeXml(styleId)}"` : '';
  if (typeof formula === 'string' && formula.trim().length > 0) {
    const cleanFormula = formula.trim().replace(/^=/, '');
    const cachedVal =
      typeof value === 'number' && Number.isFinite(value) ? value : 0;
    return {
      xml: `<c r="${ref}"${styleAttr}><f>${escapeXml(cleanFormula)}</f><v>${cachedVal}</v></c>`,
      hasFormula: true,
    };
  }
  if (value === null || value === undefined || value === '') {
    return { xml: `<c r="${ref}"${styleAttr}/>`, hasFormula: false };
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      throw new Error(`单元格 ${ref} 数值无效: ${String(value)}`);
    }
    return {
      xml: `<c r="${ref}"${styleAttr}><v>${value}</v></c>`,
      hasFormula: false,
    };
  }
  if (typeof value === 'boolean') {
    return {
      xml: `<c r="${ref}"${styleAttr} t="b"><v>${value ? 1 : 0}</v></c>`,
      hasFormula: false,
    };
  }
  return {
    xml: `<c r="${ref}"${styleAttr} t="inlineStr"><is><t xml:space="preserve">${escapeXml(String(value))}</t></is></c>`,
    hasFormula: false,
  };
}

interface ParsedRowEntry {
  rowNum: number;
  openTag: string;
  cells: Map<number, { styleId?: string; rawXml: string }>;
}

function parseSheetDataRows(innerXml: string): {
  rows: Map<number, ParsedRowEntry>;
  maxRow: number;
  maxCol: number;
} {
  const rows = new Map<number, ParsedRowEntry>();
  let maxRow = 0;
  let maxCol = 0;
  let pos = 0;

  while (pos < innerXml.length) {
    const rowStart = findNextTag(innerXml, 'row', pos);
    if (rowStart === -1) break;
    const rowOpenEnd = findTagEnd(innerXml, rowStart);
    if (rowOpenEnd === -1) break;

    const openTag = innerXml.slice(rowStart, rowOpenEnd + 1);
    const isSelfClosing = openTag.endsWith('/>');
    const rowNumAttr = Number(readAttr(openTag, 'r') || '');
    const rowNum =
      Number.isSafeInteger(rowNumAttr) && rowNumAttr >= 1
        ? rowNumAttr
        : maxRow + 1;
    if (rowNum > maxRow) maxRow = rowNum;

    let rowBody = '';
    if (isSelfClosing) {
      pos = rowOpenEnd + 1;
    } else {
      const closeTag = '</row>';
      const rowClose = innerXml.indexOf(closeTag, rowOpenEnd + 1);
      if (rowClose === -1) break;
      rowBody = innerXml.slice(rowOpenEnd + 1, rowClose);
      pos = rowClose + closeTag.length;
    }

    const normalizedOpenTag = isSelfClosing
      ? `${openTag.slice(0, -2)}>`
      : openTag;
    const cells = new Map<number, { styleId?: string; rawXml: string }>();

    let cPos = 0;
    let fallbackCol = 0;
    while (cPos < rowBody.length) {
      const cStart = findNextTag(rowBody, 'c', cPos);
      if (cStart === -1) break;
      const cOpenEnd = findTagEnd(rowBody, cStart);
      if (cOpenEnd === -1) break;

      const cOpenTag = rowBody.slice(cStart, cOpenEnd + 1);
      const cSelfClosing = cOpenTag.endsWith('/>');
      let cRawXml: string;
      if (cSelfClosing) {
        cRawXml = cOpenTag;
        cPos = cOpenEnd + 1;
      } else {
        const cClose = rowBody.indexOf('</c>', cOpenEnd + 1);
        if (cClose === -1) break;
        cRawXml = rowBody.slice(cStart, cClose + 4);
        cPos = cClose + 4;
      }

      const rAttr = readAttr(cOpenTag, 'r');
      let colIdx = fallbackCol;
      if (rAttr) {
        try {
          colIdx = parseCellRef(rAttr).col;
        } catch {}
      }
      fallbackCol = colIdx + 1;
      if (colIdx > maxCol) maxCol = colIdx;
      const styleId = readAttr(cOpenTag, 's');
      cells.set(colIdx, { styleId, rawXml: cRawXml });
    }

    rows.set(rowNum, { rowNum, openTag: normalizedOpenTag, cells });
  }

  return { rows, maxRow, maxCol };
}

/**
 * Surgically updates specific cells/formulas and/or appends rows in an existing .xlsx
 * worksheet while preserving styles, column widths, formatting, and untouched sheets.
 */
export async function editWorkbookCells(
  srcPath: string,
  options: EditWorkbookCellsOptions,
): Promise<EditWorkbookCellsResult> {
  const file = resolveLocalPath(srcPath);
  if (file.ext !== '.xlsx') {
    throw new Error('office_edit_xlsx 仅支持 .xlsx 文件');
  }
  const updates = options.updates || [];
  const appendRows = options.appendRows || [];
  if (updates.length === 0 && appendRows.length === 0) {
    throw new Error('updates 和 appendRows 不能同时为空');
  }

  assertFileSizeLimit(file.path);
  const srcBuf = await fs.promises.readFile(file.path);
  const zip = await JSZip.loadAsync(srcBuf);

  const wbXmlFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbXmlFile || !relsFile) {
    throw new Error('无效的 .xlsx 工作簿：缺少 xl/workbook.xml 或关系表');
  }

  const wbParsed = relsXmlParser.parse(await wbXmlFile.async('string'));
  const relsParsed = relsXmlParser.parse(await relsFile.async('string'));

  const rawSheets = wbParsed?.workbook?.sheets?.sheet;
  const sheetList: any[] = Array.isArray(rawSheets)
    ? rawSheets
    : rawSheets
      ? [rawSheets]
      : [];
  if (sheetList.length === 0) {
    throw new Error('工作簿中没有可用的工作表');
  }

  const rawRels = relsParsed?.Relationships?.Relationship;
  const relList: any[] = Array.isArray(rawRels)
    ? rawRels
    : rawRels
      ? [rawRels]
      : [];
  const relTargetMap = new Map<string, string>();
  for (const rel of relList) {
    if (rel?.['@_Id'] && rel?.['@_Target']) {
      relTargetMap.set(String(rel['@_Id']), String(rel['@_Target']));
    }
  }

  const sheetNames = sheetList.map((s) => String(s['@_name'] || ''));
  const targetSheetObj = options.sheet
    ? sheetList.find((s) => String(s['@_name'] || '') === options.sheet)
    : sheetList[0];
  if (!targetSheetObj) {
    throw new Error(
      `找不到工作表 "${options.sheet}"，可用工作表: ${sheetNames.join(', ')}`,
    );
  }

  const targetSheetName = String(targetSheetObj['@_name'] || sheetNames[0]);
  const rId = String(targetSheetObj['@_r:id'] || '');
  const relTarget = relTargetMap.get(rId);
  if (!relTarget) {
    throw new Error(`无法定位工作表 "${targetSheetName}" 对应的 XML 路径`);
  }

  const sheetZipPath = resolveWorksheetZipPath(relTarget);
  const sheetZipFile = zip.file(sheetZipPath);
  if (!sheetZipFile) {
    throw new Error(`工作簿缺少工作表文件: ${sheetZipPath}`);
  }

  let sheetXml = await sheetZipFile.async('string');

  const sdStart = findNextTag(sheetXml, 'sheetData', 0);
  if (sdStart === -1) {
    throw new Error(`工作表 XML 结构异常：缺少 <sheetData>`);
  }
  const sdOpenEnd = findTagEnd(sheetXml, sdStart);
  if (sdOpenEnd === -1) {
    throw new Error(`工作表 XML 结构异常：<sheetData> 标签未闭合`);
  }

  const sdOpenTagRaw = sheetXml.slice(sdStart, sdOpenEnd + 1);
  const sdSelfClosing = sdOpenTagRaw.endsWith('/>');
  const sdOpenTag = sdSelfClosing
    ? `${sdOpenTagRaw.slice(0, -2)}>`
    : sdOpenTagRaw;

  let sdInner = '';
  let sdCloseEnd = sdOpenEnd + 1;
  if (!sdSelfClosing) {
    const closeIdx = sheetXml.indexOf('</sheetData>', sdOpenEnd + 1);
    if (closeIdx === -1) {
      throw new Error(`工作表 XML 结构异常：缺少 </sheetData>`);
    }
    sdInner = sheetXml.slice(sdOpenEnd + 1, closeIdx);
    sdCloseEnd = closeIdx + '</sheetData>'.length;
  }

  const parsedData = parseSheetDataRows(sdInner);
  const originalMaxRow = parsedData.maxRow;
  let { maxRow, maxCol } = parsedData;
  const rowsMap = parsedData.rows;
  let formulasChanged = false;
  let updatedCells = 0;

  // Snapshot column styles from last non-empty original row before applying updates/appends
  const templateStyleByCol = new Map<number, string>();
  if (originalMaxRow > 0 && rowsMap.has(originalMaxRow)) {
    for (const [colIdx, cellInfo] of rowsMap.get(originalMaxRow)!.cells.entries()) {
      if (cellInfo.styleId !== undefined) {
        templateStyleByCol.set(colIdx, cellInfo.styleId);
      }
    }
  }

  // Apply explicit cell updates first
  const explicitCoords = new Set<string>();
  for (const upd of updates) {
    const coord = parseCellRef(upd.cell);
    let rowEntry = rowsMap.get(coord.row);
    if (!rowEntry) {
      rowEntry = {
        rowNum: coord.row,
        openTag: `<row r="${coord.row}">`,
        cells: new Map(),
      };
      rowsMap.set(coord.row, rowEntry);
    }
    const existingStyle = rowEntry.cells.get(coord.col)?.styleId;
    const built = buildCellXml(coord.normalized, existingStyle, upd.value, upd.formula);
    if (built.hasFormula) formulasChanged = true;
    rowEntry.cells.set(coord.col, { styleId: existingStyle, rawXml: built.xml });
    explicitCoords.add(`${coord.row}:${coord.col}`);
    if (coord.row > maxRow) maxRow = coord.row;
    if (coord.col > maxCol) maxCol = coord.col;
    updatedCells++;
  }

  // Append rows immediately after original last row (skipping any cell explicitly set in updates)
  let nextRowNum = originalMaxRow + 1;
  for (const rowValues of appendRows) {
    let rowEntry = rowsMap.get(nextRowNum);
    if (!rowEntry) {
      rowEntry = {
        rowNum: nextRowNum,
        openTag: `<row r="${nextRowNum}">`,
        cells: new Map(),
      };
      rowsMap.set(nextRowNum, rowEntry);
    }
    for (let c = 0; c < rowValues.length; c++) {
      if (explicitCoords.has(`${nextRowNum}:${c}`)) continue;
      const styleId = rowEntry.cells.get(c)?.styleId ?? templateStyleByCol.get(c);
      const ref = `${colIndexToLetters(c)}${nextRowNum}`;
      const built = buildCellXml(ref, styleId, rowValues[c], undefined);
      rowEntry.cells.set(c, { styleId, rawXml: built.xml });
      if (c > maxCol) maxCol = c;
    }
    if (nextRowNum > maxRow) maxRow = nextRowNum;
    nextRowNum++;
  }

  // Reassemble <sheetData> sorted by rowNum and colIdx
  const sortedRowNums = Array.from(rowsMap.keys()).sort((a, b) => a - b);
  const rebuiltRows = sortedRowNums.map((rNum) => {
    const entry = rowsMap.get(rNum)!;
    const sortedCols = Array.from(entry.cells.keys()).sort((a, b) => a - b);
    const cellsXml = sortedCols.map((c) => entry.cells.get(c)!.rawXml).join('');
    return `${entry.openTag}${cellsXml}</row>`;
  });
  const rebuiltSheetData =
    rebuiltRows.length > 0
      ? `${sdOpenTag}${rebuiltRows.join('')}</sheetData>`
      : '<sheetData/>';

  sheetXml = `${sheetXml.slice(0, sdStart)}${rebuiltSheetData}${sheetXml.slice(sdCloseEnd)}`;

  // Expand <dimension ref="..."/> if present so Excel renders new bounds accurately
  const dimStart = findNextTag(sheetXml, 'dimension', 0);
  if (dimStart !== -1) {
    const dimEnd = findTagEnd(sheetXml, dimStart);
    if (dimEnd !== -1) {
      const dimTag = sheetXml.slice(dimStart, dimEnd + 1);
      const oldRef = readAttr(dimTag, 'ref');
      if (oldRef) {
        const parts = oldRef.split(':');
        const startPart = parts[0] || 'A1';
        let endRow = Math.max(1, maxRow);
        let endCol = Math.max(0, maxCol);
        try {
          const oldEnd = parseCellRef(parts[1] || parts[0]);
          endRow = Math.max(endRow, oldEnd.row);
          endCol = Math.max(endCol, oldEnd.col);
        } catch {}
        const newRef = `${startPart}:${colIndexToLetters(endCol)}${endRow}`;
        const updatedDimTag = dimTag.replace(
          /\bref\s*=\s*(?:"[^"]*"|'[^']*')/,
          `ref="${newRef}"`,
        );
        sheetXml = `${sheetXml.slice(0, dimStart)}${updatedDimTag}${sheetXml.slice(dimEnd + 1)}`;
      }
    }
  }

  zip.file(sheetZipPath, sheetXml);

  // Drop stale calcChain so Excel recalculates edited formulas cleanly without repair alerts
  if (formulasChanged && zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
    const ctFile = zip.file('[Content_Types].xml');
    if (ctFile) {
      const ctXml = await ctFile.async('string');
      zip.file(
        '[Content_Types].xml',
        ctXml.replace(/<Override\b[^>]*PartName=["']\/xl\/calcChain\.xml["'][^>]*\/>/gi, ''),
      );
    }
    const cleanedRels = (await relsFile.async('string')).replace(
      /<Relationship\b[^>]*Target=["'][^"']*calcChain\.xml["'][^>]*\/>/gi,
      '',
    );
    zip.file('xl/_rels/workbook.xml.rels', cleanedRels);
  }

  const outTarget = options.outputPath
    ? ensureParentDir(options.outputPath)
    : file.path;
  const outBuf = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
  atomicWriteFileSync(outTarget, outBuf);
  invalidateWorkbookCache(outTarget);

  return {
    outputPath: outTarget,
    sheet: targetSheetName,
    updatedCells,
    appendedRows: appendRows.length,
    bytes: outBuf.byteLength,
  };
}
