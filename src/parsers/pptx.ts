import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import { assertFileSizeLimit } from '../win-helpers.js';

export interface PptxRun {
  text: string;
  bold?: boolean;
  fontSizePt?: number;
  color?: string;
}

export interface PptxTextElement {
  type: 'text';
  x: number;
  y: number;
  w: number;
  h: number;
  isTitle: boolean;
  paragraphs: Array<{ runs: PptxRun[]; align?: string }>;
}

export interface PptxTableElement {
  type: 'table';
  x: number;
  y: number;
  w: number;
  h: number;
  rows: string[][];
}

export interface PptxImageElement {
  type: 'image';
  x: number;
  y: number;
  w: number;
  h: number;
  dataUri: string;
}

export type PptxElement = PptxTextElement | PptxTableElement | PptxImageElement;

export interface PptxSlide {
  index: number;
  title: string;
  elements: PptxElement[];
  notes: string;
  plainText: string;
}

export interface PptxViewerPayload {
  kind: 'ppt';
  slideCount: number;
  aspectRatio: number;
  slides: PptxSlide[];
}

interface CoordTransform {
  offsetX: number;
  offsetY: number;
  scaleX: number;
  scaleY: number;
}

interface ImageBudget {
  usedBytes: number;
}

type OrderedNode = Record<string, any>;

const MAX_IMAGE_BYTES = 3 * 1024 * 1024;
const MAX_TOTAL_IMAGE_BYTES = 25 * 1024 * 1024;
const DEFAULT_CX = 9144000;
const DEFAULT_CY = 5143500;

const SUPPORTED_IMAGE_MIMES: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  bmp: 'image/bmp',
  avif: 'image/avif',
};

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
});

const orderedXmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
  preserveOrder: true,
});

function asArray<T>(val: T | T[] | undefined | null): T[] {
  if (val === undefined || val === null) return [];
  return Array.isArray(val) ? val : [val];
}

function getTagName(node: OrderedNode): string | null {
  for (const key of Object.keys(node)) {
    if (key !== ':@' && key !== '#text') return key;
  }
  return null;
}

function getChildren(node: OrderedNode | undefined): OrderedNode[] {
  if (!node) return [];
  const tag = getTagName(node);
  if (!tag) return [];
  return Array.isArray(node[tag]) ? node[tag] : [];
}

function getAttrs(node: OrderedNode | undefined): Record<string, string> {
  return (node?.[':@'] as Record<string, string>) || {};
}

function findChild(
  nodes: OrderedNode[] | undefined,
  tagName: string,
): OrderedNode | undefined {
  if (!nodes) return undefined;
  return nodes.find((n) => Object.prototype.hasOwnProperty.call(n, tagName));
}

function findChildren(
  nodes: OrderedNode[] | undefined,
  tagName: string,
): OrderedNode[] {
  if (!nodes) return [];
  return nodes.filter((n) => Object.prototype.hasOwnProperty.call(n, tagName));
}

function extractOrderedTextContent(node: OrderedNode | undefined): string {
  if (!node) return '';
  let out = '';
  for (const child of getChildren(node)) {
    if (typeof child['#text'] === 'string') {
      out += child['#text'];
    } else if (typeof child['#text'] === 'number') {
      out += String(child['#text']);
    }
  }
  return out;
}

function resolveZipTarget(baseFile: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const dir = path.posix.dirname(baseFile);
  return path.posix.normalize(path.posix.join(dir, target));
}

function getRelsPath(xmlPath: string): string {
  const dir = path.posix.dirname(xmlPath);
  const base = path.posix.basename(xmlPath);
  return path.posix.join(dir, '_rels', `${base}.rels`);
}

async function readRelsMap(
  zip: JSZip,
  xmlPath: string,
): Promise<Map<string, { type: string; target: string }>> {
  const map = new Map<string, { type: string; target: string }>();
  const relsFile = zip.file(getRelsPath(xmlPath));
  if (!relsFile) return map;
  const parsed = xmlParser.parse(await relsFile.async('string'));
  const rels = asArray(parsed?.Relationships?.Relationship);
  for (const r of rels) {
    const id = r?.['@_Id'];
    const target = r?.['@_Target'];
    const type = r?.['@_Type'] || '';
    if (id && target) {
      map.set(id, { type, target });
    }
  }
  return map;
}

function extractRunProps(rPrNode: OrderedNode | undefined): {
  bold: boolean;
  fontSizePt?: number;
  color?: string;
} {
  const attrs = getAttrs(rPrNode);
  const bold = attrs['@_b'] === '1' || attrs['@_b'] === 'true';
  const szRaw = attrs['@_sz'];
  const fontSizePt = szRaw ? Number(szRaw) / 100 : undefined;
  const solidFill = findChild(getChildren(rPrNode), 'a:solidFill');
  const srgb = findChild(getChildren(solidFill), 'a:srgbClr');
  const srgbVal = getAttrs(srgb)['@_val'];
  return {
    bold,
    fontSizePt: Number.isFinite(fontSizePt) ? fontSizePt : undefined,
    color: srgbVal ? `#${srgbVal}` : undefined,
  };
}

function extractOrderedParagraph(pNode: OrderedNode): {
  runs: PptxRun[];
  align?: string;
} {
  const runs: PptxRun[] = [];
  const children = getChildren(pNode);
  const pPr = findChild(children, 'a:pPr');
  const align = getAttrs(pPr)['@_algn'];

  for (const child of children) {
    if (Object.prototype.hasOwnProperty.call(child, 'a:r')) {
      const rChildren = getChildren(child);
      const tNode = findChild(rChildren, 'a:t');
      const text = extractOrderedTextContent(tNode);
      if (!text) continue;
      const rPr = findChild(rChildren, 'a:rPr');
      const props = extractRunProps(rPr);
      runs.push({
        text,
        bold: props.bold,
        fontSizePt: props.fontSizePt,
        color: props.color,
      });
    } else if (Object.prototype.hasOwnProperty.call(child, 'a:fld')) {
      const fChildren = getChildren(child);
      const tNode = findChild(fChildren, 'a:t');
      const text = extractOrderedTextContent(tNode);
      if (!text) continue;
      const rPr = findChild(fChildren, 'a:rPr');
      const props = extractRunProps(rPr);
      runs.push({
        text,
        bold: props.bold,
        fontSizePt: props.fontSizePt,
        color: props.color,
      });
    } else if (Object.prototype.hasOwnProperty.call(child, 'a:br')) {
      runs.push({ text: '\n' });
    }
  }

  return { runs, align };
}

function collectOrderedText(node: OrderedNode | undefined): string {
  if (!node) return '';
  let out = '';
  for (const child of getChildren(node)) {
    const tag = getTagName(child);
    if (!tag) continue;
    if (tag === 'a:t') {
      out += extractOrderedTextContent(child);
    } else if (tag === 'a:br') {
      out += '\n';
    } else {
      out += collectOrderedText(child);
    }
  }
  return out;
}

function extractBoxPct(
  xfrmNode: OrderedNode | undefined,
  slideCx: number,
  slideCy: number,
  transform: CoordTransform,
): { x: number; y: number; w: number; h: number } {
  const xfrmChildren = getChildren(xfrmNode);
  const offAttrs = getAttrs(findChild(xfrmChildren, 'a:off'));
  const extAttrs = getAttrs(findChild(xfrmChildren, 'a:ext'));

  const localX = Number(offAttrs['@_x'] ?? 0);
  const localY = Number(offAttrs['@_y'] ?? 0);
  const localCx = Number(extAttrs['@_cx'] ?? slideCx * 0.5);
  const localCy = Number(extAttrs['@_cy'] ?? slideCy * 0.15);

  const worldX = transform.offsetX + localX * transform.scaleX;
  const worldY = transform.offsetY + localY * transform.scaleY;
  const worldCx = localCx * transform.scaleX;
  const worldCy = localCy * transform.scaleY;

  return {
    x: Math.max(0, Math.min(98, (worldX / slideCx) * 100)),
    y: Math.max(0, Math.min(98, (worldY / slideCy) * 100)),
    w: Math.max(4, Math.min(100, (worldCx / slideCx) * 100)),
    h: Math.max(3, Math.min(100, (worldCy / slideCy) * 100)),
  };
}

function composeGroupTransform(
  grpNode: OrderedNode,
  parent: CoordTransform,
): CoordTransform {
  const grpChildren = getChildren(grpNode);
  const grpSpPr = findChild(grpChildren, 'p:grpSpPr');
  const xfrm = findChild(getChildren(grpSpPr), 'a:xfrm');
  if (!xfrm) return parent;

  const xfrmChildren = getChildren(xfrm);
  const offAttrs = getAttrs(findChild(xfrmChildren, 'a:off'));
  const extAttrs = getAttrs(findChild(xfrmChildren, 'a:ext'));
  const chOffAttrs = getAttrs(findChild(xfrmChildren, 'a:chOff'));
  const chExtAttrs = getAttrs(findChild(xfrmChildren, 'a:chExt'));

  const gx = Number(offAttrs['@_x'] ?? 0);
  const gy = Number(offAttrs['@_y'] ?? 0);
  const gcx = Number(extAttrs['@_cx'] ?? 0);
  const gcy = Number(extAttrs['@_cy'] ?? 0);
  const chx = Number(chOffAttrs['@_x'] ?? 0);
  const chy = Number(chOffAttrs['@_y'] ?? 0);
  const chcx = Number(chExtAttrs['@_cx'] ?? 0);
  const chcy = Number(chExtAttrs['@_cy'] ?? 0);

  if (gcx <= 0 || gcy <= 0 || chcx <= 0 || chcy <= 0) {
    return parent;
  }

  const worldGx = parent.offsetX + gx * parent.scaleX;
  const worldGy = parent.offsetY + gy * parent.scaleY;
  const worldGcx = gcx * parent.scaleX;
  const worldGcy = gcy * parent.scaleY;

  const sx = worldGcx / chcx;
  const sy = worldGcy / chcy;

  return {
    offsetX: worldGx - chx * sx,
    offsetY: worldGy - chy * sy,
    scaleX: sx,
    scaleY: sy,
  };
}

async function parseSlideTreeOrdered(
  containerNode: OrderedNode | undefined,
  zip: JSZip,
  slidePath: string,
  rels: Map<string, { type: string; target: string }>,
  slideCx: number,
  slideCy: number,
  transform: CoordTransform,
  imageBudget: ImageBudget,
  elements: PptxElement[],
): Promise<void> {
  if (!containerNode) return;

  for (const child of getChildren(containerNode)) {
    const tag = getTagName(child);
    if (!tag) continue;

    if (tag === 'p:sp') {
      const spChildren = getChildren(child);
      const nvSpPr = findChild(spChildren, 'p:nvSpPr');
      const nvPr = findChild(getChildren(nvSpPr), 'p:nvPr');
      const ph = findChild(getChildren(nvPr), 'p:ph');
      const phType = getAttrs(ph)['@_type'] || '';
      const isTitle = phType === 'title' || phType === 'ctrTitle';

      const spPr = findChild(spChildren, 'p:spPr');
      const xfrm = findChild(getChildren(spPr), 'a:xfrm');
      const box = extractBoxPct(xfrm, slideCx, slideCy, transform);

      const txBody = findChild(spChildren, 'p:txBody');
      const paragraphs = findChildren(getChildren(txBody), 'a:p')
        .map(extractOrderedParagraph)
        .filter((p) => p.runs.length > 0);
      if (paragraphs.length > 0) {
        elements.push({ type: 'text', ...box, isTitle, paragraphs });
      }
    } else if (tag === 'p:graphicFrame') {
      const gfChildren = getChildren(child);
      const xfrm = findChild(gfChildren, 'p:xfrm');
      const box = extractBoxPct(xfrm, slideCx, slideCy, transform);
      const graphic = findChild(gfChildren, 'a:graphic');
      const graphicData = findChild(getChildren(graphic), 'a:graphicData');
      const tbl = findChild(getChildren(graphicData), 'a:tbl');
      if (tbl) {
        const rows: string[][] = [];
        for (const tr of findChildren(getChildren(tbl), 'a:tr')) {
          const cells = findChildren(getChildren(tr), 'a:tc').map((tc) => {
            const txBody = findChild(getChildren(tc), 'a:txBody');
            return findChildren(getChildren(txBody), 'a:p')
              .map((p) => collectOrderedText(p))
              .join(' ')
              .trim();
          });
          if (cells.length > 0) rows.push(cells);
        }
        if (rows.length > 0) {
          elements.push({ type: 'table', ...box, rows });
        }
      }
    } else if (tag === 'p:pic') {
      const picChildren = getChildren(child);
      const blipFill = findChild(picChildren, 'p:blipFill');
      const blip = findChild(getChildren(blipFill), 'a:blip');
      const embedId = getAttrs(blip)['@_r:embed'];
      if (!embedId) continue;
      const rel = rels.get(embedId);
      if (!rel) continue;
      const mediaPath = resolveZipTarget(slidePath, rel.target);
      const ext = path.posix.extname(mediaPath).toLowerCase().slice(1);
      const mime = SUPPORTED_IMAGE_MIMES[ext];
      if (!mime) continue;

      const mediaFile = zip.file(mediaPath);
      if (!mediaFile) continue;
      const buf = await mediaFile.async('nodebuffer');
      if (buf.byteLength > MAX_IMAGE_BYTES) continue;
      if (imageBudget.usedBytes + buf.byteLength > MAX_TOTAL_IMAGE_BYTES) {
        continue;
      }
      imageBudget.usedBytes += buf.byteLength;

      const spPr = findChild(picChildren, 'p:spPr');
      const xfrm = findChild(getChildren(spPr), 'a:xfrm');
      const box = extractBoxPct(xfrm, slideCx, slideCy, transform);
      elements.push({
        type: 'image',
        ...box,
        dataUri: `data:${mime};base64,${buf.toString('base64')}`,
      });
    } else if (tag === 'p:grpSp') {
      const nextTransform = composeGroupTransform(child, transform);
      await parseSlideTreeOrdered(
        child,
        zip,
        slidePath,
        rels,
        slideCx,
        slideCy,
        nextTransform,
        imageBudget,
        elements,
      );
    }
  }
}

function collectTextFromNode(node: any): string {
  if (!node || typeof node !== 'object') return '';
  if (typeof node['a:t'] === 'string') return node['a:t'];
  let out = '';
  for (const key of Object.keys(node)) {
    const val = node[key];
    if (key === 'a:t') {
      if (typeof val === 'string') out += val;
      else if (typeof val?.['#text'] === 'string') out += val['#text'];
    } else if (Array.isArray(val)) {
      for (const item of val) out += collectTextFromNode(item);
    } else if (typeof val === 'object') {
      out += collectTextFromNode(val);
    }
  }
  return out;
}

/**
 * Parses a .pptx deck into structured slides, visual elements, embedded images, and notes.
 */
export async function loadPptxForViewer(
  filePath: string,
): Promise<PptxViewerPayload> {
  assertFileSizeLimit(filePath);
  const buf = fs.readFileSync(filePath);
  const zip = await JSZip.loadAsync(buf);

  const presFile = zip.file('ppt/presentation.xml');
  if (!presFile) {
    throw new Error('无效的 .pptx 文件：缺少 ppt/presentation.xml');
  }

  const presXml = xmlParser.parse(await presFile.async('string'));
  const pres = presXml?.['p:presentation'];
  const sldSz = pres?.['p:sldSz'];
  const slideCx = Number(sldSz?.['@_cx'] ?? DEFAULT_CX) || DEFAULT_CX;
  const slideCy = Number(sldSz?.['@_cy'] ?? DEFAULT_CY) || DEFAULT_CY;
  const aspectRatio = slideCx / slideCy;

  const presRels = await readRelsMap(zip, 'ppt/presentation.xml');
  const sldIds = asArray(pres?.['p:sldIdLst']?.['p:sldId']);
  const slidePaths: string[] = [];

  for (const sld of sldIds) {
    const rid = sld?.['@_r:id'];
    if (!rid) continue;
    const rel = presRels.get(rid);
    if (rel) {
      slidePaths.push(resolveZipTarget('ppt/presentation.xml', rel.target));
    }
  }

  if (slidePaths.length === 0) {
    const fallbackSlides = Object.keys(zip.files)
      .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)/i)?.[1] ?? 0);
        const nb = Number(b.match(/slide(\d+)/i)?.[1] ?? 0);
        return na - nb;
      });
    slidePaths.push(...fallbackSlides);
  }

  const identityTransform: CoordTransform = {
    offsetX: 0,
    offsetY: 0,
    scaleX: 1,
    scaleY: 1,
  };
  const imageBudget: ImageBudget = { usedBytes: 0 };

  const slides: PptxSlide[] = [];
  for (let i = 0; i < slidePaths.length; i++) {
    const slidePath = slidePaths[i];
    const slideFile = zip.file(slidePath);
    if (!slideFile) continue;

    const slideOrdered = orderedXmlParser.parse(
      await slideFile.async('string'),
    ) as OrderedNode[];
    const sldNode = findChild(slideOrdered, 'p:sld');
    const cSldNode = findChild(getChildren(sldNode), 'p:cSld');
    const spTreeNode = findChild(getChildren(cSldNode), 'p:spTree');
    const slideRels = await readRelsMap(zip, slidePath);

    const elements: PptxElement[] = [];
    await parseSlideTreeOrdered(
      spTreeNode,
      zip,
      slidePath,
      slideRels,
      slideCx,
      slideCy,
      identityTransform,
      imageBudget,
      elements,
    );

    // Extract speaker notes if linked
    let notes = '';
    for (const rel of slideRels.values()) {
      if (rel.type.includes('notesSlide')) {
        const notesPath = resolveZipTarget(slidePath, rel.target);
        const notesFile = zip.file(notesPath);
        if (notesFile) {
          const notesParsed = xmlParser.parse(await notesFile.async('string'));
          const notesTree = notesParsed?.['p:notes']?.['p:cSld']?.['p:spTree'];
          const noteChunks: string[] = [];
          for (const sp of asArray(notesTree?.['p:sp'])) {
            const phType =
              sp?.['p:nvSpPr']?.['p:nvPr']?.['p:ph']?.['@_type'] || '';
            if (phType === 'sldImg' || phType === 'sldNum') continue;
            const txt = asArray(sp?.['p:txBody']?.['a:p'])
              .map((p) => collectTextFromNode(p).trim())
              .filter(Boolean)
              .join('\n');
            if (txt) noteChunks.push(txt);
          }
          notes = noteChunks.join('\n').trim();
        }
        break;
      }
    }

    const titleEl = elements.find(
      (el): el is PptxTextElement => el.type === 'text' && el.isTitle,
    );
    const titleText = titleEl
      ? titleEl.paragraphs
          .map((p) => p.runs.map((r) => r.text).join(''))
          .join(' ')
          .replace(/\s+/g, ' ')
          .trim()
      : '';

    const plainText = elements
      .map((el) => {
        if (el.type === 'text') {
          return el.paragraphs
            .map((p) => p.runs.map((r) => r.text).join(''))
            .join('\n');
        }
        if (el.type === 'table') {
          return el.rows.map((r) => r.join(' | ')).join('\n');
        }
        return '';
      })
      .filter(Boolean)
      .join('\n');

    slides.push({
      index: i + 1,
      title: titleText || `第 ${i + 1} 页`,
      elements,
      notes,
      plainText,
    });
  }

  return {
    kind: 'ppt',
    slideCount: slides.length,
    aspectRatio,
    slides,
  };
}

function parseSlideRange(rangeStr: string | undefined, total: number): Set<number> {
  if (!rangeStr || !rangeStr.trim()) {
    return new Set(Array.from({ length: total }, (_, i) => i + 1));
  }
  const selected = new Set<number>();
  for (const part of rangeStr.split(',')) {
    const trimmed = part.trim();
    const span = trimmed.match(/^(\d+)\s*-\s*(\d+)$/);
    if (span) {
      const start = Math.max(1, Number(span[1]));
      const end = Math.min(total, Number(span[2]));
      for (let i = start; i <= end; i++) selected.add(i);
    } else if (/^\d+$/.test(trimmed)) {
      const num = Number(trimmed);
      if (num >= 1 && num <= total) selected.add(num);
    }
  }
  return selected;
}

function formatMarkdownCell(cell: string | undefined): string {
  return (cell ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' ').trim();
}

/**
 * Formats a .pptx deck as clean Markdown for AI analysis.
 */
export async function readPptxText(
  filePath: string,
  slideRange?: string,
  maxChars = 40000,
): Promise<{ text: string; truncated: boolean }> {
  const deck = await loadPptxForViewer(filePath);
  const wanted = parseSlideRange(slideRange, deck.slideCount);
  const parts: string[] = [`幻灯片总数: ${deck.slideCount}`];

  for (const slide of deck.slides) {
    if (!wanted.has(slide.index)) continue;
    parts.push(`\n## Slide ${slide.index}: ${slide.title}`);
    for (const el of slide.elements) {
      if (el.type === 'text') {
        for (const p of el.paragraphs) {
          const line = p.runs.map((r) => r.text).join('').trim();
          if (line) parts.push(`- ${line}`);
        }
      } else if (el.type === 'table' && el.rows.length > 0) {
        const cols = Math.max(1, ...el.rows.map((r) => r.length));
        const formatRow = (row: string[]) =>
          `| ${Array.from({ length: cols }, (_, idx) => formatMarkdownCell(row[idx])).join(' | ')} |`;
        parts.push(formatRow(el.rows[0]));
        parts.push(`| ${Array.from({ length: cols }, () => '---').join(' | ')} |`);
        for (const row of el.rows.slice(1)) {
          parts.push(formatRow(row));
        }
      }
    }
    if (slide.notes) {
      parts.push(`> 演讲者备注: ${slide.notes}`);
    }
  }

  let text = parts.join('\n');
  let truncated = false;
  if (text.length > maxChars) {
    text = `${text.slice(0, maxChars)}\n\n...[已截断，超过 ${maxChars} 字符限制]`;
    truncated = true;
  }
  return { text, truncated };
}
