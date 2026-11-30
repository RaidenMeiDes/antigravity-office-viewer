import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';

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

const MAX_IMAGE_BYTES = 3 * 1024 * 1024;
const DEFAULT_CX = 9144000;
const DEFAULT_CY = 5143500;

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: '@_',
  trimValues: false,
  parseTagValue: false,
});

function asArray<T>(val: T | T[] | undefined | null): T[] {
  if (val === undefined || val === null) return [];
  return Array.isArray(val) ? val : [val];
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

function extractTextFromParagraphNode(pNode: any): {
  runs: PptxRun[];
  align?: string;
} {
  const runs: PptxRun[] = [];
  const align = pNode?.['a:pPr']?.['@_algn'];

  for (const r of asArray(pNode?.['a:r'])) {
    const rawT = r?.['a:t'];
    const text =
      typeof rawT === 'string'
        ? rawT
        : typeof rawT?.['#text'] === 'string'
          ? rawT['#text']
          : '';
    if (!text) continue;
    const rPr = r?.['a:rPr'];
    const bold = rPr?.['@_b'] === '1' || rPr?.['@_b'] === 'true';
    const szRaw = rPr?.['@_sz'];
    const fontSizePt = szRaw ? Number(szRaw) / 100 : undefined;
    const srgb = rPr?.['a:solidFill']?.['a:srgbClr']?.['@_val'];
    runs.push({
      text,
      bold,
      fontSizePt,
      color: srgb ? `#${srgb}` : undefined,
    });
  }

  for (const f of asArray(pNode?.['a:fld'])) {
    const rawT = f?.['a:t'];
    const text = typeof rawT === 'string' ? rawT : rawT?.['#text'] || '';
    if (text) runs.push({ text });
  }

  return { runs, align };
}

function extractBoxPct(
  xfrm: any,
  slideCx: number,
  slideCy: number,
): { x: number; y: number; w: number; h: number } {
  const off = xfrm?.['a:off'];
  const ext = xfrm?.['a:ext'];
  const x = Number(off?.['@_x'] ?? 0);
  const y = Number(off?.['@_y'] ?? 0);
  const cx = Number(ext?.['@_cx'] ?? slideCx * 0.5);
  const cy = Number(ext?.['@_cy'] ?? slideCy * 0.15);
  return {
    x: Math.max(0, Math.min(98, (x / slideCx) * 100)),
    y: Math.max(0, Math.min(98, (y / slideCy) * 100)),
    w: Math.max(4, Math.min(100, (cx / slideCx) * 100)),
    h: Math.max(3, Math.min(100, (cy / slideCy) * 100)),
  };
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

async function parseSlideTree(
  spTree: any,
  zip: JSZip,
  slidePath: string,
  rels: Map<string, { type: string; target: string }>,
  slideCx: number,
  slideCy: number,
  elements: PptxElement[],
): Promise<void> {
  if (!spTree) return;

  for (const sp of asArray(spTree['p:sp'])) {
    const phType = sp?.['p:nvSpPr']?.['p:nvPr']?.['p:ph']?.['@_type'] || '';
    const isTitle = phType === 'title' || phType === 'ctrTitle';
    const xfrm = sp?.['p:spPr']?.['a:xfrm'];
    const box = extractBoxPct(xfrm, slideCx, slideCy);
    const paragraphs = asArray(sp?.['p:txBody']?.['a:p'])
      .map(extractTextFromParagraphNode)
      .filter((p) => p.runs.length > 0);
    if (paragraphs.length > 0) {
      elements.push({ type: 'text', ...box, isTitle, paragraphs });
    }
  }

  for (const gf of asArray(spTree['p:graphicFrame'])) {
    const xfrm = gf?.['p:xfrm'];
    const box = extractBoxPct(xfrm, slideCx, slideCy);
    const tbl = gf?.['a:graphic']?.['a:graphicData']?.['a:tbl'];
    if (tbl) {
      const rows: string[][] = [];
      for (const tr of asArray(tbl['a:tr'])) {
        const cells = asArray(tr['a:tc']).map((tc) =>
          asArray(tc?.['a:txBody']?.['a:p'])
            .map((p) => collectTextFromNode(p))
            .join(' ')
            .trim(),
        );
        if (cells.length > 0) rows.push(cells);
      }
      if (rows.length > 0) {
        elements.push({ type: 'table', ...box, rows });
      }
    }
  }

  for (const pic of asArray(spTree['p:pic'])) {
    const embedId = pic?.['p:blipFill']?.['a:blip']?.['@_r:embed'];
    if (!embedId) continue;
    const rel = rels.get(embedId);
    if (!rel) continue;
    const mediaPath = resolveZipTarget(slidePath, rel.target);
    const mediaFile = zip.file(mediaPath);
    if (!mediaFile) continue;
    const buf = await mediaFile.async('nodebuffer');
    if (buf.byteLength > MAX_IMAGE_BYTES) continue;

    const ext = path.posix.extname(mediaPath).toLowerCase().slice(1);
    const mime =
      ext === 'png'
        ? 'image/png'
        : ext === 'jpg' || ext === 'jpeg'
          ? 'image/jpeg'
          : ext === 'gif'
            ? 'image/gif'
            : ext === 'webp'
              ? 'image/webp'
              : ext === 'svg'
                ? 'image/svg+xml'
                : 'image/png';
    const box = extractBoxPct(pic?.['p:spPr']?.['a:xfrm'], slideCx, slideCy);
    elements.push({
      type: 'image',
      ...box,
      dataUri: `data:${mime};base64,${buf.toString('base64')}`,
    });
  }

  for (const grp of asArray(spTree['p:grpSp'])) {
    await parseSlideTree(grp, zip, slidePath, rels, slideCx, slideCy, elements);
  }
}

/**
 * Parses a .pptx deck into structured slides, visual elements, embedded images, and notes.
 */
export async function loadPptxForViewer(
  filePath: string,
): Promise<PptxViewerPayload> {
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

  const slides: PptxSlide[] = [];
  for (let i = 0; i < slidePaths.length; i++) {
    const slidePath = slidePaths[i];
    const slideFile = zip.file(slidePath);
    if (!slideFile) continue;

    const slideParsed = xmlParser.parse(await slideFile.async('string'));
    const spTree = slideParsed?.['p:sld']?.['p:cSld']?.['p:spTree'];
    const slideRels = await readRelsMap(zip, slidePath);

    const elements: PptxElement[] = [];
    await parseSlideTree(
      spTree,
      zip,
      slidePath,
      slideRels,
      slideCx,
      slideCy,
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
        const cols = Math.max(...el.rows.map((r) => r.length));
        parts.push(`| ${el.rows[0].join(' | ')} |`);
        parts.push(`| ${Array.from({ length: cols }, () => '---').join(' | ')} |`);
        for (const row of el.rows.slice(1)) {
          parts.push(`| ${row.join(' | ')} |`);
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
