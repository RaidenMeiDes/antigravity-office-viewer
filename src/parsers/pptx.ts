import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { XMLParser } from 'fast-xml-parser';
import { assertFileSizeLimit } from '../win-helpers.js';

export interface PptxRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  baseline?: number;
  fontSizePt?: number;
  color?: string;
}

export interface PptxParagraph {
  runs: PptxRun[];
  align?: string;
  bullet?: string;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineSpacingPt?: number;
  lineSpacingPct?: number;
  marginLeftPx?: number;
  indentPx?: number;
}

export interface PptxBoxInsetsPx {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface PptxTextElement {
  type: 'text';
  x: number;
  y: number;
  w: number;
  h: number;
  isTitle: boolean;
  paragraphs: PptxParagraph[];
  prstGeom?: string;
  fillColor?: string;
  strokeColor?: string;
  strokeWidthPx?: number;
  strokeDash?: string;
  insetsPx?: PptxBoxInsetsPx;
  valign?: 't' | 'ctr' | 'b';
}

export interface PptxTableCellStyle {
  bg?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  fontSizePt?: number;
  align?: string;
  borderColor?: string;
}

export interface PptxTableElement {
  type: 'table';
  x: number;
  y: number;
  w: number;
  h: number;
  rows: string[][];
  colWidthsPct?: number[];
  cellStyles?: PptxTableCellStyle[][];
}

export interface PptxImageElement {
  type: 'image';
  x: number;
  y: number;
  w: number;
  h: number;
  imageId: string;
  dataUri?: string;
}

export interface PptxShapeElement {
  type: 'shape';
  x: number;
  y: number;
  w: number;
  h: number;
  prstGeom?: string;
  fillColor?: string;
  strokeColor?: string;
  strokeWidthPx?: number;
  strokeDash?: string;
  flipH?: boolean;
  flipV?: boolean;
}

export type PptxElement =
  | PptxTextElement
  | PptxTableElement
  | PptxImageElement
  | PptxShapeElement;

export interface PptxSlide {
  index: number;
  title: string;
  elements: PptxElement[];
  notes: string;
  plainText: string;
  bgColor?: string;
  bgImageId?: string;
  bgImageDataUri?: string;
}

export interface PptxViewerPayload {
  kind: 'ppt';
  slideCount: number;
  aspectRatio: number;
  slideWidthPx: number;
  slideHeightPx: number;
  media: Record<string, string>;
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
  nextId: number;
  /** mediaPath -> imageId (or null when skipped), so shared media is encoded & budgeted once */
  pathToId: Map<string, string | null>;
  media: Record<string, string>;
}

interface RunDefaults {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  baseline?: number;
  fontSizePt?: number;
  color?: string;
}

interface ShapeVisuals {
  prstGeom?: string;
  fillColor?: string;
  hasExplicitNoFill?: boolean;
  strokeColor?: string;
  hasExplicitNoStroke?: boolean;
  strokeWidthPx?: number;
  strokeDash?: string;
}

interface BoxRect {
  x: number;
  y: number;
  w: number;
  h: number;
  flipH?: boolean;
  flipV?: boolean;
}

interface PlaceholderDefaults {
  box?: BoxRect;
  visuals?: ShapeVisuals;
  bodyProps?: {
    insetsPx?: PptxBoxInsetsPx;
    valign?: 't' | 'ctr' | 'b';
  };
  lstStyle?: Map<number, RunDefaults>;
}

interface ParsedTemplatePart {
  hasOwnBg: boolean;
  bgColor?: string;
  bgImageId?: string;
  placeholders: Map<string, PlaceholderDefaults>;
  decorElements: PptxElement[];
  showMasterSp: boolean;
  rels: Map<string, { type: string; target: string }>;
  titleStyle?: Map<number, RunDefaults>;
  bodyStyle?: Map<number, RunDefaults>;
}

type OrderedNode = Record<string, any>;
type ThemeColorMap = Map<string, string>;

const EMU_PER_PX = 9525;
const MAX_IMAGE_BYTES = 5 * 1024 * 1024;
const MAX_TOTAL_IMAGE_BYTES = 30 * 1024 * 1024;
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

async function readThemeColorMap(zip: JSZip): Promise<ThemeColorMap> {
  const map: ThemeColorMap = new Map([
    ['dk1', '#000000'],
    ['tx1', '#000000'],
    ['lt1', '#FFFFFF'],
    ['bg1', '#FFFFFF'],
    ['dk2', '#1F497D'],
    ['tx2', '#1F497D'],
    ['lt2', '#EEECE1'],
    ['bg2', '#EEECE1'],
  ]);
  const themeFile = zip.file('ppt/theme/theme1.xml');
  if (!themeFile) return map;
  try {
    const parsed = xmlParser.parse(await themeFile.async('string'));
    const clrScheme = parsed?.['a:theme']?.['a:themeElements']?.['a:clrScheme'];
    if (!clrScheme || typeof clrScheme !== 'object') return map;
    for (const key of Object.keys(clrScheme)) {
      if (!key.startsWith('a:')) continue;
      const slot = key.slice(2);
      const entry = clrScheme[key];
      const hex =
        entry?.['a:srgbClr']?.['@_val'] ||
        entry?.['a:sysClr']?.['@_lastClr'];
      if (typeof hex === 'string' && /^[0-9a-f]{6}$/i.test(hex)) {
        map.set(slot, `#${hex.toUpperCase()}`);
      }
    }
    if (map.has('dk1')) map.set('tx1', map.get('dk1')!);
    if (map.has('lt1')) map.set('bg1', map.get('lt1')!);
    if (map.has('dk2')) map.set('tx2', map.get('dk2')!);
    if (map.has('lt2')) map.set('bg2', map.get('lt2')!);
  } catch {}
  return map;
}

function hexWithAlpha(hex: string, alphaNode: OrderedNode | undefined): string {
  const alphaVal = getAttrs(alphaNode)['@_val'];
  if (!alphaVal) return hex;
  const pct = Number(alphaVal) / 100000;
  if (!Number.isFinite(pct) || pct >= 0.999) return hex;
  const clean = hex.replace('#', '');
  if (clean.length !== 6) return hex;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${Math.max(0, Math.min(1, pct)).toFixed(3)})`;
}

function extractColorFromSolidFill(
  solidFillNode: OrderedNode | undefined,
  themeColors: ThemeColorMap,
): string | undefined {
  if (!solidFillNode) return undefined;
  const children = getChildren(solidFillNode);
  const srgb = findChild(children, 'a:srgbClr');
  if (srgb) {
    const val = getAttrs(srgb)['@_val'];
    if (val && /^[0-9a-f]{6}$/i.test(val)) {
      const alpha = findChild(getChildren(srgb), 'a:alpha');
      return hexWithAlpha(`#${val.toUpperCase()}`, alpha);
    }
  }
  const scheme = findChild(children, 'a:schemeClr');
  if (scheme) {
    const val = getAttrs(scheme)['@_val'];
    const resolved = val ? themeColors.get(val) : undefined;
    if (resolved) {
      const alpha = findChild(getChildren(scheme), 'a:alpha');
      return hexWithAlpha(resolved, alpha);
    }
  }
  return undefined;
}

function extractShapeVisuals(
  spPrNode: OrderedNode | undefined,
  themeColors: ThemeColorMap,
): ShapeVisuals {
  if (!spPrNode) return {};
  const children = getChildren(spPrNode);
  const prstGeomNode = findChild(children, 'a:prstGeom');
  const prstGeom = getAttrs(prstGeomNode)['@_prst'];

  const hasExplicitNoFill = Boolean(findChild(children, 'a:noFill'));
  const solidFill = findChild(children, 'a:solidFill');
  const fillColor = hasExplicitNoFill
    ? undefined
    : extractColorFromSolidFill(solidFill, themeColors);

  const lnNode = findChild(children, 'a:ln');
  let strokeColor: string | undefined;
  let hasExplicitNoStroke = false;
  let strokeWidthPx: number | undefined;
  let strokeDash: string | undefined;
  if (lnNode) {
    const lnChildren = getChildren(lnNode);
    const lnNoFill = Boolean(findChild(lnChildren, 'a:noFill'));
    const lnFill = findChild(lnChildren, 'a:solidFill');
    if (lnNoFill) {
      hasExplicitNoStroke = true;
    } else if (lnFill) {
      strokeColor = extractColorFromSolidFill(lnFill, themeColors);
      if (strokeColor) {
        const wRaw = Number(getAttrs(lnNode)['@_w'] || '');
        strokeWidthPx =
          Number.isFinite(wRaw) && wRaw > 0
            ? Math.max(0.75, +(wRaw / EMU_PER_PX).toFixed(2))
            : 1;
        const prstDash = findChild(lnChildren, 'a:prstDash');
        strokeDash = getAttrs(prstDash)['@_val'];
      }
    }
  }

  return {
    prstGeom,
    fillColor,
    hasExplicitNoFill: hasExplicitNoFill || undefined,
    strokeColor,
    hasExplicitNoStroke: hasExplicitNoStroke || undefined,
    strokeWidthPx,
    strokeDash,
  };
}

function mergeVisuals(
  own: ShapeVisuals,
  layout?: ShapeVisuals,
  master?: ShapeVisuals,
): {
  prstGeom?: string;
  fillColor?: string;
  strokeColor?: string;
  strokeWidthPx?: number;
  strokeDash?: string;
} {
  const prstGeom = own.prstGeom ?? layout?.prstGeom ?? master?.prstGeom;

  let fillColor = own.fillColor;
  if (!fillColor && !own.hasExplicitNoFill) {
    if (layout?.fillColor) fillColor = layout.fillColor;
    else if (!layout?.hasExplicitNoFill && master?.fillColor) {
      fillColor = master.fillColor;
    }
  }

  let strokeColor = own.strokeColor;
  let strokeWidthPx = own.strokeWidthPx;
  let strokeDash = own.strokeDash;
  if (!strokeColor && !own.hasExplicitNoStroke) {
    if (layout?.strokeColor) {
      strokeColor = layout.strokeColor;
      strokeWidthPx = layout.strokeWidthPx;
      strokeDash = layout.strokeDash;
    } else if (!layout?.hasExplicitNoStroke && master?.strokeColor) {
      strokeColor = master.strokeColor;
      strokeWidthPx = master.strokeWidthPx;
      strokeDash = master.strokeDash;
    }
  }

  return { prstGeom, fillColor, strokeColor, strokeWidthPx, strokeDash };
}

function extractRunProps(
  rPrNode: OrderedNode | undefined,
  themeColors: ThemeColorMap,
  defaults?: RunDefaults,
): RunDefaults {
  const attrs = getAttrs(rPrNode);
  const bAttr = attrs['@_b'];
  const bold =
    bAttr === '1' || bAttr === 'true'
      ? true
      : bAttr === '0' || bAttr === 'false'
        ? false
        : defaults?.bold;

  const iAttr = attrs['@_i'];
  const italic =
    iAttr === '1' || iAttr === 'true'
      ? true
      : iAttr === '0' || iAttr === 'false'
        ? false
        : defaults?.italic;

  const uAttr = attrs['@_u'];
  const underline =
    uAttr !== undefined ? uAttr !== 'none' : defaults?.underline;

  const baseRaw = attrs['@_baseline'];
  let baseline = defaults?.baseline;
  if (baseRaw !== undefined && Number.isFinite(Number(baseRaw))) {
    const n = Number(baseRaw);
    baseline = n !== 0 ? n : undefined;
  }

  const szRaw = attrs['@_sz'];
  const parsedSz = szRaw ? Number(szRaw) / 100 : undefined;
  const fontSizePt =
    parsedSz !== undefined && Number.isFinite(parsedSz)
      ? parsedSz
      : defaults?.fontSizePt;

  const solidFill = findChild(getChildren(rPrNode), 'a:solidFill');
  const color = extractColorFromSolidFill(solidFill, themeColors) ?? defaults?.color;
  return {
    bold,
    italic,
    underline,
    baseline,
    fontSizePt,
    color,
  };
}

function extractListStyleMap(
  styleContainer: OrderedNode | undefined,
  themeColors: ThemeColorMap,
): Map<number, RunDefaults> | undefined {
  if (!styleContainer) return undefined;
  const map = new Map<number, RunDefaults>();
  for (const child of getChildren(styleContainer)) {
    const tag = getTagName(child);
    if (!tag) continue;
    let lvl = -1;
    if (tag === 'a:defPPr') {
      lvl = 0;
    } else {
      const m = tag.match(/^a:lvl(\d)pPr$/);
      if (m) lvl = Number(m[1]);
    }
    if (lvl < 0) continue;
    const defRPr = findChild(getChildren(child), 'a:defRPr');
    if (defRPr) {
      map.set(lvl, extractRunProps(defRPr, themeColors));
    }
  }
  return map.size > 0 ? map : undefined;
}

function mergeRunDefaults(...layers: Array<RunDefaults | undefined>): RunDefaults | undefined {
  let out: RunDefaults | undefined;
  for (const layer of layers) {
    if (!layer) continue;
    if (!out) {
      out = { ...layer };
      continue;
    }
    if (layer.bold !== undefined) out.bold = layer.bold;
    if (layer.italic !== undefined) out.italic = layer.italic;
    if (layer.underline !== undefined) out.underline = layer.underline;
    if (layer.baseline !== undefined) out.baseline = layer.baseline;
    if (layer.fontSizePt !== undefined) out.fontSizePt = layer.fontSizePt;
    if (layer.color !== undefined) out.color = layer.color;
  }
  return out;
}

function pickStyleForLevel(
  map: Map<number, RunDefaults> | undefined,
  level1Based: number,
): RunDefaults | undefined {
  if (!map) return undefined;
  return map.get(level1Based) ?? map.get(1) ?? map.get(0);
}

function extractOrderedParagraph(
  pNode: OrderedNode,
  themeColors: ThemeColorMap,
  lstStyle?: Map<number, RunDefaults>,
  fallbackStyle?: RunDefaults,
): PptxParagraph {
  const runs: PptxRun[] = [];
  const children = getChildren(pNode);
  const pPr = findChild(children, 'a:pPr');
  const pPrAttrs = getAttrs(pPr);
  const align = pPrAttrs['@_algn'];
  const pPrChildren = getChildren(pPr);
  const level1Based = (Number(pPrAttrs['@_lvl'] || '0') || 0) + 1;
  const pDefRPr = findChild(pPrChildren, 'a:defRPr');
  const pDef = pDefRPr ? extractRunProps(pDefRPr, themeColors) : undefined;
  const baseDefaults = mergeRunDefaults(
    fallbackStyle,
    pickStyleForLevel(lstStyle, level1Based),
    pDef,
  );

  const marLRaw = pPrAttrs['@_marL'];
  const indentRaw = pPrAttrs['@_indent'];
  const marginLeftPx =
    marLRaw !== undefined && Number.isFinite(Number(marLRaw))
      ? +(Number(marLRaw) / EMU_PER_PX).toFixed(2)
      : undefined;
  const indentPx =
    indentRaw !== undefined && Number.isFinite(Number(indentRaw))
      ? +(Number(indentRaw) / EMU_PER_PX).toFixed(2)
      : undefined;

  let bullet: string | undefined;
  if (!findChild(pPrChildren, 'a:buNone')) {
    const buChar = findChild(pPrChildren, 'a:buChar');
    const ch = getAttrs(buChar)['@_char'];
    if (ch) bullet = ch;
  }

  const spcBefNode = findChild(pPrChildren, 'a:spcBef');
  const spcBefPts = getAttrs(findChild(getChildren(spcBefNode), 'a:spcPts'))['@_val'];
  const spaceBeforePt =
    spcBefPts !== undefined && Number.isFinite(Number(spcBefPts))
      ? Number(spcBefPts) / 100
      : undefined;

  const spcAftNode = findChild(pPrChildren, 'a:spcAft');
  const spcAftPts = getAttrs(findChild(getChildren(spcAftNode), 'a:spcPts'))['@_val'];
  const spaceAfterPt =
    spcAftPts !== undefined && Number.isFinite(Number(spcAftPts))
      ? Number(spcAftPts) / 100
      : undefined;

  const lnSpcNode = findChild(pPrChildren, 'a:lnSpc');
  const lnSpcChildren = getChildren(lnSpcNode);
  const lnSpcPtsRaw = getAttrs(findChild(lnSpcChildren, 'a:spcPts'))['@_val'];
  const lnSpcPctRaw = getAttrs(findChild(lnSpcChildren, 'a:spcPct'))['@_val'];
  const lineSpacingPt =
    lnSpcPtsRaw !== undefined && Number.isFinite(Number(lnSpcPtsRaw))
      ? Number(lnSpcPtsRaw) / 100
      : undefined;
  const lineSpacingPct =
    lnSpcPctRaw !== undefined && Number.isFinite(Number(lnSpcPctRaw))
      ? Number(lnSpcPctRaw) / 100000
      : undefined;

  for (const child of children) {
    if (Object.prototype.hasOwnProperty.call(child, 'a:r')) {
      const rChildren = getChildren(child);
      const tNode = findChild(rChildren, 'a:t');
      const text = extractOrderedTextContent(tNode);
      if (!text) continue;
      const rPr = findChild(rChildren, 'a:rPr');
      const props = extractRunProps(rPr, themeColors, baseDefaults);
      runs.push({
        text,
        bold: props.bold,
        italic: props.italic || undefined,
        underline: props.underline || undefined,
        baseline: props.baseline,
        fontSizePt: props.fontSizePt,
        color: props.color,
      });
    } else if (Object.prototype.hasOwnProperty.call(child, 'a:fld')) {
      const fChildren = getChildren(child);
      const tNode = findChild(fChildren, 'a:t');
      const text = extractOrderedTextContent(tNode);
      if (!text) continue;
      const rPr = findChild(fChildren, 'a:rPr');
      const props = extractRunProps(rPr, themeColors, baseDefaults);
      runs.push({
        text,
        bold: props.bold,
        italic: props.italic || undefined,
        underline: props.underline || undefined,
        baseline: props.baseline,
        fontSizePt: props.fontSizePt,
        color: props.color,
      });
    } else if (Object.prototype.hasOwnProperty.call(child, 'a:br')) {
      runs.push({ text: '\n' });
    }
  }

  return {
    runs,
    align,
    bullet,
    spaceBeforePt,
    spaceAfterPt,
    lineSpacingPt,
    lineSpacingPct,
    marginLeftPx,
    indentPx,
  };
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

function hasExplicitXfrm(xfrmNode: OrderedNode | undefined): boolean {
  if (!xfrmNode) return false;
  const children = getChildren(xfrmNode);
  return Boolean(findChild(children, 'a:off') || findChild(children, 'a:ext'));
}

function extractBoxPct(
  xfrmNode: OrderedNode | undefined,
  slideCx: number,
  slideCy: number,
  transform: CoordTransform,
): BoxRect {
  const xfrmAttrs = getAttrs(xfrmNode);
  const xfrmChildren = getChildren(xfrmNode);
  const offAttrs = getAttrs(findChild(xfrmChildren, 'a:off'));
  const extAttrs = getAttrs(findChild(xfrmChildren, 'a:ext'));

  const localX = Number(offAttrs['@_x'] ?? 0);
  const localY = Number(offAttrs['@_y'] ?? 0);
  const localCx =
    extAttrs['@_cx'] !== undefined ? Number(extAttrs['@_cx']) : slideCx * 0.5;
  const localCy =
    extAttrs['@_cy'] !== undefined ? Number(extAttrs['@_cy']) : slideCy * 0.15;

  const worldX = transform.offsetX + localX * transform.scaleX;
  const worldY = transform.offsetY + localY * transform.scaleY;
  const worldCx = localCx * transform.scaleX;
  const worldCy = localCy * transform.scaleY;

  return {
    x: Math.max(0, Math.min(100, (worldX / slideCx) * 100)),
    y: Math.max(0, Math.min(100, (worldY / slideCy) * 100)),
    w: Math.max(0, Math.min(100, (worldCx / slideCx) * 100)),
    h: Math.max(0, Math.min(100, (worldCy / slideCy) * 100)),
    flipH: xfrmAttrs['@_flipH'] === '1' || undefined,
    flipV: xfrmAttrs['@_flipV'] === '1' || undefined,
  };
}

function extractBodyProps(txBodyNode: OrderedNode | undefined): {
  insetsPx?: PptxBoxInsetsPx;
  valign?: 't' | 'ctr' | 'b';
} {
  const bodyPr = findChild(getChildren(txBodyNode), 'a:bodyPr');
  if (!bodyPr) return {};
  const attrs = getAttrs(bodyPr);
  const toPx = (raw: string | undefined, fallbackPx: number) =>
    raw !== undefined && Number.isFinite(Number(raw))
      ? +(Number(raw) / EMU_PER_PX).toFixed(2)
      : fallbackPx;
  const anchorRaw = attrs['@_anchor'];
  const valign =
    anchorRaw === 'ctr' || anchorRaw === 'b' || anchorRaw === 't'
      ? anchorRaw
      : undefined;

  return {
    insetsPx: {
      left: toPx(attrs['@_lIns'], 9.6),
      top: toPx(attrs['@_tIns'], 4.8),
      right: toPx(attrs['@_rIns'], 9.6),
      bottom: toPx(attrs['@_bIns'], 4.8),
    },
    valign,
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

function mergeBodyProps(
  own: { insetsPx?: PptxBoxInsetsPx; valign?: 't' | 'ctr' | 'b' },
  layout?: { insetsPx?: PptxBoxInsetsPx; valign?: 't' | 'ctr' | 'b' },
  master?: { insetsPx?: PptxBoxInsetsPx; valign?: 't' | 'ctr' | 'b' },
): { insetsPx?: PptxBoxInsetsPx; valign?: 't' | 'ctr' | 'b' } {
  return {
    insetsPx: own.insetsPx ?? layout?.insetsPx ?? master?.insetsPx,
    valign: own.valign ?? layout?.valign ?? master?.valign,
  };
}

function mergeLstStyleMaps(
  ...maps: Array<Map<number, RunDefaults> | undefined>
): Map<number, RunDefaults> | undefined {
  const out = new Map<number, RunDefaults>();
  for (const m of maps) {
    if (!m) continue;
    for (const [lvl, props] of m.entries()) {
      out.set(lvl, mergeRunDefaults(out.get(lvl), props) || props);
    }
  }
  return out.size > 0 ? out : undefined;
}

const PH_TYPE_ALIASES: Record<string, string[]> = {
  ctrTitle: ['title'],
  title: ['ctrTitle'],
  subTitle: ['body', 'obj'],
  body: ['obj', 'subTitle'],
  obj: ['body'],
};

function lookupPlaceholder(
  map: Map<string, PlaceholderDefaults> | undefined,
  phType: string,
  phIdx: string,
): PlaceholderDefaults | undefined {
  if (!map) return undefined;
  if (phIdx) {
    const byIdx = map.get(`idx:${phIdx}`);
    if (byIdx) return byIdx;
  }
  if (phType) {
    const byType = map.get(`type:${phType}`);
    if (byType) return byType;
    for (const alias of PH_TYPE_ALIASES[phType] || []) {
      const byAlias = map.get(`type:${alias}`);
      if (byAlias) return byAlias;
    }
  }
  return undefined;
}

async function readEmbeddedImageId(
  zip: JSZip,
  partPath: string,
  rels: Map<string, { type: string; target: string }>,
  embedId: string | undefined,
  imageBudget: ImageBudget,
): Promise<string | undefined> {
  if (!embedId) return undefined;
  const rel = rels.get(embedId);
  if (!rel) return undefined;
  const mediaPath = resolveZipTarget(partPath, rel.target);
  const ext = path.posix.extname(mediaPath).toLowerCase().slice(1);
  const mime = SUPPORTED_IMAGE_MIMES[ext];
  if (!mime) return undefined;

  const mediaFile = zip.file(mediaPath);
  if (!mediaFile) return undefined;
  if (imageBudget.pathToId.has(mediaPath)) {
    return imageBudget.pathToId.get(mediaPath) ?? undefined;
  }
  const buf = await mediaFile.async('nodebuffer');
  if (
    buf.byteLength > MAX_IMAGE_BYTES ||
    imageBudget.usedBytes + buf.byteLength > MAX_TOTAL_IMAGE_BYTES
  ) {
    imageBudget.pathToId.set(mediaPath, null);
    return undefined;
  }
  imageBudget.usedBytes += buf.byteLength;
  const id = `m${++imageBudget.nextId}`;
  imageBudget.media[id] = `data:${mime};base64,${buf.toString('base64')}`;
  imageBudget.pathToId.set(mediaPath, id);
  return id;
}

async function parseSlideBackground(
  cSldNode: OrderedNode | undefined,
  zip: JSZip,
  partPath: string,
  rels: Map<string, { type: string; target: string }>,
  themeColors: ThemeColorMap,
  imageBudget: ImageBudget,
): Promise<{ hasOwnBg: boolean; bgColor?: string; bgImageId?: string }> {
  const bgNode = findChild(getChildren(cSldNode), 'p:bg');
  if (!bgNode) return { hasOwnBg: false };
  const bgChildren = getChildren(bgNode);
  const bgPrNode = findChild(bgChildren, 'p:bgPr');
  if (bgPrNode) {
    const bgPrChildren = getChildren(bgPrNode);
    const hasNoFill = Boolean(findChild(bgPrChildren, 'a:noFill'));
    const solidFill = findChild(bgPrChildren, 'a:solidFill');
    const bgColor = hasNoFill
      ? undefined
      : extractColorFromSolidFill(solidFill, themeColors);

    let bgImageId: string | undefined;
    const blipFill = findChild(bgPrChildren, 'a:blipFill');
    if (blipFill) {
      const blip = findChild(getChildren(blipFill), 'a:blip');
      const embedId = getAttrs(blip)['@_r:embed'];
      bgImageId = await readEmbeddedImageId(
        zip,
        partPath,
        rels,
        embedId,
        imageBudget,
      );
    }
    return { hasOwnBg: true, bgColor, bgImageId };
  }

  const bgRefNode = findChild(bgChildren, 'p:bgRef');
  if (bgRefNode) {
    return {
      hasOwnBg: true,
      bgColor: extractColorFromSolidFill(bgRefNode, themeColors),
    };
  }
  return { hasOwnBg: true };
}

interface InheritanceContext {
  layout?: ParsedTemplatePart;
  master?: ParsedTemplatePart;
  collectTemplate?: {
    placeholders: Map<string, PlaceholderDefaults>;
    decorElements: PptxElement[];
  };
}

async function parseTemplatePart(
  partPath: string,
  rootTag: 'p:sldLayout' | 'p:sldMaster',
  zip: JSZip,
  themeColors: ThemeColorMap,
  slideCx: number,
  slideCy: number,
  imageBudget: ImageBudget,
  cache: Map<string, ParsedTemplatePart | null>,
): Promise<ParsedTemplatePart | undefined> {
  if (cache.has(partPath)) {
    return cache.get(partPath) ?? undefined;
  }
  const file = zip.file(partPath);
  if (!file) {
    cache.set(partPath, null);
    return undefined;
  }

  const ordered = orderedXmlParser.parse(await file.async('string')) as OrderedNode[];
  const rootNode = findChild(ordered, rootTag);
  const showMasterSp = getAttrs(rootNode)['@_showMasterSp'] !== '0';
  const rootChildren = getChildren(rootNode);
  const cSldNode = findChild(rootChildren, 'p:cSld');
  const spTreeNode = findChild(getChildren(cSldNode), 'p:spTree');
  const rels = await readRelsMap(zip, partPath);
  const { hasOwnBg, bgColor, bgImageId } = await parseSlideBackground(
    cSldNode,
    zip,
    partPath,
    rels,
    themeColors,
    imageBudget,
  );

  let titleStyle: Map<number, RunDefaults> | undefined;
  let bodyStyle: Map<number, RunDefaults> | undefined;
  if (rootTag === 'p:sldMaster') {
    const txStyles = findChild(rootChildren, 'p:txStyles');
    const txChildren = getChildren(txStyles);
    titleStyle = extractListStyleMap(findChild(txChildren, 'p:titleStyle'), themeColors);
    bodyStyle = extractListStyleMap(findChild(txChildren, 'p:bodyStyle'), themeColors);
  }

  const placeholders = new Map<string, PlaceholderDefaults>();
  const decorElements: PptxElement[] = [];
  const identity: CoordTransform = { offsetX: 0, offsetY: 0, scaleX: 1, scaleY: 1 };
  await parseSlideTreeOrdered(
    spTreeNode,
    zip,
    partPath,
    rels,
    themeColors,
    slideCx,
    slideCy,
    identity,
    imageBudget,
    decorElements,
    { collectTemplate: { placeholders, decorElements } },
  );

  const parsed: ParsedTemplatePart = {
    hasOwnBg,
    bgColor,
    bgImageId,
    placeholders,
    decorElements,
    showMasterSp,
    rels,
    titleStyle,
    bodyStyle,
  };
  cache.set(partPath, parsed);
  return parsed;
}

async function parseSlideTreeOrdered(
  containerNode: OrderedNode | undefined,
  zip: JSZip,
  slidePath: string,
  rels: Map<string, { type: string; target: string }>,
  themeColors: ThemeColorMap,
  slideCx: number,
  slideCy: number,
  transform: CoordTransform,
  imageBudget: ImageBudget,
  elements: PptxElement[],
  ctx: InheritanceContext = {},
): Promise<void> {
  if (!containerNode) return;

  for (const child of getChildren(containerNode)) {
    const tag = getTagName(child);
    if (!tag) continue;

    if (tag === 'p:sp' || tag === 'p:cxnSp') {
      const spChildren = getChildren(child);
      const nvSpPr = findChild(spChildren, tag === 'p:cxnSp' ? 'p:nvCxnSpPr' : 'p:nvSpPr');
      const nvPr = findChild(getChildren(nvSpPr), 'p:nvPr');
      const ph = findChild(getChildren(nvPr), 'p:ph');
      const hasPh = Boolean(ph);
      const phAttrs = getAttrs(ph);
      const phType = phAttrs['@_type'] || '';
      const phIdx = phAttrs['@_idx'] || '';
      const isTitle = phType === 'title' || phType === 'ctrTitle';

      const spPr = findChild(spChildren, 'p:spPr');
      const xfrm = findChild(getChildren(spPr), 'a:xfrm');
      const explicitXfrm = hasExplicitXfrm(xfrm);
      const visuals = extractShapeVisuals(spPr, themeColors);
      const txBody = findChild(spChildren, 'p:txBody');
      const bodyProps = extractBodyProps(txBody);
      const ownLstStyle = extractListStyleMap(
        findChild(getChildren(txBody), 'a:lstStyle'),
        themeColors,
      );

      if (ctx.collectTemplate) {
        if (hasPh) {
          const entry: PlaceholderDefaults = {
            box: explicitXfrm ? extractBoxPct(xfrm, slideCx, slideCy, transform) : undefined,
            visuals,
            bodyProps,
            lstStyle: ownLstStyle,
          };
          if (phIdx) {
            ctx.collectTemplate.placeholders.set(`idx:${phIdx}`, entry);
          }
          if (phType && !ctx.collectTemplate.placeholders.has(`type:${phType}`)) {
            ctx.collectTemplate.placeholders.set(`type:${phType}`, entry);
          }
          if (!phType && !phIdx && !ctx.collectTemplate.placeholders.has('type:body')) {
            ctx.collectTemplate.placeholders.set('type:body', entry);
          }
        } else {
          const hasText = findChildren(getChildren(txBody), 'a:p').some(
            (p) => collectOrderedText(p).trim().length > 0,
          );
          if (!hasText && (visuals.fillColor || visuals.strokeColor)) {
            const box = extractBoxPct(xfrm, slideCx, slideCy, transform);
            elements.push({
              type: 'shape',
              x: box.x,
              y: box.y,
              w: box.w,
              h: box.h,
              ...visuals,
              flipH: box.flipH,
              flipV: box.flipV,
            });
          }
        }
        continue;
      }

      const layoutPh = hasPh
        ? lookupPlaceholder(ctx.layout?.placeholders, phType, phIdx)
        : undefined;
      const masterPh = hasPh
        ? lookupPlaceholder(ctx.master?.placeholders, phType, phIdx)
        : undefined;

      const box = explicitXfrm
        ? extractBoxPct(xfrm, slideCx, slideCy, transform)
        : layoutPh?.box ?? masterPh?.box ?? extractBoxPct(xfrm, slideCx, slideCy, transform);
      const mergedVisuals = mergeVisuals(visuals, layoutPh?.visuals, masterPh?.visuals);
      const mergedBodyProps = mergeBodyProps(
        bodyProps,
        layoutPh?.bodyProps,
        masterPh?.bodyProps,
      );
      const masterTypeStyle = hasPh
        ? isTitle
          ? ctx.master?.titleStyle
          : ctx.master?.bodyStyle
        : undefined;
      const effectiveLstStyle = mergeLstStyleMaps(
        masterTypeStyle,
        masterPh?.lstStyle,
        layoutPh?.lstStyle,
        ownLstStyle,
      );

      const paragraphs = findChildren(getChildren(txBody), 'a:p')
        .map((p) => extractOrderedParagraph(p, themeColors, effectiveLstStyle))
        .filter((p) => p.runs.length > 0);

      if (paragraphs.length > 0) {
        elements.push({
          type: 'text',
          x: box.x,
          y: box.y,
          w: box.w,
          h: box.h,
          isTitle,
          paragraphs,
          ...mergedVisuals,
          ...mergedBodyProps,
        });
      } else if (mergedVisuals.fillColor || mergedVisuals.strokeColor) {
        elements.push({
          type: 'shape',
          x: box.x,
          y: box.y,
          w: box.w,
          h: box.h,
          ...mergedVisuals,
          flipH: box.flipH,
          flipV: box.flipV,
        });
      }
    } else if (tag === 'p:graphicFrame') {
      if (ctx.collectTemplate) continue;
      const gfChildren = getChildren(child);
      const nvGfPr = findChild(gfChildren, 'p:nvGraphicFramePr');
      const nvPr = findChild(getChildren(nvGfPr), 'p:nvPr');
      const ph = findChild(getChildren(nvPr), 'p:ph');
      const phAttrs = getAttrs(ph);
      const layoutPh = ph
        ? lookupPlaceholder(ctx.layout?.placeholders, phAttrs['@_type'] || '', phAttrs['@_idx'] || '')
        : undefined;
      const masterPh = ph
        ? lookupPlaceholder(ctx.master?.placeholders, phAttrs['@_type'] || '', phAttrs['@_idx'] || '')
        : undefined;
      const xfrm = findChild(gfChildren, 'p:xfrm');
      const box = hasExplicitXfrm(xfrm)
        ? extractBoxPct(xfrm, slideCx, slideCy, transform)
        : layoutPh?.box ?? masterPh?.box ?? extractBoxPct(xfrm, slideCx, slideCy, transform);
      const graphic = findChild(gfChildren, 'a:graphic');
      const graphicData = findChild(getChildren(graphic), 'a:graphicData');
      const tbl = findChild(getChildren(graphicData), 'a:tbl');
      if (tbl) {
        const tblChildren = getChildren(tbl);
        const tblGrid = findChild(tblChildren, 'a:tblGrid');
        const gridCols = findChildren(getChildren(tblGrid), 'a:gridCol').map((gc) =>
          Number(getAttrs(gc)['@_w'] || 0),
        );
        const gridSum = gridCols.reduce((a, b) => a + (b > 0 ? b : 0), 0);
        const colWidthsPct =
          gridCols.length > 0 && gridSum > 0
            ? gridCols.map((w) => +((w / gridSum) * 100).toFixed(2))
            : undefined;

        const rows: string[][] = [];
        const cellStyles: PptxTableCellStyle[][] = [];
        for (const tr of findChildren(tblChildren, 'a:tr')) {
          const rowTexts: string[] = [];
          const rowStyles: PptxTableCellStyle[] = [];
          for (const tc of findChildren(getChildren(tr), 'a:tc')) {
            const tcChildren = getChildren(tc);
            const txBody = findChild(tcChildren, 'a:txBody');
            const paras = findChildren(getChildren(txBody), 'a:p');
            const text = paras
              .map((p) => collectOrderedText(p))
              .join('\n')
              .trim();
            rowTexts.push(text);

            const firstPara = paras[0]
              ? extractOrderedParagraph(paras[0], themeColors)
              : undefined;
            const firstRun = firstPara?.runs.find((r) => r.text !== '\n');
            const tcPr = findChild(tcChildren, 'a:tcPr');
            const tcPrChildren = getChildren(tcPr);
            const tcHasNoFill = Boolean(findChild(tcPrChildren, 'a:noFill'));
            const bg = tcHasNoFill
              ? undefined
              : extractColorFromSolidFill(
                  findChild(tcPrChildren, 'a:solidFill'),
                  themeColors,
                );
            const lnB = findChild(tcPrChildren, 'a:lnB');
            const borderColor = extractColorFromSolidFill(
              findChild(getChildren(lnB), 'a:solidFill'),
              themeColors,
            );
            rowStyles.push({
              bg,
              color: firstRun?.color,
              bold: firstRun?.bold,
              italic: firstRun?.italic,
              fontSizePt: firstRun?.fontSizePt,
              align: firstPara?.align,
              borderColor,
            });
          }
          if (rowTexts.length > 0) {
            rows.push(rowTexts);
            cellStyles.push(rowStyles);
          }
        }
        if (rows.length > 0) {
          elements.push({
            type: 'table',
            x: box.x,
            y: box.y,
            w: box.w,
            h: box.h,
            rows,
            colWidthsPct,
            cellStyles,
          });
        }
      }
    } else if (tag === 'p:pic') {
      const picChildren = getChildren(child);
      const nvPicPr = findChild(picChildren, 'p:nvPicPr');
      const nvPr = findChild(getChildren(nvPicPr), 'p:nvPr');
      const ph = findChild(getChildren(nvPr), 'p:ph');
      if (ctx.collectTemplate && ph) continue;

      const blipFill = findChild(picChildren, 'p:blipFill');
      const blip = findChild(getChildren(blipFill), 'a:blip');
      const embedId = getAttrs(blip)['@_r:embed'];
      const imageId = await readEmbeddedImageId(
        zip,
        slidePath,
        rels,
        embedId,
        imageBudget,
      );
      if (!imageId) continue;

      const spPr = findChild(picChildren, 'p:spPr');
      const xfrm = findChild(getChildren(spPr), 'a:xfrm');
      const phAttrs = getAttrs(ph);
      const layoutPh = ph
        ? lookupPlaceholder(ctx.layout?.placeholders, phAttrs['@_type'] || '', phAttrs['@_idx'] || '')
        : undefined;
      const masterPh = ph
        ? lookupPlaceholder(ctx.master?.placeholders, phAttrs['@_type'] || '', phAttrs['@_idx'] || '')
        : undefined;
      const box = hasExplicitXfrm(xfrm)
        ? extractBoxPct(xfrm, slideCx, slideCy, transform)
        : layoutPh?.box ?? masterPh?.box ?? extractBoxPct(xfrm, slideCx, slideCy, transform);
      elements.push({
        type: 'image',
        x: box.x,
        y: box.y,
        w: box.w,
        h: box.h,
        imageId,
      });
    } else if (tag === 'p:grpSp') {
      const nextTransform = composeGroupTransform(child, transform);
      await parseSlideTreeOrdered(
        child,
        zip,
        slidePath,
        rels,
        themeColors,
        slideCx,
        slideCy,
        nextTransform,
        imageBudget,
        elements,
        ctx,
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
  const slideWidthPx = Math.max(320, Math.round(slideCx / EMU_PER_PX));
  const slideHeightPx = Math.max(180, Math.round(slideCy / EMU_PER_PX));

  const themeColors = await readThemeColorMap(zip);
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
  const imageBudget: ImageBudget = {
    usedBytes: 0,
    nextId: 0,
    pathToId: new Map(),
    media: {},
  };
  const templateCache = new Map<string, ParsedTemplatePart | null>();

  const slides: PptxSlide[] = [];
  for (let i = 0; i < slidePaths.length; i++) {
    const slidePath = slidePaths[i];
    const slideFile = zip.file(slidePath);
    if (!slideFile) continue;

    const slideOrdered = orderedXmlParser.parse(
      await slideFile.async('string'),
    ) as OrderedNode[];
    const sldNode = findChild(slideOrdered, 'p:sld');
    const slideShowMasterSp = getAttrs(sldNode)['@_showMasterSp'] !== '0';
    const cSldNode = findChild(getChildren(sldNode), 'p:cSld');
    const spTreeNode = findChild(getChildren(cSldNode), 'p:spTree');
    const slideRels = await readRelsMap(zip, slidePath);

    let layoutPart: ParsedTemplatePart | undefined;
    let masterPart: ParsedTemplatePart | undefined;
    for (const rel of slideRels.values()) {
      if (rel.type.includes('slideLayout')) {
        const layoutPath = resolveZipTarget(slidePath, rel.target);
        layoutPart = await parseTemplatePart(
          layoutPath,
          'p:sldLayout',
          zip,
          themeColors,
          slideCx,
          slideCy,
          imageBudget,
          templateCache,
        );
        if (layoutPart) {
          for (const lrel of layoutPart.rels.values()) {
            if (lrel.type.includes('slideMaster')) {
              const masterPath = resolveZipTarget(layoutPath, lrel.target);
              masterPart = await parseTemplatePart(
                masterPath,
                'p:sldMaster',
                zip,
                themeColors,
                slideCx,
                slideCy,
                imageBudget,
                templateCache,
              );
              break;
            }
          }
        }
        break;
      }
    }

    const slideBg = await parseSlideBackground(
      cSldNode,
      zip,
      slidePath,
      slideRels,
      themeColors,
      imageBudget,
    );
    let bgColor: string | undefined;
    let bgImageId: string | undefined;
    if (slideBg.hasOwnBg) {
      bgColor = slideBg.bgColor;
      bgImageId = slideBg.bgImageId;
    } else if (layoutPart?.hasOwnBg) {
      bgColor = layoutPart.bgColor;
      bgImageId = layoutPart.bgImageId;
    } else if (masterPart) {
      bgColor = masterPart.bgColor;
      bgImageId = masterPart.bgImageId;
    }

    const elements: PptxElement[] = [];
    if (slideShowMasterSp) {
      if (layoutPart?.showMasterSp !== false && masterPart?.decorElements.length) {
        elements.push(...masterPart.decorElements);
      }
      if (layoutPart?.decorElements.length) {
        elements.push(...layoutPart.decorElements);
      }
    }

    await parseSlideTreeOrdered(
      spTreeNode,
      zip,
      slidePath,
      slideRels,
      themeColors,
      slideCx,
      slideCy,
      identityTransform,
      imageBudget,
      elements,
      { layout: layoutPart, master: masterPart },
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
    const fallbackTitleEl =
      titleEl ||
      elements.find(
        (el): el is PptxTextElement =>
          el.type === 'text' &&
          el.paragraphs.some((p) => p.runs.some((r) => (r.fontSizePt ?? 0) >= 18)),
      );
    const titleText = fallbackTitleEl
      ? fallbackTitleEl.paragraphs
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
      bgColor,
      bgImageId,
    });
  }

  return {
    kind: 'ppt',
    slideCount: slides.length,
    aspectRatio,
    slideWidthPx,
    slideHeightPx,
    media: imageBudget.media,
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
