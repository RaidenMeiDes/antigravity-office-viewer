import fs from 'node:fs';
import path from 'node:path';
import mammoth from 'mammoth';
import JSZip from 'jszip';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from 'docx';
import { convertDocToDocx, ensureParentDir } from '../win-helpers.js';

const MAX_INLINE_DOCX_BYTES = 20 * 1024 * 1024;

export interface DocxViewerPayload {
  kind: 'word';
  ext: string;
  convertedFromDoc: boolean;
  size: number;
  base64: string | null;
  tooLargeForHighFidelity: boolean;
  fallbackHtml: string;
  charCount: number;
  paragraphCount: number;
}

/**
 * Loads a .docx (or converted .doc) file for the interactive viewer.
 */
export async function loadDocxForViewer(
  filePath: string,
  cacheDir: string,
): Promise<DocxViewerPayload> {
  const ext = path.extname(filePath).toLowerCase();
  let effectivePath = filePath;
  let convertedFromDoc = false;

  if (ext === '.doc') {
    effectivePath = await convertDocToDocx(filePath, cacheDir);
    convertedFromDoc = true;
  }

  const buffer = fs.readFileSync(effectivePath);
  const tooLargeForHighFidelity = buffer.byteLength > MAX_INLINE_DOCX_BYTES;
  const base64 = tooLargeForHighFidelity ? null : buffer.toString('base64');

  const [htmlRes, rawRes] = await Promise.all([
    mammoth.convertToHtml({ buffer }),
    mammoth.extractRawText({ buffer }),
  ]);

  const rawText = rawRes.value || '';
  const paragraphCount = rawText
    .split(/\r?\n/)
    .filter((line) => line.trim().length > 0).length;

  return {
    kind: 'word',
    ext,
    convertedFromDoc,
    size: buffer.byteLength,
    base64,
    tooLargeForHighFidelity,
    fallbackHtml: htmlRes.value || '<p>(文档内容为空)</p>',
    charCount: rawText.replace(/\s+/g, '').length,
    paragraphCount,
  };
}

/**
 * Extracts structured Markdown text from a .docx or .doc file for AI analysis.
 */
export async function readDocxText(
  filePath: string,
  cacheDir: string,
  maxChars = 40000,
): Promise<{ text: string; truncated: boolean; totalChars: number }> {
  const ext = path.extname(filePath).toLowerCase();
  const effectivePath =
    ext === '.doc' ? await convertDocToDocx(filePath, cacheDir) : filePath;
  const buffer = fs.readFileSync(effectivePath);

  const htmlRes = await mammoth.convertToHtml({ buffer });
  let md = htmlToMarkdown(htmlRes.value || '');
  if (!md.trim()) {
    const rawRes = await mammoth.extractRawText({ buffer });
    md = rawRes.value || '';
  }

  const totalChars = md.length;
  if (totalChars > maxChars) {
    return {
      text: `${md.slice(0, maxChars)}\n\n...[已截断，共 ${totalChars} 字符，当前仅显示前 ${maxChars} 字符]`,
      truncated: true,
      totalChars,
    };
  }
  return { text: md, truncated: false, totalChars };
}

function decodeHtmlEntities(input: string): string {
  return input
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");
}

function stripTags(html: string): string {
  return decodeHtmlEntities(html.replace(/<[^>]+>/g, '')).trim();
}

/**
 * Converts Mammoth's clean semantic HTML (headings, lists, tables, inline emphasis) into Markdown.
 */
function htmlToMarkdown(html: string): string {
  let out = html;

  // Convert HTML tables into Markdown pipe tables
  out = out.replace(/<table[\s\S]*?<\/table>/gi, (tableHtml) => {
    const rows: string[][] = [];
    const trMatches = tableHtml.match(/<tr[\s\S]*?<\/tr>/gi) || [];
    for (const tr of trMatches) {
      const cells: string[] = [];
      const cellMatches = tr.match(/<(?:th|td)[\s\S]*?<\/(?:th|td)>/gi) || [];
      for (const cell of cellMatches) {
        const text = stripTags(cell.replace(/<br\s*\/?>/gi, ' '))
          .replace(/\|/g, '\\|')
          .replace(/\s+/g, ' ');
        cells.push(text);
      }
      if (cells.length > 0) rows.push(cells);
    }
    if (rows.length === 0) return '';
    const colCount = Math.max(...rows.map((r) => r.length));
    const padded = rows.map((r) =>
      Array.from({ length: colCount }, (_, i) => r[i] ?? ''),
    );
    const lines = [
      `| ${padded[0].join(' | ')} |`,
      `| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`,
      ...padded.slice(1).map((r) => `| ${r.join(' | ')} |`),
    ];
    return `\n\n${lines.join('\n')}\n\n`;
  });

  // Headings
  for (let level = 1; level <= 6; level++) {
    const re = new RegExp(`<h${level}[^>]*>([\\s\\S]*?)<\\/h${level}>`, 'gi');
    const prefix = '#'.repeat(level);
    out = out.replace(re, (_m, inner) => `\n\n${prefix} ${stripTags(inner)}\n\n`);
  }

  // Inline emphasis
  out = out.replace(/<(?:strong|b)[^>]*>([\s\S]*?)<\/(?:strong|b)>/gi, '**$1**');
  out = out.replace(/<(?:em|i)[^>]*>([\s\S]*?)<\/(?:em|i)>/gi, '*$1*');
  out = out.replace(/<br\s*\/?>/gi, '\n');

  // List items
  out = out.replace(/<li[^>]*>([\s\S]*?)<\/li>/gi, (_m, inner) => {
    return `\n- ${stripTags(inner)}`;
  });
  out = out.replace(/<\/?(?:ul|ol)[^>]*>/gi, '\n');

  // Paragraphs
  out = out.replace(/<p[^>]*>([\s\S]*?)<\/p>/gi, (_m, inner) => {
    const text = stripTags(inner);
    return text ? `\n\n${text}\n\n` : '\n';
  });

  // Strip remaining tags & collapse excessive newlines
  out = decodeHtmlEntities(out.replace(/<[^>]+>/g, ''))
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  return out;
}

/**
 * Parses simple inline Markdown (**bold**, *italic*, `code`) into docx TextRuns.
 */
function parseInlineRuns(text: string): TextRun[] {
  const runs: TextRun[] = [];
  const tokenRe = /(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)/g;
  let lastIndex = 0;
  let match: RegExpExecArray | null;

  while ((match = tokenRe.exec(text)) !== null) {
    if (match.index > lastIndex) {
      runs.push(new TextRun({ text: text.slice(lastIndex, match.index) }));
    }
    const token = match[0];
    if (token.startsWith('**') && token.endsWith('**')) {
      runs.push(new TextRun({ text: token.slice(2, -2), bold: true }));
    } else if (token.startsWith('*') && token.endsWith('*')) {
      runs.push(new TextRun({ text: token.slice(1, -1), italics: true }));
    } else if (token.startsWith('`') && token.endsWith('`')) {
      runs.push(
        new TextRun({
          text: token.slice(1, -1),
          font: 'Consolas',
        }),
      );
    }
    lastIndex = tokenRe.lastIndex;
  }

  if (lastIndex < text.length) {
    runs.push(new TextRun({ text: text.slice(lastIndex) }));
  }
  return runs.length > 0 ? runs : [new TextRun({ text: '' })];
}

function isMarkdownTableSeparator(line: string): boolean {
  const trimmed = line.trim();
  if (!trimmed.startsWith('|')) return false;
  return /^\|(?:\s*:?-{2,}:?\s*\|)+\s*$/.test(trimmed);
}

function parseTableRow(line: string): string[] {
  const trimmed = line.trim().replace(/^\|/, '').replace(/\|$/, '');
  return trimmed.split('|').map((cell) => cell.trim());
}

/**
 * Creates a styled .docx file from Markdown content.
 */
export async function writeDocxFromMarkdown(
  outputPath: string,
  contentMarkdown: string,
  title?: string,
): Promise<{ path: string; bytes: number }> {
  const target = ensureParentDir(outputPath);
  const children: Array<Paragraph | Table> = [];

  if (title && title.trim()) {
    children.push(
      new Paragraph({
        text: title.trim(),
        heading: HeadingLevel.TITLE,
        spacing: { after: 240 },
      }),
    );
  }

  const lines = contentMarkdown.replace(/\r\n/g, '\n').split('\n');
  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    const trimmed = line.trim();

    if (!trimmed) {
      i++;
      continue;
    }

    // Markdown pipe table block
    if (trimmed.startsWith('|') && trimmed.endsWith('|')) {
      const tableLines: string[] = [];
      while (
        i < lines.length &&
        lines[i].trim().startsWith('|') &&
        lines[i].trim().endsWith('|')
      ) {
        tableLines.push(lines[i]);
        i++;
      }
      const dataRows = tableLines
        .filter((tl) => !isMarkdownTableSeparator(tl))
        .map(parseTableRow);

      if (dataRows.length > 0) {
        const colCount = Math.max(...dataRows.map((r) => r.length));
        children.push(
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: dataRows.map(
              (row, rowIdx) =>
                new TableRow({
                  tableHeader: rowIdx === 0,
                  children: Array.from({ length: colCount }, (_, cIdx) => {
                    const cellText = row[cIdx] ?? '';
                    return new TableCell({
                      shading: rowIdx === 0 ? { fill: 'EEF2F7' } : undefined,
                      margins: { top: 80, bottom: 80, left: 120, right: 120 },
                      borders: {
                        top: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
                        bottom: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
                        left: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
                        right: { style: BorderStyle.SINGLE, size: 4, color: 'CBD5E1' },
                      },
                      children: [
                        new Paragraph({
                          children:
                            rowIdx === 0
                              ? [new TextRun({ text: cellText, bold: true })]
                              : parseInlineRuns(cellText),
                        }),
                      ],
                    });
                  }),
                }),
            ),
          }),
        );
        children.push(new Paragraph({ text: '', spacing: { after: 120 } }));
      }
      continue;
    }

    // Headings
    const headingMatch = trimmed.match(/^(#{1,4})\s+(.+)$/);
    if (headingMatch) {
      const levelMap = [
        HeadingLevel.HEADING_1,
        HeadingLevel.HEADING_2,
        HeadingLevel.HEADING_3,
        HeadingLevel.HEADING_4,
      ];
      const level = levelMap[headingMatch[1].length - 1] ?? HeadingLevel.HEADING_4;
      children.push(
        new Paragraph({
          heading: level,
          children: parseInlineRuns(headingMatch[2]),
          spacing: { before: 200, after: 100 },
        }),
      );
      i++;
      continue;
    }

    // Bullet list item
    const bulletMatch = trimmed.match(/^[-*+]\s+(.+)$/);
    if (bulletMatch) {
      children.push(
        new Paragraph({
          bullet: { level: 0 },
          children: parseInlineRuns(bulletMatch[1]),
          spacing: { after: 60 },
        }),
      );
      i++;
      continue;
    }

    // Numbered list item
    const numMatch = trimmed.match(/^(\d+)\.\s+(.+)$/);
    if (numMatch) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({ text: `${numMatch[1]}. `, bold: true }),
            ...parseInlineRuns(numMatch[2]),
          ],
          indent: { left: 360 },
          spacing: { after: 60 },
        }),
      );
      i++;
      continue;
    }

    // Blockquote
    if (trimmed.startsWith('>')) {
      children.push(
        new Paragraph({
          children: parseInlineRuns(trimmed.replace(/^>\s*/, '')),
          indent: { left: 420 },
          spacing: { after: 100 },
          alignment: AlignmentType.LEFT,
        }),
      );
      i++;
      continue;
    }

    // Normal paragraph
    children.push(
      new Paragraph({
        children: parseInlineRuns(trimmed),
        spacing: { after: 120 },
      }),
    );
    i++;
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: 'Microsoft YaHei',
            size: 21,
          },
        },
      },
    },
    sections: [{ children }],
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(target, buffer);
  return { path: target, bytes: buffer.byteLength };
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function unescapeXml(str: string): string {
  return str
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

/**
 * Replaces text inside <w:p> paragraphs, handling both single-run and cross-run matches
 * while preserving the existing run formatting (<w:rPr>).
 */
function replaceInParagraphXml(
  paragraphXml: string,
  find: string,
  replace: string,
): { xml: string; count: number } {
  const tTagRe = /(<w:t(?:\s[^>]*)?>)([\s\S]*?)(<\/w:t>)/g;
  interface Segment {
    fullStart: number;
    fullEnd: number;
    openTag: string;
    closeTag: string;
    text: string;
    concatStart: number;
    concatEnd: number;
  }

  let currentXml = paragraphXml;
  let totalCount = 0;

  // Iterate until no more occurrences remain in this paragraph
  while (true) {
    const segments: Segment[] = [];
    let concat = '';
    tTagRe.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = tTagRe.exec(currentXml)) !== null) {
      const decoded = unescapeXml(m[2]);
      const concatStart = concat.length;
      concat += decoded;
      segments.push({
        fullStart: m.index,
        fullEnd: m.index + m[0].length,
        openTag: m[1],
        closeTag: m[3],
        text: decoded,
        concatStart,
        concatEnd: concat.length,
      });
    }

    const matchIdx = concat.indexOf(find);
    if (matchIdx === -1 || segments.length === 0) break;

    const matchEnd = matchIdx + find.length;
    totalCount++;

    // Find affected segments
    let newXml = '';
    let cursor = 0;
    let inserted = false;

    for (const seg of segments) {
      newXml += currentXml.slice(cursor, seg.fullStart);
      cursor = seg.fullEnd;

      if (seg.concatEnd <= matchIdx || seg.concatStart >= matchEnd) {
        // Untouched segment
        newXml += currentXml.slice(seg.fullStart, seg.fullEnd);
      } else {
        const localStart = Math.max(0, matchIdx - seg.concatStart);
        const localEnd = Math.min(seg.text.length, matchEnd - seg.concatStart);
        const prefix = seg.text.slice(0, localStart);
        const suffix = seg.text.slice(localEnd);
        const nextText = inserted ? `${prefix}${suffix}` : `${prefix}${replace}${suffix}`;
        inserted = true;

        const openTag = seg.openTag.includes('xml:space')
          ? seg.openTag
          : '<w:t xml:space="preserve">';
        newXml += `${openTag}${escapeXml(nextText)}${seg.closeTag}`;
      }
    }
    newXml += currentXml.slice(cursor);
    currentXml = newXml;
  }

  return { xml: currentXml, count: totalCount };
}

/**
 * Edits an existing .docx file by performing exact find-and-replace across document body,
 * headers, and footers while preserving formatting.
 */
export async function editDocxReplacements(
  filePath: string,
  replacements: Array<{ find: string; replace: string }>,
  outputPath?: string,
): Promise<{
  outputPath: string;
  totalReplacements: number;
  details: Array<{ find: string; count: number }>;
}> {
  const validRules = replacements.filter((r) => r.find.length > 0);
  if (validRules.length === 0) {
    throw new Error('replacements 至少需要包含一条非空的 find 规则');
  }

  const buffer = fs.readFileSync(filePath);
  const zip = await JSZip.loadAsync(buffer);
  const targetXmlPaths = Object.keys(zip.files).filter((name) =>
    /^word\/(document|header\d+|footer\d+)\.xml$/i.test(name),
  );

  const counts = new Map<string, number>();
  for (const rule of validRules) counts.set(rule.find, 0);

  for (const xmlPath of targetXmlPaths) {
    const file = zip.file(xmlPath);
    if (!file) continue;
    let xml = await file.async('string');
    let changed = false;

    xml = xml.replace(/<w:p\b[\s\S]*?<\/w:p>/g, (pXml) => {
      let updated = pXml;
      for (const rule of validRules) {
        const res = replaceInParagraphXml(updated, rule.find, rule.replace);
        if (res.count > 0) {
          updated = res.xml;
          counts.set(rule.find, (counts.get(rule.find) || 0) + res.count);
          changed = true;
        }
      }
      return updated;
    });

    if (changed) {
      zip.file(xmlPath, xml);
    }
  }

  const outBuf = await zip.generateAsync({ type: 'nodebuffer' });
  const destination = outputPath ? ensureParentDir(outputPath) : filePath;
  fs.writeFileSync(destination, outBuf);

  const details = validRules.map((r) => ({
    find: r.find,
    count: counts.get(r.find) || 0,
  }));
  const totalReplacements = details.reduce((acc, d) => acc + d.count, 0);

  return { outputPath: destination, totalReplacements, details };
}
