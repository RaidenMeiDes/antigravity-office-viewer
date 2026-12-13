import path from 'node:path';
import { z } from 'zod';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  ActiveFileStore,
  RecentFilesStore,
  SUPPORTED_EXTENSIONS,
  buildSidecarLink,
  resolveLocalPath,
  resolvePackageVersion,
  resolveSharedDataDir,
} from './win-helpers.js';
import {
  editDocxReplacements,
  readDocxText,
  writeDocxFromMarkdown,
} from './parsers/docx.js';
import {
  editWorkbookCells,
  readWorkbookText,
  writeWorkbook,
} from './parsers/xlsx.js';
import { readPptxText } from './parsers/pptx.js';

declare const PACKAGE_VERSION: string;

const SERVER_VERSION = resolvePackageVersion(
  typeof PACKAGE_VERSION !== 'undefined' ? PACKAGE_VERSION : undefined,
);

async function main(): Promise<void> {
  const dataDir = resolveSharedDataDir();
  const cacheDir = path.join(dataDir, 'doc-cache');
  const recentStore = new RecentFilesStore(dataDir);
  const activeStore = new ActiveFileStore(dataDir);

  const server = new McpServer({
    name: 'office-viewer',
    version: SERVER_VERSION,
  });

  function trackAndLink(filePath: string) {
    const file = resolveLocalPath(filePath);
    if (!SUPPORTED_EXTENSIONS.has(file.ext)) {
      throw new Error(
        `不支持的文件格式 ${file.ext}，目前支持: ${Array.from(SUPPORTED_EXTENSIONS).join(', ')}`,
      );
    }
    recentStore.record(file);
    activeStore.set(file);
    return { file, link: buildSidecarLink(file.path) };
  }

  // 1. Generate a left-clickable Sidecar link for an existing Office file
  server.registerTool(
    'office_link',
    {
      title: '生成 Office 右侧直开链接',
      description:
        '验证本地 Office 文件 (.docx/.doc/.xlsx/.xls/.csv/.pptx)，设为当前预览文件，并返回可直接在聊天中左键点击在右侧面板打开的 sidecar:// 链接。',
      inputSchema: {
        path: z.string().describe('本地 Office 文件绝对路径'),
      },
    },
    async ({ path: inputPath }) => {
      const { file, link } = trackAndLink(inputPath);
      return {
        content: [
          {
            type: 'text',
            text: `请将以下链接原样发给用户，左键点击即可直接在右侧面板预览：\n${link.markdown}\n\n文件: ${file.path} (${(file.size / 1024).toFixed(1)} KB)`,
          },
        ],
      };
    },
  );

  // 2. Read Office file content for AI analysis
  server.registerTool(
    'office_read',
    {
      title: '读取 Office 文档内容',
      description:
        '提取本地 Word (.docx/.doc)、Excel (.xlsx/.xls/.csv)、PowerPoint (.pptx) 文件的结构化文本、Markdown 表格和演讲者备注，并返回可左键直开的右侧预览链接。',
      inputSchema: {
        path: z.string().describe('本地 Office 文件路径'),
        sheet: z.string().optional().describe('仅读取指定 Excel 工作表名称'),
        rowStart: z
          .number()
          .int()
          .min(0)
          .optional()
          .describe('Excel/CSV 起始行号（0-based，默认 0）'),
        rowLimit: z
          .number()
          .int()
          .min(1)
          .max(2000)
          .optional()
          .describe('Excel/CSV 单次最多读取行数（默认 250，最大 2000）'),
        slideRange: z
          .string()
          .optional()
          .describe('PowerPoint 页码范围，如 "1-10" 或 "1,3,5"'),
        maxChars: z
          .number()
          .int()
          .positive()
          .optional()
          .describe('返回文本最大字符数，默认 40000'),
      },
    },
    async ({ path: inputPath, sheet, rowStart, rowLimit, slideRange, maxChars }) => {
      const { file, link } = trackAndLink(inputPath);
      const limit = maxChars ?? 40000;

      if (file.ext === '.docx' || file.ext === '.doc') {
        const res = await readDocxText(file.path, cacheDir, limit);
        return {
          content: [
            {
              type: 'text',
              text: `右侧预览链接: ${link.markdown}\n\n# ${file.name}\n\n${res.text}`,
            },
          ],
        };
      }
      if (file.ext === '.xlsx' || file.ext === '.xls' || file.ext === '.csv') {
        const res = readWorkbookText(
          file.path,
          sheet,
          rowLimit ?? 250,
          limit,
          rowStart ?? 0,
        );
        return {
          content: [
            {
              type: 'text',
              text: `右侧预览链接: ${link.markdown}\n\n# ${file.name}\n\n${res.text}`,
            },
          ],
        };
      }
      if (file.ext === '.pptx') {
        const res = await readPptxText(file.path, slideRange, limit);
        return {
          content: [
            {
              type: 'text',
              text: `右侧预览链接: ${link.markdown}\n\n# ${file.name}\n\n${res.text}`,
            },
          ],
        };
      }
      return {
        isError: true,
        content: [{ type: 'text', text: `不支持的格式: ${file.ext}` }],
      };
    },
  );

  // 3. Create .docx from Markdown
  server.registerTool(
    'office_write_docx',
    {
      title: '生成 Word (.docx) 文档',
      description:
        '将 Markdown 内容（标题、加粗/斜体、列表、表格）生成并保存为排版整洁的 .docx 文件，并返回可左键直开的右侧预览链接。',
      inputSchema: {
        path: z.string().describe('目标 .docx 文件保存路径'),
        contentMarkdown: z.string().describe('Markdown 正文内容'),
        title: z.string().optional().describe('可选文档主标题'),
      },
    },
    async ({ path: targetPath, contentMarkdown, title }) => {
      const res = await writeDocxFromMarkdown(targetPath, contentMarkdown, title);
      const { link } = trackAndLink(res.path);
      return {
        content: [
          {
            type: 'text',
            text: `已生成 Word 文档: ${res.path} (${res.bytes} 字节)\n右侧预览链接: ${link.markdown}`,
          },
        ],
      };
    },
  );

  // 4. Edit existing .docx via text replacements
  server.registerTool(
    'office_edit_docx',
    {
      title: '修改 Word (.docx) 文档文本',
      description:
        '在现有 .docx 文件的正文、表格、页眉页脚中执行精确文本替换并保留原有格式，返回可左键直开的右侧预览链接。',
      inputSchema: {
        path: z.string().describe('源 .docx 文件路径'),
        replacements: z
          .array(
            z.object({
              find: z.string().min(1),
              replace: z.string(),
            }),
          )
          .min(1)
          .describe('替换规则列表'),
        outputPath: z
          .string()
          .optional()
          .describe('另存为路径（不传则覆盖原文件）'),
      },
    },
    async ({ path: srcPath, replacements, outputPath }) => {
      const file = resolveLocalPath(srcPath);
      if (file.ext !== '.docx') {
        return {
          isError: true,
          content: [{ type: 'text', text: 'office_edit_docx 仅支持 .docx 文件' }],
        };
      }
      const res = await editDocxReplacements(file.path, replacements, outputPath);
      const { link } = trackAndLink(res.outputPath);
      return {
        content: [
          {
            type: 'text',
            text: `已更新 ${res.outputPath}，共完成 ${res.totalReplacements} 处替换。\n明细: ${res.details.map((d) => `"${d.find}" -> ${d.count}次`).join('; ')}\n右侧预览链接: ${link.markdown}`,
          },
        ],
      };
    },
  );

  // 5. Write .xlsx workbook
  server.registerTool(
    'office_write_xlsx',
    {
      title: '生成 Excel (.xlsx) 工作簿',
      description:
        '根据二维数组数据生成多工作表的 .xlsx Excel 文件，并返回可左键直开的右侧预览链接。',
      inputSchema: {
        path: z.string().describe('目标 .xlsx 文件路径'),
        sheets: z
          .array(
            z.object({
              name: z.string(),
              rows: z.array(
                z.array(z.union([z.string(), z.number(), z.boolean(), z.null()])),
              ),
            }),
          )
          .min(1)
          .describe('工作表数组'),
      },
    },
    async ({ path: targetPath, sheets }) => {
      const res = writeWorkbook(targetPath, sheets);
      const { link } = trackAndLink(res.path);
      return {
        content: [
          {
            type: 'text',
            text: `已生成 Excel 工作簿: ${res.path} (共 ${res.sheetCount} 个工作表, ${res.bytes} 字节)\n右侧预览链接: ${link.markdown}`,
          },
        ],
      };
    },
  );

  // 6. Surgically edit existing .xlsx cells / formulas / append rows while preserving formatting
  server.registerTool(
    'office_edit_xlsx',
    {
      title: '局部修改 Excel (.xlsx) 单元格',
      description:
        '在现有 .xlsx 工作簿中精准修改指定单元格（值或公式）或追加新行，完整保留原表样式、边框、列宽与未改动公式，并返回可左键直开的右侧预览链接。',
      inputSchema: {
        path: z.string().describe('源 .xlsx 文件路径'),
        sheet: z.string().optional().describe('目标工作表名称（不传则使用首个工作表）'),
        updates: z
          .array(
            z.object({
              cell: z.string().min(2).describe('单元格坐标，如 A1、C5'),
              value: z
                .union([z.string(), z.number(), z.boolean(), z.null()])
                .optional()
                .describe('写入的值（传 null/空字符串可清空）'),
              formula: z
                .string()
                .optional()
                .describe('可选 Excel 公式，如 SUM(B2:B10)（无需带前导 =）'),
            }),
          )
          .optional()
          .describe('指定单元格更新列表'),
        appendRows: z
          .array(
            z.array(z.union([z.string(), z.number(), z.boolean(), z.null()])),
          )
          .optional()
          .describe('在工作表末尾追加的行数据（自动继承末行同列样式）'),
        outputPath: z
          .string()
          .optional()
          .describe('另存为路径（不传则覆盖原文件）'),
      },
    },
    async ({ path: srcPath, sheet, updates, appendRows, outputPath }) => {
      const file = resolveLocalPath(srcPath);
      if (file.ext !== '.xlsx') {
        return {
          isError: true,
          content: [{ type: 'text', text: 'office_edit_xlsx 仅支持 .xlsx 文件' }],
        };
      }
      if ((!updates || updates.length === 0) && (!appendRows || appendRows.length === 0)) {
        return {
          isError: true,
          content: [{ type: 'text', text: 'updates 和 appendRows 不能同时为空' }],
        };
      }
      const res = await editWorkbookCells(file.path, {
        sheet,
        updates,
        appendRows,
        outputPath,
      });
      const { link } = trackAndLink(res.outputPath);
      return {
        content: [
          {
            type: 'text',
            text: `已更新 Excel 工作簿: ${res.outputPath}（工作表 "${res.sheet}"：修改 ${res.updatedCells} 个单元格，追加 ${res.appendedRows} 行，${res.bytes} 字节）\n右侧预览链接: ${link.markdown}`,
          },
        ],
      };
    },
  );

  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error('[office-viewer-mcp] fatal error:', err);
  process.exit(1);
});
