import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const mcpServerPath = path.join(rootDir, 'dist', 'mcp-server.mjs');
const sidecarServerPath = path.join(rootDir, 'dist', 'sidecar-server.mjs');

const tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'office-sidecar-e2e-'));
const dataDir = path.join(tmpRoot, 'data');

async function createMinimalPptx(outPath) {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
</Types>`,
  );
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500"/>
</p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="1143000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2800" b="1"/><a:t>季度汇报</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/notesSlides/notesSlide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>演示备注测试</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`,
  );
  fs.writeFileSync(outPath, await zip.generateAsync({ type: 'nodebuffer' }));
}

function startSidecarServer(token) {
  return new Promise((resolve, reject) => {
    const child = spawn(
      'node',
      [
        sidecarServerPath,
        '--port=0',
        `--data-dir=${dataDir}`,
        `--token=${token}`,
      ],
      { stdio: ['ignore', 'pipe', 'pipe'] },
    );
    let stderr = '';
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error(`Sidecar server startup timeout: ${stderr}`));
    }, 10000);

    child.stdout.on('data', (chunk) => {
      const text = chunk.toString();
      const m = text.match(/http:\/\/127\.0\.0\.1:(\d+)/);
      if (m) {
        clearTimeout(timer);
        resolve({ child, port: Number(m[1]) });
      }
    });
    child.stderr.on('data', (chunk) => {
      stderr += chunk.toString();
    });
    child.on('exit', (code) => {
      clearTimeout(timer);
      reject(new Error(`Sidecar server exited early (${code}): ${stderr}`));
    });
  });
}

async function run() {
  const token = 'test-secret-token';
  const client = new Client({ name: 'e2e-test', version: '2.0.0' });
  const transport = new StdioClientTransport({
    command: 'node',
    args: [mcpServerPath, `--data-dir=${dataDir}`],
  });

  await client.connect(transport);
  const docxPath = path.join(tmpRoot, '发酵豆乳研究进展.docx');
  const xlsxPath = path.join(tmpRoot, '实验数据.xlsx');
  const pptxPath = path.join(tmpRoot, '学术汇报.pptx');

  try {
    // 1. MCP tool list verification (no legacy app_* tools)
    const toolsRes = await client.listTools();
    const names = new Set(toolsRes.tools.map((t) => t.name));
    for (const expected of [
      'office_link',
      'office_read',
      'office_write_docx',
      'office_edit_docx',
      'office_write_xlsx',
    ]) {
      assert.ok(names.has(expected), `Missing MCP tool: ${expected}`);
    }
    assert.ok(!names.has('app_load_file'), 'Legacy MCP App tool should be gone');

    // 2. Write & edit & read .docx -> verify sidecar:// link returned
    const writeRes = await client.callTool({
      name: 'office_write_docx',
      arguments: {
        path: docxPath,
        title: '研究进展定稿',
        contentMarkdown:
          '# 1. 核心数据\n\n状态：待检验\n\n| 指标 | 数值 |\n| --- | --- |\n| 蛋白含量 | 4.2% |\n',
      },
    });
    assert.ok(
      writeRes.content[0].text.includes('sidecar://office-viewer/viewer/ui.html?path='),
    );

    const editRes = await client.callTool({
      name: 'office_edit_docx',
      arguments: {
        path: docxPath,
        replacements: [{ find: '待检验', replace: '已验收' }],
      },
    });
    assert.ok(editRes.content[0].text.includes('1 处替换'));

    const readRes = await client.callTool({
      name: 'office_read',
      arguments: { path: docxPath },
    });
    assert.ok(readRes.content[0].text.includes('已验收'));
    assert.ok(
      readRes.content[0].text.includes('sidecar://office-viewer/viewer/ui.html?path='),
    );

    // 3. Write .xlsx & create .pptx
    await client.callTool({
      name: 'office_write_xlsx',
      arguments: {
        path: xlsxPath,
        sheets: [{ name: '数据表', rows: [['项目', '值'], ['样品A', 98]] }],
      },
    });
    await createMinimalPptx(pptxPath);

    const linkRes = await client.callTool({
      name: 'office_link',
      arguments: { path: docxPath },
    });
    assert.ok(
      linkRes.content[0].text.includes('sidecar://office-viewer/viewer/ui.html?path='),
    );
  } finally {
    await client.close();
  }

  // 4. Sidecar HTTP + PDF + SSE verification
  const { child, port } = await startSidecarServer(token);
  const baseUrl = `http://127.0.0.1:${port}`;
  const headers = { 'X-Sidecar-Token': token };

  try {
    const health = await fetch(`${baseUrl}/healthz`).then((r) => r.json());
    assert.equal(health.ok, true);

    // Token enforcement
    const unauth = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(docxPath)}`,
    );
    assert.equal(unauth.status, 401);

    // Boot injection in /ui.html?path=... & cached external assets
    const uiHtml = await fetch(
      `${baseUrl}/ui.html?path=${encodeURIComponent(docxPath)}&token=${token}`,
    ).then((r) => r.text());
    assert.ok(uiHtml.includes('window.__OFFICE_BOOT__'));
    assert.ok(uiHtml.includes('发酵豆乳研究进展.docx'));
    assert.ok(uiHtml.includes('<script src="/assets/app.js?v='));
    assert.ok(uiHtml.includes(`&token=${token}`));
    assert.ok(!uiHtml.includes('type="module"'));
    assert.ok(uiHtml.includes('/assets/styles.css?v='));
    assert.ok(!uiHtml.includes('<iframe id="word-pdf-frame"'));
    assert.match(uiHtml, new RegExp(`href="/assets/styles\\.css\\?v=[^"]+&token=${token}"`));
    assert.match(uiHtml, new RegExp(`src="/assets/app\\.js\\?v=[^"]+&token=${token}"`));

    const jsRes = await fetch(`${baseUrl}/assets/app.js?token=${token}`);
    assert.equal(jsRes.status, 200);
    assert.ok(jsRes.headers.get('cache-control')?.includes('max-age='));
    const jsCode = await jsRes.text();
    assert.ok(!jsCode.includes('import.meta'), 'app.js must not contain import.meta');
    new Function(jsCode);

    const pdfEngineRes = await fetch(`${baseUrl}/assets/pdf-engine.js`);
    assert.equal(pdfEngineRes.status, 200);
    const pdfEngineCode = await pdfEngineRes.text();
    assert.ok(!pdfEngineCode.includes('import.meta'), 'pdf-engine.js must not contain import.meta');
    new Function(pdfEngineCode);

    const cssRes = await fetch(`${baseUrl}/assets/styles.css`);
    assert.equal(cssRes.status, 200);
    assert.ok(cssRes.headers.get('cache-control')?.includes('max-age='));
    const cmapRes = await fetch(`${baseUrl}/assets/cmaps/Adobe-GB1-UCS2.bcmap`);
    assert.equal(cmapRes.status, 200);

    // Fast parallel /api/meta + /api/raw for Word
    const tWord0 = Date.now();
    const [metaRes, rawRes] = await Promise.all([
      fetch(`${baseUrl}/api/meta?path=${encodeURIComponent(docxPath)}`, { headers }).then((r) => r.json()),
      fetch(`${baseUrl}/api/raw?path=${encodeURIComponent(docxPath)}`, { headers }),
    ]);
    const wordLoadMs = Date.now() - tWord0;
    assert.equal(metaRes.kind, 'word');
    assert.equal(rawRes.status, 200);
    const rawBuf = Buffer.from(await rawRes.arrayBuffer());
    assert.equal(rawBuf[0], 0x50);
    assert.equal(rawBuf[1], 0x4b);
    console.log(`Word /api/meta + /api/raw completed in ${wordLoadMs} ms`);

    // Lazy /api/reading
    const readingRes = await fetch(
      `${baseUrl}/api/reading?path=${encodeURIComponent(docxPath)}`,
      { headers },
    ).then((r) => r.json());
    assert.ok(readingRes.html.includes('已验收'));

    // Load .xlsx & .pptx
    const loadedXlsx = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(xlsxPath)}`,
      { headers },
    ).then((r) => r.json());
    assert.equal(loadedXlsx.kind, 'excel');
    assert.equal(loadedXlsx.rows[1][0], '样品A');

    const loadedPptx = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(pptxPath)}`,
      { headers },
    ).then((r) => r.json());
    assert.equal(loadedPptx.kind, 'ppt');
    assert.equal(loadedPptx.slides[0].title, '季度汇报');

    // Workspace auto-scan (async)
    const wsRes = await fetch(`${baseUrl}/api/workspace-files`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify({ workspaceUris: [pathToFileURL(tmpRoot).href] }),
    }).then((r) => r.json());
    assert.ok(wsRes.folders.length >= 1);
    assert.equal(wsRes.folders[0].isWorkspace, true);
    assert.equal(wsRes.folders[0].files.length, 3);

    // Word COM PDF conversion (cold vs cache-hit vs warm-worker reuse)
    if (process.env.SKIP_WORD_PDF_TEST !== '1') {
      const tPdf1 = Date.now();
      const pdfRes1 = await fetch(
        `${baseUrl}/api/pdf?path=${encodeURIComponent(docxPath)}`,
        { headers },
      );
      const pdf1Ms = Date.now() - tPdf1;
      assert.equal(pdfRes1.status, 200);
      assert.equal(pdfRes1.headers.get('content-type'), 'application/pdf');
      const pdfBuf1 = Buffer.from(await pdfRes1.arrayBuffer());
      assert.equal(pdfBuf1.subarray(0, 5).toString('ascii'), '%PDF-');

      const pdfjsLegacy = await import('pdfjs-dist/legacy/build/pdf.mjs');
      const pdfjsWorkerLegacy = await import('pdfjs-dist/legacy/build/pdf.worker.mjs');
      globalThis.pdfjsWorker = pdfjsWorkerLegacy;
      const pdfTask = pdfjsLegacy.getDocument({ data: new Uint8Array(pdfBuf1) });
      const parsedPdf = await pdfTask.promise;
      assert.ok(parsedPdf.numPages >= 1, 'Expected >= 1 PDF page');
      await pdfTask.destroy();

      const tPdf2 = Date.now();
      const pdfRes2 = await fetch(
        `${baseUrl}/api/pdf?path=${encodeURIComponent(docxPath)}`,
        { headers },
      );
      const pdf2Ms = Date.now() - tPdf2;
      assert.equal(pdfRes2.status, 200);
      assert.ok(pdf2Ms < 150, `Expected cache-hit PDF < 150ms, got ${pdf2Ms}ms`);

      // Copy to second docx to verify warm Word worker reuse speed
      const docxPath2 = path.join(tmpRoot, '第二份文档.docx');
      fs.copyFileSync(docxPath, docxPath2);
      const tPdf3 = Date.now();
      const pdfRes3 = await fetch(
        `${baseUrl}/api/pdf?path=${encodeURIComponent(docxPath2)}`,
        { headers },
      );
      const pdf3Ms = Date.now() - tPdf3;
      if (pdfRes3.status !== 200) {
        throw new Error(`pdfRes3 failed (${pdfRes3.status}): ${await pdfRes3.text()}`);
      }
      assert.equal(pdfRes3.status, 200);
      const pdfBuf3 = Buffer.from(await pdfRes3.arrayBuffer());
      assert.equal(pdfBuf3.subarray(0, 5).toString('ascii'), '%PDF-');
      console.log(`Word PDF timings: first=${pdf1Ms}ms, cache=${pdf2Ms}ms, warmWorker=${pdf3Ms}ms`);
    } else {
      console.log('Skipped Word COM PDF test (SKIP_WORD_PDF_TEST=1)');
    }

    // SSE file-changed live reload test
    const sseAbort = new AbortController();
    const sseRes = await fetch(
      `${baseUrl}/api/events?path=${encodeURIComponent(docxPath)}&token=${token}`,
      { signal: sseAbort.signal },
    );
    assert.equal(sseRes.status, 200);

    const ssePromise = new Promise(async (resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error('SSE file-changed timeout')), 5000);
      const reader = sseRes.body.getReader();
      const decoder = new TextDecoder();
      let buf = '';
      try {
        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          buf += decoder.decode(value, { stream: true });
          if (buf.includes('event: file-changed')) {
            clearTimeout(timeout);
            resolve(buf);
            break;
          }
        }
      } catch (err) {
        if (!sseAbort.signal.aborted) reject(err);
      }
    });

    // Touch/modify file after brief delay so fs.watch + stat detect it
    await new Promise((r) => setTimeout(r, 400));
    fs.appendFileSync(docxPath, Buffer.alloc(0));
    const now = new Date(Date.now() + 2000);
    fs.utimesSync(docxPath, now, now);

    const ssePayload = await ssePromise;
    assert.ok(ssePayload.includes('event: file-changed'));
    sseAbort.abort();

    console.log('ALL SIDECAR + MCP E2E ASSERTIONS PASSED!');
  } finally {
    child.kill();
    fs.rmSync(tmpRoot, { recursive: true, force: true });
  }
}

run().catch((err) => {
  console.error('E2E FAILED:', err);
  process.exit(1);
});
