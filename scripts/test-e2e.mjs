import assert from 'node:assert/strict';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { spawn } from 'node:child_process';
import { fileURLToPath, pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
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
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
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
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId2"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId4"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`,
  );
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/theme/theme1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
      <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
      <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>
      <a:accent2><a:srgbClr val="C0504D"/></a:accent2>
      <a:accent3><a:srgbClr val="9BBB59"/></a:accent3>
      <a:accent4><a:srgbClr val="8064A2"/></a:accent4>
      <a:accent5><a:srgbClr val="4BACC6"/></a:accent5>
      <a:accent6><a:srgbClr val="F79646"/></a:accent6>
      <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
      <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`,
  );
  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`,
  );
  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="titleOnly">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="EEF2FF"/></a:solidFill></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="LayoutTitle"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="7315200" cy="914400"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Click to edit title</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sldLayout>`,
  );
  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,
  );
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill></p:bgPr></p:bg>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="10" name="CardBg"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="1400000"/><a:ext cx="8229600" cy="1400000"/></a:xfrm><a:prstGeom prst="roundRect"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill></a:ln></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="11" name="AccentBar"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="1400000"/><a:ext cx="0" cy="1400000"/></a:xfrm><a:prstGeom prst="line"/><a:noFill/><a:ln w="47625"><a:solidFill><a:srgbClr val="D95D39"/></a:solidFill></a:ln></p:spPr>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="274638"/><a:ext cx="8229600" cy="1143000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2800" b="1"/><a:t>季度汇报</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:grpSp>
        <p:nvGrpSpPr><p:cNvPr id="3" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr><a:xfrm><a:off x="914400" y="1543050"/><a:ext cx="4572000" cy="1028700"/><a:chOff x="0" y="0"/><a:chExt cx="9144000" cy="2057400"/></a:xfrm></p:grpSpPr>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="4" name="InlineOrder"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="4572000" y="0"/><a:ext cx="4572000" cy="1028700"/></a:xfrm></p:spPr>
          <p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr><a:buChar char="•"/></a:pPr><a:r><a:t>第</a:t></a:r><a:fld id="{1}" type="slidenum"><a:t>1</a:t></a:fld><a:r><a:rPr i="1"/><a:t>节</a:t></a:r><a:br/><a:r><a:t>第二行</a:t></a:r></a:p></p:txBody>
        </p:sp>
      </p:grpSp>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="5" name="EmfPic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId2"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>
      </p:pic>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="7" name="SharedLogo1"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId4"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="8229600" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm></p:spPr>
      </p:pic>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="6" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="457200" y="3000000"/><a:ext cx="8000000" cy="1200000"/></p:xfrm>
        <a:graphic><a:graphicData><a:tbl>
          <a:tr><a:tc><a:txBody><a:p><a:r><a:t>列A|B</a:t></a:r></a:p></a:txBody></a:tc><a:tc><a:txBody><a:p><a:r><a:t>列C</a:t></a:r></a:p></a:txBody></a:tc></a:tr>
          <a:tr><a:tc><a:txBody><a:p><a:r><a:t>仅一列</a:t></a:r></a:p></a:txBody></a:tc></a:tr>
        </a:tbl></a:graphicData></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/vector1.emf"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/logo.png"/>
</Relationships>`,
  );
  zip.file('ppt/media/vector1.emf', Buffer.from('fake-emf-binary'));
  zip.file(
    'ppt/media/logo.png',
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      'base64',
    ),
  );
  zip.file(
    'ppt/slides/slide2.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="InheritedTitle"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2400" b="0"/><a:t>继承页标题</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="3" name="SharedLogo2"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId2"/></p:blipFill>
        <p:spPr><a:xfrm><a:off x="8229600" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm></p:spPr>
      </p:pic>
    </p:spTree>
  </p:cSld>
</p:sld>`,
  );
  zip.file(
    'ppt/slides/_rels/slide2.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/logo.png"/>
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

async function injectNestedTextboxParagraph(docxPath) {
  const zip = await JSZip.loadAsync(fs.readFileSync(docxPath));
  const docFile = zip.file('word/document.xml');
  const xml = await docFile.async('string');
  const nestedXml = `<w:p><w:r><w:t>外部 2025</w:t></w:r><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>文本框 2025</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r><w:r><w:t> 尾部 2025 &amp;lt;tag&amp;gt;</w:t></w:r></w:p>`;
  zip.file('word/document.xml', xml.replace('</w:body>', `${nestedXml}</w:body>`));
  fs.writeFileSync(docxPath, await zip.generateAsync({ type: 'nodebuffer' }));
}

function rawHttpRequest({ port, method = 'GET', reqPath = '/', headers = {}, body }) {
  return new Promise((resolve, reject) => {
    const req = http.request(
      { host: '127.0.0.1', port, method, path: reqPath, headers },
      (res) => {
        const chunks = [];
        res.on('data', (c) => chunks.push(c));
        res.on('end', () => {
          resolve({
            status: res.statusCode,
            headers: res.headers,
            body: Buffer.concat(chunks).toString('utf-8'),
          });
        });
      },
    );
    req.on('error', reject);
    if (body) req.write(body);
    req.end();
  });
}

function stopChild(child) {
  return new Promise((resolve) => {
    if (!child || child.exitCode !== null) {
      resolve();
      return;
    }
    const timer = setTimeout(() => {
      try {
        child.kill('SIGKILL');
      } catch {}
      resolve();
    }, 3000);
    child.once('exit', () => {
      clearTimeout(timer);
      resolve();
    });
    try {
      child.kill();
    } catch {
      clearTimeout(timer);
      resolve();
    }
  });
}

function startSidecarServer(token, extraEnv = {}) {
  return new Promise((resolve, reject) => {
    const child = spawn(
      'node',
      [
        sidecarServerPath,
        '--port=0',
        `--data-dir=${dataDir}`,
        `--token=${token}`,
      ],
      {
        stdio: ['ignore', 'pipe', 'pipe'],
        env: { ...process.env, ...extraEnv },
      },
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
  const client = new Client({ name: 'e2e-test', version: '2.1.0' });
  const transport = new StdioClientTransport({
    command: 'node',
    args: [mcpServerPath, `--data-dir=${dataDir}`],
  });

  await client.connect(transport);
  const docxPath = path.join(tmpRoot, '发酵豆乳研究进展.docx');
  const xlsxPath = path.join(tmpRoot, '实验数据.xlsx');
  const csvPath = path.join(tmpRoot, 'bom测试.csv');
  const pptxPath = path.join(tmpRoot, '学术汇报.pptx');
  const fakeExePath = path.join(tmpRoot, 'danger.exe');
  fs.writeFileSync(fakeExePath, 'not-an-office-file', 'utf-8');
  fs.writeFileSync(
    csvPath,
    Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), Buffer.from('列1,列2\n数值A,100\n', 'utf-8')]),
  );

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
      'office_edit_xlsx',
    ]) {
      assert.ok(names.has(expected), `Missing MCP tool: ${expected}`);
    }
    assert.ok(!names.has('app_load_file'), 'Legacy MCP App tool should be gone');

    // 2. Write & edit & read .docx (including escaped \| in table, self-containing replace, XML escaping, nested <w:p> textbox, entity non-double-unescape)
    const writeRes = await client.callTool({
      name: 'office_write_docx',
      arguments: {
        path: docxPath,
        title: '研究进展定稿',
        contentMarkdown:
          '# 1. 核心数据\n\n状态：待检验\n\n| 指标 | 数值 |\n| --- | --- |\n| 蛋白\\|含量 | 4.2% |\n',
      },
    });
    assert.ok(
      writeRes.content[0].text.includes('sidecar://office-viewer/viewer/ui.html?path='),
    );

    // Inject nested <w:txbxContent><w:p> and literal &lt;tag&gt;
    await injectNestedTextboxParagraph(docxPath);

    // Edit with self-containing replacement ("2025" -> "2025-2026") & XML special chars — must NOT infinite-loop!
    const editRes = await client.callTool({
      name: 'office_edit_docx',
      arguments: {
        path: docxPath,
        replacements: [
          { find: '待检验', replace: '已验收 <A & B>' },
          { find: '2025', replace: '2025-2026' },
        ],
      },
    });
    assert.ok(
      editRes.content[0].text.includes('4 处替换'),
      `Expected 4 replacements (1 body + 1 outer + 1 nested textbox + 1 tail), got: ${editRes.content[0].text}`,
    );

    // Verify nested textbox XML & outer paragraph XML are intact
    const editedZip = await JSZip.loadAsync(fs.readFileSync(docxPath));
    const editedXml = await editedZip.file('word/document.xml').async('string');
    assert.ok(editedXml.includes('外部 2025-2026'));
    assert.ok(editedXml.includes('文本框 2025-2026'));
    assert.ok(editedXml.includes('尾部 2025-2026'));
    assert.ok(editedXml.includes('已验收 &lt;A &amp; B&gt;'));

    const readRes = await client.callTool({
      name: 'office_read',
      arguments: { path: docxPath },
    });
    const readText = readRes.content[0].text;
    assert.ok(readText.includes('已验收 <A & B>'));
    assert.ok(readText.includes('蛋白\\|含量'));
    // Verify decodeHtmlEntities did NOT double-unescape "&amp;lt;tag&amp;gt;" into "<tag>"
    assert.ok(
      readText.includes('&lt;tag&gt;'),
      `Expected literal &lt;tag&gt; preserved without double-unescape, got:\n${readText}`,
    );
    assert.ok(
      readText.includes('sidecar://office-viewer/viewer/ui.html?path='),
    );

    // 3. Write .xlsx with duplicate >31-char sheet names, surgically edit cells + formulas + appendRows, & test rowStart/rowLimit pagination + BOM CSV
    const longPrefix = '超长工作表名称测试非常长非常长非常长非常长非常长';
    await client.callTool({
      name: 'office_write_xlsx',
      arguments: {
        path: xlsxPath,
        sheets: [
          {
            name: '数据表',
            rows: [
              ['项目', '值'],
              ['样品A', 98],
              ['样品B', 102],
            ],
          },
          { name: `${longPrefix}A`, rows: [['列1'], ['值1']] },
          { name: `${longPrefix}B`, rows: [['列1'], ['值2']] },
        ],
      },
    });

    const xlsxEditRes = await client.callTool({
      name: 'office_edit_xlsx',
      arguments: {
        path: xlsxPath,
        sheet: '数据表',
        updates: [
          { cell: 'B2', value: 110 },
          { cell: 'B5', formula: 'SUM(B2:B4)' },
        ],
        appendRows: [['样品C', 90]],
      },
    });
    assert.ok(xlsxEditRes.content[0].text.includes('修改 2 个单元格'));
    assert.ok(xlsxEditRes.content[0].text.includes('追加 1 行'));

    // Verify XLSX integrity via SheetJS
    const editedWb = XLSX.read(fs.readFileSync(xlsxPath), { type: 'buffer' });
    const editedWs = editedWb.Sheets['数据表'];
    assert.equal(editedWs['B2'].v, 110);
    assert.equal(editedWs['A4'].v, '样品C');
    assert.equal(editedWs['B4'].v, 90);
    assert.equal(editedWs['B5'].f, 'SUM(B2:B4)');

    const xlsxReadRes = await client.callTool({
      name: 'office_read',
      arguments: { path: xlsxPath },
    });
    assert.ok(xlsxReadRes.content[0].text.includes('工作表列表 (3)'));
    assert.ok(xlsxReadRes.content[0].text.includes('110'));
    assert.ok(xlsxReadRes.content[0].text.includes('样品C'));
    assert.ok(xlsxReadRes.content[0].text.includes('值2'));

    // Test rowStart/rowLimit pagination
    const xlsxPagedRes = await client.callTool({
      name: 'office_read',
      arguments: { path: xlsxPath, sheet: '数据表', rowStart: 2, rowLimit: 2 },
    });
    assert.ok(xlsxPagedRes.content[0].text.includes('样品B'));
    assert.ok(xlsxPagedRes.content[0].text.includes('样品C'));
    assert.ok(!xlsxPagedRes.content[0].text.includes('样品A'));

    // Create a merged workbook to test cross-page spanId consistency
    const mergedXlsxPath = path.join(tmpRoot, '合并单元格.xlsx');
    const mergedWb = XLSX.utils.book_new();
    const mergedWs = XLSX.utils.aoa_to_sheet([
      ['分类', '指标'],
      ['发酵组', 'pH'],
      ['', '酸度'],
      ['对照组', 'pH'],
    ]);
    mergedWs['!merges'] = [{ s: { r: 1, c: 0 }, e: { r: 2, c: 0 } }];
    XLSX.utils.book_append_sheet(mergedWb, mergedWs, 'Sheet1');
    fs.writeFileSync(mergedXlsxPath, XLSX.write(mergedWb, { type: 'buffer', bookType: 'xlsx' }));

    const csvReadRes = await client.callTool({
      name: 'office_read',
      arguments: { path: csvPath },
    });
    assert.ok(csvReadRes.content[0].text.includes('数值A'));

    // 4. Create & read .pptx (verifying inline order, group transform, EMF skipped, Markdown table escaping/padding)
    await createMinimalPptx(pptxPath);
    const pptReadRes = await client.callTool({
      name: 'office_read',
      arguments: { path: pptxPath },
    });
    const pptText = pptReadRes.content[0].text;
    assert.ok(pptText.includes('第1节\n第二行'), `Inline order/br mismatch:\n${pptText}`);
    assert.ok(pptText.includes('| 列A\\|B | 列C |'), `PPTX table pipe escape failed:\n${pptText}`);
    assert.ok(pptText.includes('| 仅一列 |  |'), `PPTX ragged table padding failed:\n${pptText}`);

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

  // 5. Sidecar HTTP + Security + PDF + SSE verification
  let mockReleasePayload = {
    tag_name: 'v9.9.9',
    html_url: 'https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/tag/v9.9.9',
    name: 'v9.9.9 Test Release',
    published_at: '2026-12-13T12:00:00Z',
    draft: false,
    prerelease: false,
  };
  let mockReleaseHits = 0;
  const mockReleaseServer = http.createServer((_req, res) => {
    mockReleaseHits += 1;
    res.writeHead(200, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify(mockReleasePayload));
  });
  await new Promise((resolve) => mockReleaseServer.listen(0, '127.0.0.1', resolve));
  const mockReleaseAddr = mockReleaseServer.address();
  const mockReleasePort = typeof mockReleaseAddr === 'object' && mockReleaseAddr ? mockReleaseAddr.port : 0;

  const { child, port } = await startSidecarServer(token, {
    OFFICE_VIEWER_UPDATE_API_URL: `http://127.0.0.1:${mockReleasePort}/releases/latest`,
  });
  const baseUrl = `http://127.0.0.1:${port}`;
  const headers = { 'X-Sidecar-Token': token };

  try {
    const health = await fetch(`${baseUrl}/healthz`).then((r) => r.json());
    assert.equal(health.ok, true);

    // Security 1: DNS rebinding Host rejection
    const badHostRes = await rawHttpRequest({
      port,
      reqPath: '/healthz',
      headers: { Host: `evil.example.com:${port}` },
    });
    assert.equal(badHostRes.status, 403, 'Non-loopback Host header must be rejected with 403');

    // Security 2: No wildcard CORS & non-loopback Origin does not get ACAO
    const crossOriginRes = await rawHttpRequest({
      port,
      reqPath: '/healthz',
      headers: { Host: `127.0.0.1:${port}`, Origin: 'https://evil.example.com' },
    });
    assert.equal(
      crossOriginRes.headers['access-control-allow-origin'],
      undefined,
      'Must NOT set Access-Control-Allow-Origin for non-loopback origin',
    );

    // Security 3: Token enforcement on /api/* while /ui.html allows Antigravity loopback load
    const unauthApi = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(docxPath)}`,
    );
    assert.equal(unauthApi.status, 401);

    const loopbackUi = await fetch(`${baseUrl}/ui.html`);
    assert.equal(loopbackUi.status, 200, 'Loopback /ui.html must return 200 for Antigravity Sidecar host');
    const loopbackUiHtml = await loopbackUi.text();
    assert.ok(loopbackUiHtml.includes('id="update-banner"'), 'UI HTML must include #update-banner');
    assert.ok(loopbackUiHtml.includes('id="btn-update-copy"'), 'UI HTML must include #btn-update-copy');
    assert.ok(loopbackUiHtml.includes('id="btn-update-open"'), 'UI HTML must include #btn-update-open');
    assert.ok(loopbackUiHtml.includes('id="menu-check-update"'), 'UI HTML must include #menu-check-update');
    for (const reqId of [
      'ctx-menu',
      'sel-toolbar',
      'comment-modal',
      'outline-drawer',
      'btn-outline-toggle',
      'btn-exit-focus',
      'toggle-ctx-menu',
      'toggle-sel-toolbar',
      'toggle-sync-title',
      'toggle-remember-progress',
    ]) {
      assert.ok(loopbackUiHtml.includes(`id="${reqId}"`), `UI HTML must include #${reqId}`);
    }

    // Durable UI state (survives dynamic Sidecar port / localStorage origin changes)
    const unauthUiState = await fetch(`${baseUrl}/api/ui-state`);
    assert.equal(unauthUiState.status, 401, '/api/ui-state must enforce Sidecar token');
    const uiState0 = await fetch(`${baseUrl}/api/ui-state`, { headers }).then((r) => r.json());
    assert.ok(uiState0.state && typeof uiState0.state === 'object');
    const postUiState = (body) =>
      fetch(`${baseUrl}/api/ui-state`, {
        method: 'POST',
        headers: { ...headers, 'Content-Type': 'application/json' },
        body: JSON.stringify(body),
      });
    assert.equal((await postUiState({ key: 'features', value: { customContextMenu: false } })).status, 200);
    assert.equal((await postUiState({ key: 'progress', value: { 'c:\\a.docx': { wordScrollTop: 120, updatedAt: 1 } } })).status, 200);
    assert.equal((await postUiState({ key: 'evil', value: { x: 1 } })).status, 400, 'Unknown ui-state key must be rejected');
    assert.equal((await postUiState({ key: 'prefs', value: [1, 2] })).status, 400, 'Non-object ui-state value must be rejected');
    assert.equal((await postUiState({ key: 'prefs', value: { big: 'x'.repeat(300 * 1024) } })).status, 400, 'Oversized ui-state must be rejected');
    const uiState1 = await fetch(`${baseUrl}/api/ui-state`, { headers }).then((r) => r.json());
    assert.equal(uiState1.state.features.customContextMenu, false);
    assert.equal(uiState1.state.progress['c:\\a.docx'].wordScrollTop, 120);
    assert.equal(uiState1.state.evil, undefined);
    // Batched patch write & atomic validation
    assert.equal(
      (await postUiState({
        patch: {
          features: { selectionToolbar: false },
          prefs: { wordEngine: 'pdf' },
        },
      })).status,
      200,
    );
    assert.equal(
      (await postUiState({
        patch: {
          features: { customContextMenu: true },
          evil: { x: 1 },
        },
      })).status,
      400,
      'Patch containing unknown key must fail atomically with 400',
    );
    const uiState2 = await fetch(`${baseUrl}/api/ui-state`, { headers }).then((r) => r.json());
    assert.equal(uiState2.state.features.selectionToolbar, false);
    assert.equal(uiState2.state.prefs.wordEngine, 'pdf');
    assert.equal(uiState2.state.evil, undefined);

    // Update-check & allowlisted open-release verification
    const unauthUpdate = await fetch(`${baseUrl}/api/update-check`);
    assert.equal(unauthUpdate.status, 401, '/api/update-check must enforce Sidecar token');

    const update1 = await fetch(`${baseUrl}/api/update-check`, { headers }).then((r) => r.json());
    assert.equal(update1.enabled, true);
    assert.equal(update1.hasUpdate, true);
    assert.equal(update1.latestVersion, '9.9.9');
    assert.equal(
      update1.releaseUrl,
      'https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/tag/v9.9.9',
    );
    assert.ok(update1.upgradePrompt.includes('v9.9.9'));
    const hitsAfterFirst = mockReleaseHits;
    assert.ok(hitsAfterFirst >= 1, 'Expected update check to query mock GitHub endpoint');

    const update2 = await fetch(`${baseUrl}/api/update-check`, { headers }).then((r) => r.json());
    assert.equal(update2.source, 'cache', 'Second update check within TTL must use cache');
    assert.equal(mockReleaseHits, hitsAfterFirst, 'Cached update check must not trigger network call');

    const updateForced = await fetch(`${baseUrl}/api/update-check?force=1`, { headers }).then((r) => r.json());
    assert.equal(updateForced.source, 'network', 'force=1 must bypass disk cache');
    assert.equal(mockReleaseHits, hitsAfterFirst + 1, 'force=1 must query network once');

    mockReleasePayload = {
      ...mockReleasePayload,
      tag_name: 'v2.0.0',
      html_url: 'https://github.com/RaidenMeiDes/antigravity-office-viewer/releases/tag/v2.0.0',
    };
    const updateOlder = await fetch(`${baseUrl}/api/update-check?force=1`, { headers }).then((r) => r.json());
    assert.equal(updateOlder.hasUpdate, false, 'Older release tag must not set hasUpdate=true');
    assert.equal(updateOlder.latestVersion, '2.0.0');

    for (const badUrl of [
      'https://evil.example.com/',
      'file:///C:/Windows/win.ini',
      'javascript:alert(1)',
    ]) {
      const badOpenRelease = await fetch(`${baseUrl}/api/open-release`, {
        method: 'POST',
        headers: { ...headers, 'Content-Type': 'application/json' },
        body: JSON.stringify({ url: badUrl }),
      });
      assert.equal(badOpenRelease.status, 400, `/api/open-release must reject ${badUrl}`);
    }
    console.log('Verified /api/update-check caching, semver comparison & /api/open-release allowlist');

    // Security 4: /api/open-external rejects .exe & UNC paths
    const badExtOpen = await fetch(`${baseUrl}/api/open-external`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: fakeExePath, action: 'open' }),
    });
    assert.equal(badExtOpen.status, 400, '/api/open-external must reject .exe files');

    const uncOpen = await fetch(`${baseUrl}/api/open-external`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify({ path: '\\\\attacker\\share\\evil.docx', action: 'open' }),
    });
    assert.equal(uncOpen.status, 400, '/api/open-external must reject UNC paths');

    // Security 5: /api/events rejects unsupported extension
    const badSse = await fetch(
      `${baseUrl}/api/events?path=${encodeURIComponent(fakeExePath)}&token=${token}`,
    );
    assert.equal(badSse.status, 400, '/api/events must reject non-Office extensions');

    // Security 6: Malformed percent-encoding in /assets returns 400 (not 500)
    const badPercentRes = await rawHttpRequest({
      port,
      reqPath: '/assets/cmaps/%E0%A4%A',
      headers: { Host: `127.0.0.1:${port}` },
    });
    assert.equal(badPercentRes.status, 400, 'Malformed percent-encoding must return 400');

    // Boot JSON injection in /ui.html?path=... & CSP header & cached external assets
    const uiRes = await fetch(
      `${baseUrl}/ui.html?path=${encodeURIComponent(docxPath)}&token=${token}`,
    );
    assert.equal(uiRes.status, 200);
    const csp = uiRes.headers.get('content-security-policy') || '';
    assert.ok(csp.includes("script-src 'self'"), `Expected strict script-src CSP, got: ${csp}`);
    assert.ok(!csp.includes("script-src 'self' 'unsafe-inline'"), 'script-src must not allow unsafe-inline');

    const uiHtml = await uiRes.text();
    assert.ok(uiHtml.includes('id="office-boot"'));
    assert.ok(uiHtml.includes('type="application/json"'));
    assert.ok(uiHtml.includes('发酵豆乳研究进展.docx'));
    assert.ok(uiHtml.includes('/preload.js'));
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
    assert.ok(jsCode.includes('/api/poll'), 'app.js must use /api/poll short polling');
    assert.ok(!jsCode.includes('new EventSource'), 'app.js must not open persistent EventSource connections');
    new Function(jsCode);

    const preloadRes = await fetch(`${baseUrl}/preload.js`);
    assert.equal(preloadRes.status, 200, 'GET /preload.js must return 200');
    assert.ok(preloadRes.headers.get('content-type')?.includes('javascript'));
    const preloadCode = await preloadRes.text();
    new Function(preloadCode);

    const pdfEngineRes = await fetch(`${baseUrl}/assets/pdf-engine.js`);
    assert.equal(pdfEngineRes.status, 200);
    const pdfEngineCode = await pdfEngineRes.text();
    assert.ok(!pdfEngineCode.includes('import.meta'), 'pdf-engine.js must not contain import.meta');
    assert.ok(pdfEngineCode.includes('TextLayer'), 'pdf-engine.js must export TextLayer');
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

    // Load .xlsx, server-side q filter, cross-page merge spanId, & .pptx
    const loadedXlsx = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(xlsxPath)}`,
      { headers },
    ).then((r) => r.json());
    assert.equal(loadedXlsx.kind, 'excel');
    assert.equal(loadedXlsx.rows[1][0], '样品A');
    assert.equal(loadedXlsx.rows[1][1], '110');

    const filteredXlsx = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(xlsxPath)}&q=${encodeURIComponent('样品C')}`,
      { headers },
    ).then((r) => r.json());
    assert.equal(filteredXlsx.filtered, true);
    assert.equal(filteredXlsx.matchedRows, 1);
    assert.deepEqual(filteredXlsx.rowNumbers, [4]);
    assert.equal(filteredXlsx.rows[0][0], '样品C');

    const mergedPage1 = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(path.join(tmpRoot, '合并单元格.xlsx'))}&offset=0&limit=2`,
      { headers },
    ).then((r) => r.json());
    const mergedPage2 = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(path.join(tmpRoot, '合并单元格.xlsx'))}&offset=2&limit=2`,
      { headers },
    ).then((r) => r.json());
    assert.equal(mergedPage1.merges[0]?.spanId, '1:0:2:0');
    assert.equal(mergedPage2.merges[0]?.spanId, '1:0:2:0');

    const loadedPptx = await fetch(
      `${baseUrl}/api/load?path=${encodeURIComponent(pptxPath)}`,
      { headers },
    ).then((r) => r.json());
    assert.equal(loadedPptx.kind, 'ppt');
    assert.equal(loadedPptx.slideWidthPx, 960);
    assert.equal(loadedPptx.slideHeightPx, 540);
    assert.equal(loadedPptx.slides[0].bgColor, '#F8FAFC');
    assert.equal(loadedPptx.slides[0].title, '季度汇报');
    const shapes = loadedPptx.slides[0].elements.filter((el) => el.type === 'shape');
    assert.equal(shapes.length, 2, 'Expected roundRect card shape + accent line shape');
    const accentLine = shapes.find((el) => el.prstGeom === 'line');
    assert.ok(accentLine && accentLine.w === 0 && accentLine.strokeColor === '#D95D39');
    // EMF image must NOT be embedded, while valid PNGs are deduplicated via payload.media + imageId
    const images = loadedPptx.slides[0].elements.filter((el) => el.type === 'image');
    assert.equal(images.length, 1, 'Expected only the PNG image (unsupported .emf skipped)');
    assert.equal(Object.keys(loadedPptx.media || {}).length, 1, 'Shared PNG must be stored once in payload.media');
    assert.ok(loadedPptx.media[images[0].imageId]?.startsWith('data:image/png;base64,'));
    const slide2 = loadedPptx.slides[1];
    assert.ok(slide2, 'Expected slide 2');
    assert.equal(slide2.bgColor, '#EEF2FF', 'Slide 2 must inherit background from slideLayout1');
    const title2 = slide2.elements.find((el) => el.type === 'text' && el.isTitle);
    assert.ok(title2, 'Expected inherited title on slide 2');
    assert.ok(Math.abs(title2.x - 10) < 0.5 && Math.abs(title2.w - 80) < 0.5, 'Expected inherited title x=10%, w=80% from layout');
    assert.equal(title2.paragraphs[0].runs[0].bold, false, 'Title with b="0" must preserve bold=false');
    const img2 = slide2.elements.find((el) => el.type === 'image');
    assert.equal(img2?.imageId, images[0].imageId, 'Slide 2 shared logo must reuse the same imageId');
    // Group child x should be transformed: gx(10%) + (4572000/9144000)*gcx(50%) = 35%
    const groupedText = loadedPptx.slides[0].elements.find(
      (el) => el.type === 'text' && !el.isTitle,
    );
    assert.ok(groupedText, 'Expected grouped text element');
    assert.equal(groupedText.paragraphs[0].bullet, '•');
    assert.equal(groupedText.insetsPx.top, 0);
    assert.ok(groupedText.paragraphs[0].runs.some((r) => r.italic));
    assert.ok(
      Math.abs(groupedText.x - 35) < 0.5,
      `Expected group-transformed x ≈ 35%, got ${groupedText.x}`,
    );

    // Workspace auto-scan (async)
    const wsRes = await fetch(`${baseUrl}/api/workspace-files`, {
      method: 'POST',
      headers: { ...headers, 'Content-Type': 'application/json' },
      body: JSON.stringify({ workspaceUris: [pathToFileURL(tmpRoot).href] }),
    }).then((r) => r.json());
    assert.ok(wsRes.folders.length >= 1);
    assert.equal(wsRes.folders[0].isWorkspace, true);
    assert.equal(wsRes.folders[0].files.length, 5);

    // Word & PPT COM PDF conversion (cold vs cache-hit vs warm-worker reuse)
    if (process.env.SKIP_WORD_PDF_TEST !== '1' && process.platform === 'win32') {
      const tPdf1 = Date.now();
      const pdfRes1 = await fetch(
        `${baseUrl}/api/pdf?path=${encodeURIComponent(docxPath)}`,
        { headers },
      );
      const pdf1Ms = Date.now() - tPdf1;
      if (pdfRes1.status !== 200) {
        throw new Error(`pdfRes1 failed (${pdfRes1.status}): ${await pdfRes1.text()}`);
      }
      assert.equal(pdfRes1.status, 200);
      assert.equal(pdfRes1.headers.get('content-type'), 'application/pdf');
      const pdfBuf1 = Buffer.from(await pdfRes1.arrayBuffer());
      assert.equal(pdfBuf1.subarray(0, 5).toString('ascii'), '%PDF-');

      const pdfjsLegacy = await import('pdfjs-dist/legacy/build/pdf.mjs');
      const pdfjsWorkerLegacy = await import('pdfjs-dist/legacy/build/pdf.worker.mjs');
      globalThis.pdfjsWorker = pdfjsWorkerLegacy;
      const pdfTask = pdfjsLegacy.getDocument({
        data: new Uint8Array(pdfBuf1),
        isEvalSupported: false,
      });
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

      const tPptPdf = Date.now();
      const pptPdfRes = await fetch(
        `${baseUrl}/api/pdf?path=${encodeURIComponent(pptxPath)}`,
        { headers },
      );
      const pptPdfMs = Date.now() - tPptPdf;
      if (pptPdfRes.status !== 200) {
        throw new Error(`pptPdfRes failed (${pptPdfRes.status}): ${await pptPdfRes.text()}`);
      }
      assert.equal(pptPdfRes.headers.get('content-type'), 'application/pdf');
      const pptPdfBuf = Buffer.from(await pptPdfRes.arrayBuffer());
      assert.equal(pptPdfBuf.subarray(0, 5).toString('ascii'), '%PDF-');
      console.log(`PPT PDF timing: first=${pptPdfMs}ms`);
    } else if (process.platform !== 'win32') {
      // On macOS/Linux, /api/pdf must return a clean 500 JSON error without crashing the Sidecar
      const nonWinPdf = await fetch(
        `${baseUrl}/api/pdf?path=${encodeURIComponent(docxPath)}`,
        { headers },
      );
      assert.equal(nonWinPdf.status, 500);
      const healthAfter = await fetch(`${baseUrl}/healthz`).then((r) => r.json());
      assert.equal(healthAfter.ok, true, 'Sidecar must stay alive after non-Windows /api/pdf call');
      console.log('Verified clean non-Windows /api/pdf error without Sidecar crash');
    } else {
      console.log('Skipped Word COM PDF test (SKIP_WORD_PDF_TEST=1)');
    }

    // SSE file-changed & active-changed live reload test
    const sseAbort = new AbortController();
    const sseRes = await fetch(
      `${baseUrl}/api/events?path=${encodeURIComponent(docxPath)}&token=${token}`,
      { signal: sseAbort.signal },
    );
    assert.equal(sseRes.status, 200);

    const ssePromise = new Promise(async (resolve, reject) => {
      const timeout = setTimeout(() => reject(new Error('SSE events timeout')), 6000);
      const reader = sseRes.body.getReader();
      const decoder = new TextDecoder();
      let buf = '';
      try {
        while (true) {
          const { done, value } = await reader.read();
          if (done) break;
          buf += decoder.decode(value, { stream: true });
          if (buf.includes('event: file-changed') && buf.includes('event: active-changed')) {
            clearTimeout(timeout);
            resolve(buf);
            break;
          }
        }
      } catch (err) {
        if (!sseAbort.signal.aborted) reject(err);
      }
    });

    // Touch/modify docxPath AND trigger active_file change to xlsxPath via /api/meta
    await new Promise((r) => setTimeout(r, 400));
    fs.appendFileSync(docxPath, Buffer.alloc(0));
    const now = new Date(Date.now() + 2000);
    fs.utimesSync(docxPath, now, now);
    await fetch(`${baseUrl}/api/meta?path=${encodeURIComponent(xlsxPath)}`, { headers });

    const ssePayload = await ssePromise;
    assert.ok(ssePayload.includes('event: file-changed'));
    assert.ok(ssePayload.includes('event: active-changed'));
    sseAbort.abort();

    // SSE cap regression: opening 3 concurrent /api/events streams evicts the oldest with event: displaced
    // and keeps HTTP/1.1 slots free for GET /ui.html
    const c1Abort = new AbortController();
    const c2Abort = new AbortController();
    const c3Abort = new AbortController();
    try {
      const c1Res = await fetch(`${baseUrl}/api/events?token=${token}`, { signal: c1Abort.signal });
      assert.equal(c1Res.status, 200);
      const c1Displaced = new Promise(async (resolve, reject) => {
        const timer = setTimeout(() => reject(new Error('Expected oldest SSE client to be displaced')), 4000);
        const reader = c1Res.body.getReader();
        const decoder = new TextDecoder();
        let out = '';
        try {
          while (true) {
            const { done, value } = await reader.read();
            if (value) out += decoder.decode(value, { stream: true });
            if (done) {
              clearTimeout(timer);
              resolve(out);
              break;
            }
          }
        } catch (err) {
          clearTimeout(timer);
          if (!c1Abort.signal.aborted) reject(err);
        }
      });

      const c2Res = await fetch(`${baseUrl}/api/events?token=${token}`, { signal: c2Abort.signal });
      assert.equal(c2Res.status, 200);
      const c3Res = await fetch(`${baseUrl}/api/events?token=${token}`, { signal: c3Abort.signal });
      assert.equal(c3Res.status, 200);

      const displacedText = await c1Displaced;
      assert.ok(displacedText.includes('event: displaced'), 'Oldest SSE stream must receive displaced event');

      const uiCheck = await fetch(`${baseUrl}/ui.html`);
      assert.equal(uiCheck.status, 200, 'GET /ui.html must remain responsive with capped SSE clients');
      console.log('Verified SSE connection cap & displacement regression check');
    } finally {
      c1Abort.abort();
      c2Abort.abort();
      c3Abort.abort();
    }

    // /api/poll short-polling regression check
    const unauthPoll = await fetch(`${baseUrl}/api/poll`);
    assert.equal(unauthPoll.status, 401, '/api/poll must enforce Sidecar token');
    const badPoll = await fetch(
      `${baseUrl}/api/poll?path=${encodeURIComponent(fakeExePath)}&token=${token}`,
    );
    assert.equal(badPoll.status, 400, '/api/poll must reject non-Office extensions');

    const poll1 = await fetch(
      `${baseUrl}/api/poll?path=${encodeURIComponent(docxPath)}`,
      { headers },
    ).then((r) => r.json());
    assert.equal(poll1.ok, true);
    assert.equal(poll1.file?.exists, true);
    assert.ok(typeof poll1.file?.mtimeMs === 'number' && poll1.file.mtimeMs > 0);
    assert.ok(typeof poll1.file?.size === 'number' && poll1.file.size > 0);

    const bumpedTime = new Date(Date.now() + 5000);
    fs.utimesSync(docxPath, bumpedTime, bumpedTime);
    await fetch(`${baseUrl}/api/meta?path=${encodeURIComponent(docxPath)}`, { headers });
    const poll2 = await fetch(
      `${baseUrl}/api/poll?path=${encodeURIComponent(docxPath)}`,
      { headers },
    ).then((r) => r.json());
    assert.equal(poll2.ok, true);
    assert.notEqual(poll2.file?.mtimeMs, poll1.file?.mtimeMs, '/api/poll must observe updated file mtimeMs');
    assert.equal(poll2.active?.path, docxPath, '/api/poll must report latest active file');
    console.log('Verified /api/poll short-polling & /preload.js regression checks');

    console.log('ALL SIDECAR + MCP E2E ASSERTIONS PASSED!');
  } finally {
    await stopChild(child);
    await new Promise((resolve) => mockReleaseServer.close(resolve));
    fs.rmSync(tmpRoot, { recursive: true, force: true });
  }
}

run().catch((err) => {
  console.error('E2E FAILED:', err);
  process.exit(1);
});
