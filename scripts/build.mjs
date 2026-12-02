import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, '..');
const distDir = path.join(rootDir, 'dist');
const assetsDir = path.join(distDir, 'assets');
const pkgMeta = JSON.parse(
  fs.readFileSync(path.join(rootDir, 'package.json'), 'utf-8'),
);
const packageVersion = String(pkgMeta.version || '0.0.0');

fs.mkdirSync(assetsDir, { recursive: true });

// Remove obsolete artifacts if present
for (const oldFile of ['server.mjs', 'app.html']) {
  const p = path.join(distDir, oldFile);
  if (fs.existsSync(p)) {
    fs.rmSync(p, { force: true });
  }
}

// 1. Build MCP Server
await esbuild.build({
  entryPoints: [path.join(rootDir, 'src', 'mcp-server.ts')],
  outfile: path.join(distDir, 'mcp-server.mjs'),
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node22',
  packages: 'external',
  define: {
    PACKAGE_VERSION: JSON.stringify(packageVersion),
  },
  sourcemap: false,
});

// 2. Build Sidecar HTTP Server
await esbuild.build({
  entryPoints: [path.join(rootDir, 'src', 'sidecar-server.ts')],
  outfile: path.join(distDir, 'sidecar-server.mjs'),
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node22',
  packages: 'external',
  define: {
    PACKAGE_VERSION: JSON.stringify(packageVersion),
  },
  sourcemap: false,
});

// 3. Build cacheable classic IIFE browser JS & CSS assets
const uiResult = await esbuild.build({
  entryPoints: [path.join(rootDir, 'src', 'sidecar-ui', 'app.ts')],
  bundle: true,
  write: false,
  platform: 'browser',
  format: 'iife',
  target: 'chrome110',
  minify: true,
});

const pdfEngineResult = await esbuild.build({
  entryPoints: [path.join(rootDir, 'src', 'sidecar-ui', 'pdf-engine.ts')],
  bundle: true,
  write: false,
  platform: 'browser',
  format: 'iife',
  target: 'chrome110',
  define: {
    'import.meta.url': '""',
  },
  minify: true,
});

const jsText = uiResult.outputFiles[0].text;
const pdfEngineText = pdfEngineResult.outputFiles[0].text;
const cssText = fs.readFileSync(
  path.join(rootDir, 'src', 'sidecar-ui', 'styles.css'),
  'utf-8',
);

const jsHash = crypto.createHash('sha256').update(jsText).digest('hex').slice(0, 8);
const pdfEngineHash = crypto
  .createHash('sha256')
  .update(pdfEngineText)
  .digest('hex')
  .slice(0, 8);
const cssHash = crypto.createHash('sha256').update(cssText).digest('hex').slice(0, 8);

fs.writeFileSync(path.join(assetsDir, 'app.js'), jsText, 'utf-8');
fs.writeFileSync(path.join(assetsDir, 'pdf-engine.js'), pdfEngineText, 'utf-8');
fs.writeFileSync(path.join(assetsDir, 'styles.css'), cssText, 'utf-8');

// Remove unused standalone pdf.worker.mjs if present
const oldWorker = path.join(assetsDir, 'pdf.worker.mjs');
if (fs.existsSync(oldWorker)) {
  fs.rmSync(oldWorker, { force: true });
}

// 4. Copy PDF.js CJK cmaps and standard fonts
const pdfDistDir = path.join(rootDir, 'node_modules', 'pdfjs-dist');
fs.cpSync(path.join(pdfDistDir, 'cmaps'), path.join(assetsDir, 'cmaps'), {
  recursive: true,
});
fs.cpSync(
  path.join(pdfDistDir, 'standard_fonts'),
  path.join(assetsDir, 'standard_fonts'),
  { recursive: true },
);

const htmlTemplate = fs.readFileSync(
  path.join(rootDir, 'src', 'sidecar-ui', 'template.html'),
  'utf-8',
);

const finalHtml = htmlTemplate
  .replace('/*__CSS_HREF__*/', `/assets/styles.css?v=${cssHash}`)
  .replace('/*__JS_SRC__*/', `/assets/app.js?v=${jsHash}`)
  .replace(
    '/*__PDF_ENGINE_SRC__*/',
    `/assets/pdf-engine.js?v=${pdfEngineHash}`,
  );

const outHtmlPath = path.join(distDir, 'sidecar-ui.html');
fs.writeFileSync(outHtmlPath, finalHtml, 'utf-8');

const mcpBytes = fs.statSync(path.join(distDir, 'mcp-server.mjs')).size;
const sidecarBytes = fs.statSync(path.join(distDir, 'sidecar-server.mjs')).size;
const jsBytes = fs.statSync(path.join(assetsDir, 'app.js')).size;
const pdfEngineBytes = fs.statSync(path.join(assetsDir, 'pdf-engine.js')).size;
const cssBytes = fs.statSync(path.join(assetsDir, 'styles.css')).size;
const htmlBytes = fs.statSync(outHtmlPath).size;

console.log(`Built dist/mcp-server.mjs      (${(mcpBytes / 1024).toFixed(1)} KB)`);
console.log(`Built dist/sidecar-server.mjs  (${(sidecarBytes / 1024).toFixed(1)} KB)`);
console.log(`Built dist/assets/app.js       (${(jsBytes / 1024).toFixed(1)} KB)`);
console.log(`Built dist/assets/pdf-engine.js (${(pdfEngineBytes / 1024).toFixed(1)} KB)`);
console.log(`Built dist/assets/styles.css   (${(cssBytes / 1024).toFixed(1)} KB)`);
console.log(`Built dist/sidecar-ui.html     (${(htmlBytes / 1024).toFixed(1)} KB)`);
