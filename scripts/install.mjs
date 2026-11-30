import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const SKIP_COPY_NAMES = new Set([
  '.git',
  'node_modules',
  'dist',
  'data',
  'tmp',
  '.office-viewer-install.json',
]);

function parseArgs(argv) {
  let home = os.homedir();
  let skipBuild = false;
  let json = false;

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--skip-build') {
      skipBuild = true;
    } else if (arg === '--json') {
      json = true;
    } else if (arg === '--home') {
      const next = argv[i + 1];
      if (!next) throw new Error('--home 需要传入目录路径');
      home = next;
      i += 1;
    } else if (arg.startsWith('--home=')) {
      const val = arg.slice('--home='.length).trim();
      if (!val) throw new Error('--home 需要传入目录路径');
      home = val;
    }
  }

  return { home: path.resolve(home), skipBuild, json };
}

function runNpm(args, cwd, quiet) {
  const res = spawnSync('npm', args, {
    cwd,
    stdio: quiet ? 'pipe' : 'inherit',
    shell: process.platform === 'win32',
    encoding: 'utf-8',
  });
  if (res.error) throw res.error;
  if (res.status !== 0) {
    const detail = quiet ? `\n${res.stderr || res.stdout || ''}`.trim() : '';
    throw new Error(`npm ${args.join(' ')} 执行失败 (退出码 ${res.status})${detail ? `: ${detail}` : ''}`);
  }
}

function main() {
  const major = Number(process.versions.node.split('.')[0]);
  if (!Number.isFinite(major) || major < 22) {
    throw new Error(`需要 Node.js 22 或更高版本，当前版本为 ${process.version}`);
  }

  const { home, skipBuild, json } = parseArgs(process.argv.slice(2));
  const sourceDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
  const pluginJsonPath = path.join(sourceDir, 'plugin.json');
  const packageJsonPath = path.join(sourceDir, 'package.json');

  if (!fs.existsSync(pluginJsonPath) || !fs.existsSync(packageJsonPath)) {
    throw new Error('缺少 plugin.json 或 package.json，请在完整的 office-viewer 项目目录中运行安装器');
  }

  const pluginMeta = JSON.parse(fs.readFileSync(pluginJsonPath, 'utf-8'));
  const pkgMeta = JSON.parse(fs.readFileSync(packageJsonPath, 'utf-8'));
  if (pluginMeta.name !== 'office-viewer') {
    throw new Error(`plugin.json 的 name 应为 "office-viewer"，实际为 "${pluginMeta.name}"`);
  }

  const version = String(pluginMeta.version || pkgMeta.version || '0.0.0');
  const targetDir = path.join(home, '.gemini', 'config', 'plugins', 'office-viewer');
  const isSameDir = path.resolve(sourceDir) === path.resolve(targetDir);

  if (!isSameDir) {
    fs.mkdirSync(targetDir, { recursive: true });
    fs.cpSync(sourceDir, targetDir, {
      recursive: true,
      force: true,
      filter: (src) => {
        const rel = path.relative(sourceDir, src);
        if (!rel) return true;
        const firstSegment = rel.split(path.sep)[0];
        return !SKIP_COPY_NAMES.has(firstSegment);
      },
    });
  }

  let ranNpmInstall = false;
  let ranBuild = false;

  if (!skipBuild) {
    const hasNodeModules = fs.existsSync(path.join(targetDir, 'node_modules'));
    if (!hasNodeModules) {
      runNpm(['install'], targetDir, json);
      ranNpmInstall = true;
    }

    const hasMcpDist = fs.existsSync(path.join(targetDir, 'dist', 'mcp-server.mjs'));
    const hasSidecarDist = fs.existsSync(path.join(targetDir, 'dist', 'sidecar-server.mjs'));
    if (!isSameDir || !hasMcpDist || !hasSidecarDist) {
      runNpm(['run', 'build'], targetDir, json);
      ranBuild = true;
    }
  }

  const nodePath = process.execPath.replace(/\\/g, '/');
  const sidecarConfigPath = path.join(targetDir, 'sidecars', 'viewer', 'sidecar.json');
  if (fs.existsSync(sidecarConfigPath)) {
    const sidecarConfig = JSON.parse(fs.readFileSync(sidecarConfigPath, 'utf-8'));
    if (sidecarConfig.command !== nodePath) {
      sidecarConfig.command = nodePath;
      fs.writeFileSync(sidecarConfigPath, JSON.stringify(sidecarConfig, null, 2) + '\n', 'utf-8');
    }
  }

  const receipt = {
    id: 'office-viewer',
    version,
    installedAt: new Date().toISOString(),
    nodePath,
    platform: process.platform,
  };
  fs.writeFileSync(
    path.join(targetDir, '.office-viewer-install.json'),
    JSON.stringify(receipt, null, 2) + '\n',
    'utf-8',
  );

  if (json) {
    console.log(
      JSON.stringify({
        ok: true,
        ...receipt,
        targetDir,
        ranNpmInstall,
        ranBuild,
        skippedBuild: skipBuild,
      }),
    );
  } else {
    console.log(`已安装 Antigravity Office Viewer ${version} -> ${targetDir}`);
    console.log(`Sidecar Node 路径已自动配置为: ${nodePath}`);
    console.log('安装过程中未关闭客户端，其他插件、账户设置与聊天记录均已保留。');
    console.log('请在完成当前任务后重新打开 Antigravity 以加载/刷新插件。');
  }
}

try {
  main();
} catch (err) {
  console.error(`安装失败: ${err?.message || err}`);
  process.exit(1);
}
