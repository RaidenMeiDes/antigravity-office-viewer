import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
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

const MANAGED_SUBDIRS = ['src', 'scripts', 'rules', 'skills', 'sidecars', 'assets'];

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

function computeDepsHash(dir) {
  const lockPath = path.join(dir, 'package-lock.json');
  const pkgPath = path.join(dir, 'package.json');
  const hash = crypto.createHash('sha256');
  if (fs.existsSync(lockPath)) {
    hash.update(fs.readFileSync(lockPath));
  } else if (fs.existsSync(pkgPath)) {
    hash.update(fs.readFileSync(pkgPath));
  }
  return hash.digest('hex').slice(0, 16);
}

function resolveNpmCommand() {
  const nodeDir = path.dirname(process.execPath);
  const envPathKey =
    Object.keys(process.env).find((k) => k.toLowerCase() === 'path') || 'PATH';
  const currentPath = process.env[envPathKey] || '';
  const pathSep = process.platform === 'win32' ? ';' : ':';
  const env = {
    ...process.env,
    [envPathKey]: `${nodeDir}${pathSep}${currentPath}`,
  };

  // Prefer bundled npm-cli.js executed directly by process.execPath (handles embedded node reliably)
  const npmCliCandidates =
    process.platform === 'win32'
      ? [path.join(nodeDir, 'node_modules', 'npm', 'bin', 'npm-cli.js')]
      : [
          path.join(nodeDir, '..', 'lib', 'node_modules', 'npm', 'bin', 'npm-cli.js'),
          path.join(nodeDir, 'node_modules', 'npm', 'bin', 'npm-cli.js'),
        ];
  for (const cliPath of npmCliCandidates) {
    if (fs.existsSync(cliPath)) {
      return {
        command: process.execPath,
        prefixArgs: [cliPath],
        shell: false,
        env,
      };
    }
  }

  // Fallback to npm binary sibling to process.execPath
  const siblingNpm = path.join(
    nodeDir,
    process.platform === 'win32' ? 'npm.cmd' : 'npm',
  );
  if (fs.existsSync(siblingNpm)) {
    return {
      command: siblingNpm,
      prefixArgs: [],
      shell: process.platform === 'win32',
      env,
    };
  }

  return {
    command: 'npm',
    prefixArgs: [],
    shell: process.platform === 'win32',
    env,
  };
}

function runNpm(args, cwd, quiet, allowFail = false) {
  const npm = resolveNpmCommand();
  const res = spawnSync(npm.command, [...npm.prefixArgs, ...args], {
    cwd,
    env: npm.env,
    stdio: quiet ? 'pipe' : 'inherit',
    shell: npm.shell,
    encoding: 'utf-8',
  });
  if (res.error) {
    if (allowFail) return false;
    throw res.error;
  }
  if (res.status !== 0) {
    if (allowFail) return false;
    const detail = quiet ? `\n${res.stderr || res.stdout || ''}`.trim() : '';
    throw new Error(
      `npm ${args.join(' ')} 执行失败 (退出码 ${res.status})${detail ? `: ${detail}` : ''}`,
    );
  }
  return true;
}

function pruneStaleEntries(srcDir, dstDir) {
  if (!fs.existsSync(dstDir)) return;
  for (const entry of fs.readdirSync(dstDir, { withFileTypes: true })) {
    const srcPath = path.join(srcDir, entry.name);
    const dstPath = path.join(dstDir, entry.name);
    if (!fs.existsSync(srcPath)) {
      try {
        fs.rmSync(dstPath, { recursive: true, force: true });
      } catch (err) {
        if (err?.code !== 'EPERM' && err?.code !== 'EBUSY') throw err;
      }
    } else if (entry.isDirectory()) {
      pruneStaleEntries(srcPath, dstPath);
    }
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
    throw new Error(
      '缺少 plugin.json 或 package.json，请在完整的 office-viewer 项目目录中运行安装器',
    );
  }

  const pluginMeta = JSON.parse(fs.readFileSync(pluginJsonPath, 'utf-8'));
  const pkgMeta = JSON.parse(fs.readFileSync(packageJsonPath, 'utf-8'));
  if (pluginMeta.name !== 'office-viewer') {
    throw new Error(
      `plugin.json 的 name 应为 "office-viewer"，实际为 "${pluginMeta.name}"`,
    );
  }

  const version = String(pluginMeta.version || pkgMeta.version || '0.0.0');
  const targetDir = path.join(home, '.gemini', 'config', 'plugins', 'office-viewer');
  const isSameDir = path.resolve(sourceDir) === path.resolve(targetDir);
  const receiptPath = path.join(targetDir, '.office-viewer-install.json');

  let prevReceipt = null;
  if (fs.existsSync(receiptPath)) {
    try {
      prevReceipt = JSON.parse(fs.readFileSync(receiptPath, 'utf-8'));
    } catch {}
  }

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
    // Prune stale files from managed directories without failing on Windows CWD locks
    for (const sub of MANAGED_SUBDIRS) {
      pruneStaleEntries(path.join(sourceDir, sub), path.join(targetDir, sub));
    }
  }

  const depsHash = computeDepsHash(targetDir);
  let ranNpmInstall = false;
  let ranBuild = false;

  if (!skipBuild) {
    const hasNodeModules = fs.existsSync(path.join(targetDir, 'node_modules'));
    const depsChanged = !prevReceipt || prevReceipt.depsHash !== depsHash;
    if (!hasNodeModules || depsChanged) {
      const hasLock = fs.existsSync(path.join(targetDir, 'package-lock.json'));
      const ciOk = hasLock ? runNpm(['ci'], targetDir, json, true) : false;
      if (!ciOk) {
        runNpm(['install'], targetDir, json);
      }
      ranNpmInstall = true;
    }

    const hasMcpDist = fs.existsSync(path.join(targetDir, 'dist', 'mcp-server.mjs'));
    const hasSidecarDist = fs.existsSync(
      path.join(targetDir, 'dist', 'sidecar-server.mjs'),
    );
    if (!isSameDir || !hasMcpDist || !hasSidecarDist || ranNpmInstall) {
      runNpm(['run', 'build'], targetDir, json);
      ranBuild = true;
    }
  }

  const nodePath = process.execPath.replace(/\\/g, '/');

  const sidecarConfigPath = path.join(
    targetDir,
    'sidecars',
    'viewer',
    'sidecar.json',
  );
  if (fs.existsSync(sidecarConfigPath)) {
    const sidecarConfig = JSON.parse(fs.readFileSync(sidecarConfigPath, 'utf-8'));
    if (sidecarConfig.command !== nodePath) {
      sidecarConfig.command = nodePath;
      fs.writeFileSync(
        sidecarConfigPath,
        JSON.stringify(sidecarConfig, null, 2) + '\n',
        'utf-8',
      );
    }
  }

  const mcpConfigPath = path.join(targetDir, 'mcp_config.json');
  if (fs.existsSync(mcpConfigPath)) {
    const mcpConfig = JSON.parse(fs.readFileSync(mcpConfigPath, 'utf-8'));
    const officeServer = mcpConfig?.mcpServers?.office;
    if (officeServer && officeServer.command !== nodePath) {
      officeServer.command = nodePath;
      fs.writeFileSync(
        mcpConfigPath,
        JSON.stringify(mcpConfig, null, 2) + '\n',
        'utf-8',
      );
    }
  }

  const receipt = {
    id: 'office-viewer',
    version,
    depsHash,
    installedAt: new Date().toISOString(),
    nodePath,
    platform: process.platform,
  };
  fs.writeFileSync(receiptPath, JSON.stringify(receipt, null, 2) + '\n', 'utf-8');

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
    console.log(`Sidecar & MCP Node 路径已自动配置为: ${nodePath}`);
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
