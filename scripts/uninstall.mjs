import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

function parseArgs(argv) {
  let home = os.homedir();
  let keepData = false;
  let json = false;

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--keep-data') {
      keepData = true;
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

  return { home: path.resolve(home), keepData, json };
}

function isInsideOrSame(target, candidate) {
  const rel = path.relative(path.resolve(target), path.resolve(candidate));
  return rel === '' || (!rel.startsWith('..') && !path.isAbsolute(rel));
}

function main() {
  const { home, keepData, json } = parseArgs(process.argv.slice(2));
  const pluginsRoot = path.join(home, '.gemini', 'config', 'plugins');
  const targetDir = path.join(pluginsRoot, 'office-viewer');
  const dataRoot = path.join(home, '.gemini', 'antigravity', 'plugin_data');
  const dataDir = path.join(dataRoot, 'office-viewer');

  if (path.dirname(targetDir) !== pluginsRoot || path.basename(targetDir) !== 'office-viewer') {
    throw new Error(`插件目录校验失败: ${targetDir}`);
  }
  if (path.dirname(dataDir) !== dataRoot || path.basename(dataDir) !== 'office-viewer') {
    throw new Error(`数据目录校验失败: ${dataDir}`);
  }

  let removedPlugin = false;
  let skippedPluginCwd = false;
  if (fs.existsSync(targetDir)) {
    if (isInsideOrSame(targetDir, process.cwd())) {
      skippedPluginCwd = true;
    } else {
      fs.rmSync(targetDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
      removedPlugin = true;
    }
  }

  let removedData = false;
  if (!keepData && fs.existsSync(dataDir)) {
    fs.rmSync(dataDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
    removedData = true;
  }

  if (json) {
    console.log(
      JSON.stringify({
        ok: true,
        targetDir,
        dataDir,
        removedPlugin,
        skippedPluginCwd,
        removedData,
        keptData: keepData,
      }),
    );
  } else {
    if (skippedPluginCwd) {
      console.warn(`注意: 当前工作目录位于 ${targetDir} 内，请先切换到其他目录后再删除插件目录，或手动移除该目录。`);
    } else if (removedPlugin) {
      console.log(`已移除插件目录: ${targetDir}`);
    } else {
      console.log(`未检测到已安装的插件目录: ${targetDir}`);
    }

    if (keepData) {
      console.log(`已按 --keep-data 保留插件数据目录: ${dataDir}`);
    } else if (removedData) {
      console.log(`已清理插件数据目录: ${dataDir}`);
    }
    console.log('已保留其他插件、账户设置与原生聊天记录。');
  }
}

try {
  main();
} catch (err) {
  console.error(`卸载失败: ${err?.message || err}`);
  process.exit(1);
}
