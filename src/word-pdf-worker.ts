import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { pruneCacheDir } from './win-helpers.js';

interface PendingJob {
  src: string;
  tmpSrc?: string;
  dst: string;
  tmpDst: string;
  cacheDir: string;
  resolve: (dst: string) => void;
  reject: (err: Error) => void;
}

const IDLE_SHUTDOWN_MS = 120_000;
const JOB_TIMEOUT_MS = 22_000;
const MAX_TEMP_COPY_BYTES = 30 * 1024 * 1024;
const PDF_MAGIC = Buffer.from('%PDF-', 'ascii');

function isValidPdfFile(filePath: string): boolean {
  let fd: number | null = null;
  try {
    const st = fs.statSync(filePath);
    if (!st.isFile() || st.size < PDF_MAGIC.length) return false;
    fd = fs.openSync(filePath, 'r');
    const head = Buffer.alloc(PDF_MAGIC.length);
    const bytesRead = fs.readSync(fd, head, 0, PDF_MAGIC.length, 0);
    return bytesRead === PDF_MAGIC.length && head.equals(PDF_MAGIC);
  } catch {
    return false;
  } finally {
    if (fd !== null) {
      try {
        fs.closeSync(fd);
      } catch {}
    }
  }
}

function safeRemoveFile(filePath: string): void {
  try {
    if (fs.existsSync(filePath)) fs.rmSync(filePath, { force: true });
  } catch {}
}

/**
 * Persistent warm Microsoft Word COM worker that converts .docx/.doc files to cached PDFs
 * over a JSON-lines PowerShell STA pipe, automatically shutting down after 120s idle.
 */
export class WordPdfWorker {
  private proc: ChildProcessWithoutNullStreams | null = null;
  private wordPid: number | null = null;
  private stdoutBuf = '';
  private stderrBuf = '';
  private queue: Array<{
    job: PendingJob;
    retried: boolean;
  }> = [];
  private current: {
    job: PendingJob;
    retried: boolean;
    timer: NodeJS.Timeout;
  } | null = null;
  private inFlight = new Map<string, Promise<string>>();
  private idleTimer: NodeJS.Timeout | null = null;
  private disposed = false;

  getCachePath(wordPath: string, cacheDir: string): string {
    const stat = fs.statSync(wordPath);
    const hash = crypto
      .createHash('sha256')
      .update(`${wordPath}|${stat.size}|${stat.mtimeMs}|pdf`)
      .digest('hex')
      .slice(0, 24);
    return path.join(cacheDir, `${hash}.pdf`);
  }

  hasCache(wordPath: string, cacheDir: string): boolean {
    try {
      const cached = this.getCachePath(wordPath, cacheDir);
      if (isValidPdfFile(cached)) return true;
      if (fs.existsSync(cached)) safeRemoveFile(cached);
      return false;
    } catch {
      return false;
    }
  }

  prewarm(wordPath: string, cacheDir: string): void {
    if (this.disposed || process.platform !== 'win32') return;
    try {
      const stat = fs.statSync(wordPath);
      if (stat.size > 25 * 1024 * 1024) return;
    } catch {
      return;
    }
    void this.convert(wordPath, cacheDir).catch(() => {});
  }

  convert(wordPath: string, cacheDir: string): Promise<string> {
    if (process.platform !== 'win32') {
      return Promise.reject(
        new Error('Word 原版 PDF 转换仅支持 Windows（需要本机安装 Microsoft Word）'),
      );
    }

    fs.mkdirSync(cacheDir, { recursive: true });
    const cachedPdf = this.getCachePath(wordPath, cacheDir);
    if (isValidPdfFile(cachedPdf)) {
      return Promise.resolve(cachedPdf);
    }
    if (fs.existsSync(cachedPdf)) {
      safeRemoveFile(cachedPdf);
    }

    const existing = this.inFlight.get(cachedPdf);
    if (existing) return existing;

    const tmpDst = `${cachedPdf}.${process.pid}.${Date.now()}.${crypto.randomBytes(4).toString('hex')}.tmp.pdf`;
    let tmpSrc: string | undefined;
    let effectiveSrc = wordPath;
    try {
      const st = fs.statSync(wordPath);
      if (st.size <= MAX_TEMP_COPY_BYTES) {
        const candidate = `${tmpDst}.src${path.extname(wordPath).toLowerCase()}`;
        fs.copyFileSync(wordPath, candidate);
        tmpSrc = candidate;
        effectiveSrc = candidate;
      }
    } catch {
      if (tmpSrc) safeRemoveFile(tmpSrc);
      tmpSrc = undefined;
      effectiveSrc = wordPath;
    }

    const promise = new Promise<string>((resolve, reject) => {
      this.enqueue(
        { src: effectiveSrc, tmpSrc, dst: cachedPdf, tmpDst, cacheDir, resolve, reject },
        false,
      );
    }).finally(() => {
      this.inFlight.delete(cachedPdf);
      safeRemoveFile(tmpDst);
      if (tmpSrc) safeRemoveFile(tmpSrc);
    });

    this.inFlight.set(cachedPdf, promise);
    return promise;
  }

  private enqueue(job: PendingJob, retried: boolean): void {
    this.clearIdleTimer();
    this.queue.push({ job, retried });
    this.pump();
  }

  private ensureWorker(): ChildProcessWithoutNullStreams {
    if (this.proc && !this.proc.killed) {
      return this.proc;
    }

    const script = `
      [Console]::InputEncoding = [System.Text.Encoding]::UTF8
      [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
      $sr = New-Object System.IO.StreamReader([Console]::OpenStandardInput(), [System.Text.Encoding]::UTF8)
      $word = $null
      $anchor = $null
      $wordPid = 0
      try {
        $beforePids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        try { $word.AutomationSecurity = 3 } catch {}
        try { $word.Options.ConfirmConversions = $false } catch {}
        $anchor = $word.Documents.Add()
        try {
          $afterPids = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
          $diff = @($afterPids | Where-Object { $beforePids -notcontains $_ })
          if ($diff.Count -ge 1) { $wordPid = [int]$diff[0] }
        } catch {}
        $readyJson = @{ ready = $true; wordPid = $wordPid } | ConvertTo-Json -Compress
        [Console]::Out.WriteLine($readyJson)
        [Console]::Out.Flush()
        while (($line = $sr.ReadLine()) -ne $null) {
          if ([string]::IsNullOrWhiteSpace($line)) { continue }
          $doc = $null
          try {
            $req = $line | ConvertFrom-Json
            $doc = $word.Documents.Open($req.src, $false, $true, $false)
            $doc.ExportAsFixedFormat($req.dst, 17)
            [Console]::Out.WriteLine('{"ok":true}')
            [Console]::Out.Flush()
          } catch {
            $msg = $_.Exception.Message
            $errJson = @{ ok = $false; error = $msg } | ConvertTo-Json -Compress
            [Console]::Out.WriteLine($errJson)
            [Console]::Out.Flush()
          } finally {
            if ($doc -ne $null) {
              try { $doc.Close([ref]$false) } catch {}
              $doc = $null
            }
          }
        }
      } finally {
        if ($anchor -ne $null) {
          try { $anchor.Close([ref]$false) } catch {}
        }
        if ($word -ne $null) {
          try { $word.Quit([ref]$false) } catch {}
          try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
        }
      }
    `;

    this.stdoutBuf = '';
    this.stderrBuf = '';
    this.wordPid = null;
    const child = spawn(
      'powershell.exe',
      ['-NoProfile', '-STA', '-Command', script],
      {
        stdio: ['pipe', 'pipe', 'pipe'],
        windowsHide: true,
      },
    );

    child.stdout.setEncoding('utf8');
    child.stderr.setEncoding('utf8');

    child.stdin.on('error', () => {});

    child.on('error', (err) => {
      if (this.proc === child) {
        this.proc = null;
        this.wordPid = null;
      }
      if (this.current) {
        const cur = this.current;
        clearTimeout(cur.timer);
        this.current = null;
        safeRemoveFile(cur.job.tmpDst);
        cur.job.reject(
          new Error(`启动 Word PDF 服务失败: ${err.message}`),
        );
      }
      while (this.queue.length > 0) {
        const item = this.queue.shift();
        if (item) {
          safeRemoveFile(item.job.tmpDst);
          item.job.reject(
            new Error(`启动 Word PDF 服务失败: ${err.message}`),
          );
        }
      }
    });

    child.stdout.on('data', (chunk: string) => {
      this.stdoutBuf += chunk;
      let idx = this.stdoutBuf.indexOf('\n');
      while (idx !== -1) {
        const line = this.stdoutBuf.slice(0, idx).trim();
        this.stdoutBuf = this.stdoutBuf.slice(idx + 1);
        if (line) this.handleLine(line);
        idx = this.stdoutBuf.indexOf('\n');
      }
    });

    child.stderr.on('data', (chunk: string) => {
      this.stderrBuf += chunk;
      if (this.stderrBuf.length > 4096) {
        this.stderrBuf = this.stderrBuf.slice(-2048);
      }
    });

    child.on('exit', (code) => {
      if (this.proc === child) {
        this.proc = null;
        this.wordPid = null;
      }
      if (this.current) {
        const cur = this.current;
        clearTimeout(cur.timer);
        this.current = null;
        safeRemoveFile(cur.job.tmpDst);
        if (!cur.retried && !this.disposed) {
          this.enqueue(cur.job, true);
        } else {
          cur.job.reject(
            new Error(
              `Word PDF 服务异常退出 (${code}): ${this.stderrBuf.trim() || '请确认已安装 Microsoft Word'}`,
            ),
          );
          this.pump();
        }
      }
    });

    this.proc = child;
    return child;
  }

  private handleLine(line: string): void {
    let parsed: any;
    try {
      parsed = JSON.parse(line);
    } catch {
      const cur = this.current;
      if (!cur) return;
      clearTimeout(cur.timer);
      this.current = null;
      safeRemoveFile(cur.job.tmpDst);
      cur.job.reject(new Error(`Word PDF 服务返回无效响应: ${line}`));
      this.pump();
      return;
    }

    if (parsed?.ready === true) {
      this.wordPid =
        typeof parsed.wordPid === 'number' && parsed.wordPid > 0
          ? parsed.wordPid
          : null;
      return;
    }

    const cur = this.current;
    if (!cur) return;
    clearTimeout(cur.timer);
    this.current = null;

    if (parsed?.ok && isValidPdfFile(cur.job.tmpDst)) {
      try {
        fs.renameSync(cur.job.tmpDst, cur.job.dst);
        pruneCacheDir(cur.job.cacheDir);
        cur.job.resolve(cur.job.dst);
      } catch (err: any) {
        safeRemoveFile(cur.job.tmpDst);
        if (isValidPdfFile(cur.job.dst)) {
          cur.job.resolve(cur.job.dst);
        } else {
          cur.job.reject(
            new Error(`保存 PDF 缓存失败: ${err?.message || String(err)}`),
          );
        }
      }
    } else {
      safeRemoveFile(cur.job.tmpDst);
      cur.job.reject(
        new Error(
          `Word 原版 PDF 转换失败: ${parsed?.error || '未生成有效 PDF 文件'}`,
        ),
      );
    }

    this.pump();
  }

  private pump(): void {
    if (this.current) return;
    const next = this.queue.shift();
    if (!next) {
      this.scheduleIdleShutdown();
      return;
    }

    // Re-check cache in case a previous job produced the same file
    if (isValidPdfFile(next.job.dst)) {
      next.job.resolve(next.job.dst);
      this.pump();
      return;
    }

    const child = this.ensureWorker();
    const timer = setTimeout(() => {
      if (this.current?.job === next.job) {
        this.current = null;
        safeRemoveFile(next.job.tmpDst);
        this.killProc();
        next.job.reject(new Error('Word 原版 PDF 转换超时 (22s)'));
        this.pump();
      }
    }, JOB_TIMEOUT_MS);

    this.current = { ...next, timer };
    const payload = JSON.stringify({ src: next.job.src, dst: next.job.tmpDst });
    try {
      child.stdin.write(`${payload}\n`, 'utf8');
    } catch (err: any) {
      clearTimeout(timer);
      this.current = null;
      safeRemoveFile(next.job.tmpDst);
      next.job.reject(
        new Error(`写入 Word PDF 服务失败: ${err?.message || String(err)}`),
      );
      this.pump();
    }
  }

  private scheduleIdleShutdown(): void {
    this.clearIdleTimer();
    this.idleTimer = setTimeout(() => {
      if (!this.current && this.queue.length === 0) {
        this.gracefulCloseProc();
      }
    }, IDLE_SHUTDOWN_MS);
    this.idleTimer.unref?.();
  }

  private clearIdleTimer(): void {
    if (this.idleTimer) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
  }

  private terminateWordPid(pid: number | null): void {
    if (!pid || process.platform !== 'win32') return;
    try {
      const killer = spawn('taskkill', ['/PID', String(pid), '/F'], {
        stdio: 'ignore',
        windowsHide: true,
      });
      killer.on('error', () => {});
      killer.unref();
    } catch {}
  }

  private gracefulCloseProc(): ChildProcessWithoutNullStreams | null {
    const child = this.proc;
    this.proc = null;
    if (!child) return null;
    try {
      child.stdin.end();
    } catch {
      try {
        child.kill();
      } catch {}
    }
    return child;
  }

  private killProc(): void {
    const child = this.proc;
    const pid = this.wordPid;
    this.proc = null;
    this.wordPid = null;
    if (child) {
      try {
        child.kill();
      } catch {}
    }
    this.terminateWordPid(pid);
  }

  dispose(): void {
    this.disposed = true;
    this.clearIdleTimer();
    if (this.current) {
      clearTimeout(this.current.timer);
      safeRemoveFile(this.current.job.tmpDst);
      this.current.job.reject(new Error('Word PDF 服务已关闭'));
      this.current = null;
    }
    while (this.queue.length > 0) {
      const item = this.queue.shift();
      if (item) {
        safeRemoveFile(item.job.tmpDst);
        item.job.reject(new Error('Word PDF 服务已关闭'));
      }
    }
    this.gracefulCloseProc();
  }

  async disposeAsync(timeoutMs = 1500): Promise<void> {
    this.disposed = true;
    this.clearIdleTimer();
    if (this.current) {
      clearTimeout(this.current.timer);
      safeRemoveFile(this.current.job.tmpDst);
      this.current.job.reject(new Error('Word PDF 服务已关闭'));
      this.current = null;
    }
    while (this.queue.length > 0) {
      const item = this.queue.shift();
      if (item) {
        safeRemoveFile(item.job.tmpDst);
        item.job.reject(new Error('Word PDF 服务已关闭'));
      }
    }
    const child = this.gracefulCloseProc();
    const pid = this.wordPid;
    if (!child || child.exitCode !== null || child.killed) {
      this.wordPid = null;
      return;
    }
    await new Promise<void>((resolve) => {
      let settled = false;
      const done = () => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        resolve();
      };
      const timer = setTimeout(() => {
        try {
          child.kill();
        } catch {}
        this.terminateWordPid(pid);
        this.wordPid = null;
        done();
      }, timeoutMs);
      child.once('exit', () => {
        this.wordPid = null;
        done();
      });
    });
  }
}
