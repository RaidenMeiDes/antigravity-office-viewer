import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';

interface PendingJob {
  src: string;
  dst: string;
  resolve: (dst: string) => void;
  reject: (err: Error) => void;
}

const IDLE_SHUTDOWN_MS = 120_000;
const JOB_TIMEOUT_MS = 35_000;

/**
 * Persistent warm Microsoft Word COM worker that converts .docx/.doc files to cached PDFs
 * over a JSON-lines PowerShell STA pipe, automatically shutting down after 120s idle.
 */
export class WordPdfWorker {
  private proc: ChildProcessWithoutNullStreams | null = null;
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
      return fs.existsSync(this.getCachePath(wordPath, cacheDir));
    } catch {
      return false;
    }
  }

  prewarm(wordPath: string, cacheDir: string): void {
    if (this.disposed) return;
    try {
      const stat = fs.statSync(wordPath);
      if (stat.size > 25 * 1024 * 1024) return;
    } catch {
      return;
    }
    void this.convert(wordPath, cacheDir).catch(() => {});
  }

  convert(wordPath: string, cacheDir: string): Promise<string> {
    fs.mkdirSync(cacheDir, { recursive: true });
    const cachedPdf = this.getCachePath(wordPath, cacheDir);
    if (fs.existsSync(cachedPdf)) {
      return Promise.resolve(cachedPdf);
    }

    const existing = this.inFlight.get(cachedPdf);
    if (existing) return existing;

    const promise = new Promise<string>((resolve, reject) => {
      this.enqueue({ src: wordPath, dst: cachedPdf, resolve, reject }, false);
    }).finally(() => {
      this.inFlight.delete(cachedPdf);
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
      try {
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $word.DisplayAlerts = 0
        $anchor = $word.Documents.Add()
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
      }
      if (this.current) {
        const cur = this.current;
        clearTimeout(cur.timer);
        this.current = null;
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
    const cur = this.current;
    if (!cur) return;
    clearTimeout(cur.timer);
    this.current = null;

    try {
      const parsed = JSON.parse(line);
      if (parsed?.ok && fs.existsSync(cur.job.dst)) {
        cur.job.resolve(cur.job.dst);
      } else {
        cur.job.reject(
          new Error(
            `Word 原版 PDF 转换失败: ${parsed?.error || '未生成 PDF 文件'}`,
          ),
        );
      }
    } catch {
      cur.job.reject(new Error(`Word PDF 服务返回无效响应: ${line}`));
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
    if (fs.existsSync(next.job.dst)) {
      next.job.resolve(next.job.dst);
      this.pump();
      return;
    }

    const child = this.ensureWorker();
    const timer = setTimeout(() => {
      if (this.current?.job === next.job) {
        this.current = null;
        this.killProc();
        next.job.reject(new Error('Word 原版 PDF 转换超时 (35s)'));
        this.pump();
      }
    }, JOB_TIMEOUT_MS);

    this.current = { ...next, timer };
    const payload = JSON.stringify({ src: next.job.src, dst: next.job.dst });
    child.stdin.write(`${payload}\n`, 'utf8');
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

  private gracefulCloseProc(): void {
    const child = this.proc;
    this.proc = null;
    if (!child) return;
    try {
      child.stdin.end();
    } catch {
      try {
        child.kill();
      } catch {}
    }
  }

  private killProc(): void {
    const child = this.proc;
    this.proc = null;
    if (!child) return;
    try {
      child.kill();
    } catch {}
  }

  dispose(): void {
    this.disposed = true;
    this.clearIdleTimer();
    if (this.current) {
      clearTimeout(this.current.timer);
      this.current.job.reject(new Error('Word PDF 服务已关闭'));
      this.current = null;
    }
    while (this.queue.length > 0) {
      const item = this.queue.shift();
      item?.job.reject(new Error('Word PDF 服务已关闭'));
    }
    this.gracefulCloseProc();
  }
}
