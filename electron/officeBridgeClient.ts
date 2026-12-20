import { app } from 'electron';
import { ChildProcess, spawn } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';

interface BridgeLaunchSpec {
  command: string;
  args: string[];
  cwd: string;
}

export class OfficeBridgeClient {
  private proc: ChildProcess | null = null;
  private port: number | null = null;
  private token: string = crypto.randomBytes(16).toString('hex');
  private startPromise: Promise<void> | null = null;
  private lastStderr = '';

  private resolveBridgeLaunch(token: string): BridgeLaunchSpec {
    const exeCandidates = [
      path.join(process.resourcesPath || '', 'bridge', 'office-bridge.exe'),
      path.join(app.getAppPath(), '..', 'bridge', 'office-bridge.exe'),
      path.join(process.cwd(), 'build-resources', 'bridge', 'office-bridge', 'office-bridge.exe'),
    ];

    for (const exePath of exeCandidates) {
      if (exePath && fs.existsSync(exePath)) {
        return {
          command: exePath,
          args: ['--port', '0', '--token', token],
          cwd: path.dirname(exePath),
        };
      }
    }

    const candidatesRoot = [
      app.getAppPath(),
      process.cwd(),
      path.resolve(__dirname, '..'),
      process.resourcesPath || '',
    ].filter(Boolean);

    for (const root of candidatesRoot) {
      const script = path.join(root, 'python-bridge', 'server.py');
      if (fs.existsSync(script)) {
        const venvPython = path.join(root, 'python-bridge', '.venv', 'Scripts', 'python.exe');
        return {
          command: fs.existsSync(venvPython) ? venvPython : 'python',
          args: ['-u', script, '--port', '0', '--token', token],
          cwd: path.dirname(script),
        };
      }
    }
    throw new Error('未找到 Office 桥接引擎（office-bridge.exe 或 python-bridge/server.py），请重新安装或检查项目完整性。');
  }

  public async ensureStarted(): Promise<void> {
    if (this.proc && this.port !== null && !this.proc.killed) {
      return;
    }
    if (this.startPromise) {
      return this.startPromise;
    }
    this.startPromise = this.spawnBridge();
    try {
      await this.startPromise;
    } finally {
      this.startPromise = null;
    }
  }

  private spawnBridge(): Promise<void> {
    return new Promise((resolve, reject) => {
      this.token = crypto.randomBytes(16).toString('hex');
      const launch = this.resolveBridgeLaunch(this.token);
      this.port = null;
      this.lastStderr = '';

      const child = spawn(launch.command, launch.args, {
        cwd: launch.cwd,
        windowsHide: true,
        stdio: ['ignore', 'pipe', 'pipe'],
      });
      this.proc = child;

      let settled = false;
      let stdoutBuf = '';
      const timer = setTimeout(() => {
        if (!settled) {
          settled = true;
          reject(new Error(`Office 桥接启动超时：${this.lastStderr || '无响应'}`));
        }
      }, 20000);

      child.stdout?.on('data', (chunk: Buffer) => {
        stdoutBuf += chunk.toString('utf-8');
        const lines = stdoutBuf.split(/\r?\n/);
        stdoutBuf = lines.pop() ?? '';
        for (const line of lines) {
          const trimmed = line.trim();
          if (!trimmed) continue;
          try {
            const parsed = JSON.parse(trimmed) as { ready?: boolean; port?: number };
            if (parsed.ready && typeof parsed.port === 'number' && !settled) {
              this.port = parsed.port;
              settled = true;
              clearTimeout(timer);
              resolve();
              return;
            }
          } catch {
            // ignore non-JSON stdout line
          }
        }
      });

      child.stderr?.on('data', (chunk: Buffer) => {
        this.lastStderr = (this.lastStderr + chunk.toString('utf-8')).slice(-1000);
      });

      child.on('exit', (code) => {
        this.proc = null;
        this.port = null;
        if (!settled) {
          settled = true;
          clearTimeout(timer);
          reject(new Error(`Office 桥接进程退出 (code=${code})：${this.lastStderr}`));
        }
      });

      child.on('error', (err) => {
        if (!settled) {
          settled = true;
          clearTimeout(timer);
          reject(err);
        }
      });
    });
  }

  private async doFetch<T>(method: 'GET' | 'POST', route: string, body?: unknown): Promise<T> {
    if (this.port === null) {
      throw new Error('Office 桥接端口未就绪。');
    }
    const url = `http://127.0.0.1:${this.port}${route}`;
    // Full-document typesetting and large sheet operations can take longer than 25s
    const timeoutMs = route.startsWith('/api/actions/execute') || route.startsWith('/api/actions/undo')
      ? 120000
      : 20000;
    const resp = await fetch(url, {
      method,
      headers: {
        'Content-Type': 'application/json',
        'X-Bridge-Token': this.token,
      },
      body: body !== undefined ? JSON.stringify(body) : undefined,
      signal: AbortSignal.timeout(timeoutMs),
    });
    if (!resp.ok) {
      throw new Error(`Office 桥接请求失败 (HTTP ${resp.status})`);
    }
    return (await resp.json()) as T;
  }

  public async request<T>(method: 'GET' | 'POST', route: string, body?: unknown): Promise<T> {
    await this.ensureStarted();
    try {
      return await this.doFetch<T>(method, route, body);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      // Auto-recover once if the local bridge process exited or refused connection
      const isConnLost =
        !this.proc ||
        this.proc.killed ||
        /ECONNREFUSED|ECONNRESET|fetch failed/i.test(msg);
      if (isConnLost && (method === 'GET' || route === '/api/actions/preview')) {
        this.stop();
        await this.ensureStarted();
        return await this.doFetch<T>(method, route, body);
      }
      throw err;
    }
  }

  public stop(): void {
    if (this.proc && !this.proc.killed) {
      try {
        this.proc.kill();
      } catch {
        // ignore
      }
    }
    this.proc = null;
    this.port = null;
  }
}
