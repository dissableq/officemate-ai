import { app } from 'electron';
import fs from 'node:fs';
import path from 'node:path';

const MAX_LOG_BYTES = 1024 * 1024; // 1MB rotation
const MAX_RING_LINES = 120;

const ringBuffer: string[] = [];

export function getLogDir(): string {
  return path.join(app.getPath('userData'), 'logs');
}

export function getLogFilePath(): string {
  return path.join(getLogDir(), 'officemate.log');
}

function appendLine(level: 'INFO' | 'WARN' | 'ERROR', scope: string, message: string): void {
  const ts = new Date().toISOString();
  const cleanMsg = String(message || '').replace(/\r?\n/g, ' | ').slice(0, 1000);
  const line = `[${ts}] [${level}] [${scope}] ${cleanMsg}`;

  ringBuffer.push(line);
  if (ringBuffer.length > MAX_RING_LINES) {
    ringBuffer.shift();
  }

  try {
    const dir = getLogDir();
    fs.mkdirSync(dir, { recursive: true });
    const file = getLogFilePath();
    if (fs.existsSync(file)) {
      const stat = fs.statSync(file);
      if (stat.size >= MAX_LOG_BYTES) {
        const backup = `${file}.1`;
        if (fs.existsSync(backup)) fs.unlinkSync(backup);
        fs.renameSync(file, backup);
      }
    }
    fs.appendFileSync(file, `${line}\n`, 'utf-8');
  } catch {
    // never crash main process on logging failure
  }
}

export const logger = {
  info(scope: string, message: string): void {
    appendLine('INFO', scope, message);
  },
  warn(scope: string, message: string): void {
    appendLine('WARN', scope, message);
  },
  error(scope: string, message: string): void {
    appendLine('ERROR', scope, message);
  },
  getRecentLogs(): string[] {
    return [...ringBuffer];
  },
};
