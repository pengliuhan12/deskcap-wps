// Node <-> Windows PowerShell STA COM worker bridge. One worker per server process; requests are pipelined and the worker answers in order.
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
export const BRIDGE_SCRIPT = path.resolve(HERE, '..', 'ps', 'bridge.ps1');
const PREFIX = '@@DESKCAP@@';

export class BridgeError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'BridgeError';
    this.code = code;
  }
}

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function powershellPath(env) {
  const root = env.SystemRoot || (process.platform === 'win32' ? 'C:\\Windows' : '');
  if (root) {
    const full = path.join(root, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    if (fs.existsSync(full)) return full;
  }
  return 'powershell.exe';
}

export class WpsBridge {
  constructor({ env = process.env, timeoutMs = 90000, scriptPath = BRIDGE_SCRIPT } = {}) {
    this.env = env;
    this.timeoutMs = timeoutMs;
    this.scriptPath = scriptPath;
    this.child = null;
    this.pending = new Map();
    this.seq = 0;
    this.stderrTail = '';
    this.strayStdout = [];
    this.exitPromise = null;
    this.closing = false;
  }

  get running() {
    return Boolean(this.child) && this.child.exitCode === null && !this.closing;
  }

  start() {
    if (this.running) return;
    if (process.platform !== 'win32') {
      throw new BridgeError('UNSUPPORTED_PLATFORM', 'DeskCap drives WPS Spreadsheets through Windows COM; it currently runs only on Windows.');
    }
    if (!fs.existsSync(this.scriptPath)) throw new BridgeError('BRIDGE_MISSING', `PowerShell bridge script not found: ${this.scriptPath}`);
    this.closing = false;
    this.stderrTail = '';
    this.strayStdout = [];
    const exe = powershellPath(this.env);
    const child = spawn(exe, ['-NoProfile', '-NonInteractive', '-STA', '-ExecutionPolicy', 'Bypass', '-File', this.scriptPath], {
      env: this.env,
      cwd: path.dirname(this.scriptPath),
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
    });
    this.child = child;

    this.exitPromise = new Promise((resolve) => {
      child.once('exit', (code, signal) => {
        const tail = this.stderrTail.trim();
        const err = new BridgeError('BRIDGE_EXITED', `WPS bridge worker exited unexpectedly (code=${code}, signal=${signal}).${tail ? ' stderr: ' + tail.slice(-1200) : ''}`);
        for (const { reject, timer } of this.pending.values()) {
          clearTimeout(timer);
          reject(err);
        }
        this.pending.clear();
        if (this.child === child) this.child = null;
        resolve({ code, signal });
      });
    });

    child.on('error', (err) => {
      const error = new BridgeError('BRIDGE_SPAWN_FAILED', `Failed to launch PowerShell bridge: ${err.message}`);
      for (const { reject, timer } of this.pending.values()) {
        clearTimeout(timer);
        reject(error);
      }
      this.pending.clear();
    });

    child.stderr.setEncoding('utf8');
    child.stderr.on('data', (chunk) => {
      this.stderrTail = (this.stderrTail + chunk).slice(-8000);
    });

    const rl = readline.createInterface({ input: child.stdout, crlfDelay: Infinity });
    rl.on('line', (line) => {
      if (!line.startsWith(PREFIX)) {
        if (line.trim() !== '') {
          this.strayStdout.push(line);
          if (this.strayStdout.length > 20) this.strayStdout.shift();
        }
        return;
      }
      let msg;
      try {
        msg = JSON.parse(line.slice(PREFIX.length));
      } catch {
        return;
      }
      this.#handleResponse(msg);
    });
  }

  #handleResponse(msg) {
    if (!msg || typeof msg !== 'object') return;
    const entry = this.pending.get(msg.id);
    if (!entry) return; // e.g. shutdown acknowledgement
    this.pending.delete(msg.id);
    clearTimeout(entry.timer);
    if (msg.ok) entry.resolve(msg.result ?? {});
    else entry.reject(new BridgeError((msg.error && msg.error.code) || 'WPS_ERROR', (msg.error && msg.error.message) || 'WPS bridge reported an unknown error'));
  }

  request(action, params = {}) {
    if (this.closing) return Promise.reject(new BridgeError('BRIDGE_CLOSED', 'WPS bridge is shutting down'));
    this.start();
    const child = this.child;
    const id = `r${++this.seq}`;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        if (this.pending.delete(id)) {
          const tail = this.stderrTail.trim().slice(-800);
          reject(new BridgeError('BRIDGE_TIMEOUT', `WPS bridge timed out after ${this.timeoutMs} ms on action "${action}".${tail ? ' stderr: ' + tail : ''}`));
        }
      }, this.timeoutMs);
      timer.unref?.();
      this.pending.set(id, { resolve, reject, timer });
      try {
        child.stdin.write(JSON.stringify({ id, action, params }) + '\n');
      } catch (err) {
        this.pending.delete(id);
        clearTimeout(timer);
        reject(new BridgeError('BRIDGE_WRITE_FAILED', `Could not send request to WPS bridge: ${err.message}`));
      }
    });
  }

  async close() {
    const child = this.child;
    if (!child) return;
    this.closing = true;
    try {
      child.stdin.write(JSON.stringify({ id: '__shutdown__', action: 'shutdown', params: {} }) + '\n');
      child.stdin.end();
    } catch {
      // already gone
    }
    await Promise.race([this.exitPromise || Promise.resolve(), delay(8000)]);
    if (child.exitCode === null) {
      try {
        child.kill();
      } catch {
        // ignore
      }
      await Promise.race([this.exitPromise || Promise.resolve(), delay(2000)]);
    }
    if (this.child === child) this.child = null;
  }
}
