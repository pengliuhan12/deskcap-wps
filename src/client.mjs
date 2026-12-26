// Minimal MCP stdio client used by the CLI demo and the WPS end-to-end tests.
import { spawn } from 'node:child_process';
import path from 'node:path';
import readline from 'node:readline';
import { fileURLToPath } from 'node:url';

const HERE = path.dirname(fileURLToPath(import.meta.url));
export const BIN_PATH = path.resolve(HERE, '..', 'bin', 'deskcap.mjs');

export class McpClientError extends Error {
  constructor(message, code) {
    super(message);
    this.name = 'McpClientError';
    this.code = code;
  }
}

export class McpClient {
  constructor({ env = process.env, cwd = process.cwd(), args = [BIN_PATH], command = process.execPath, requestTimeoutMs = 90000 } = {}) {
    this.env = env;
    this.cwd = cwd;
    this.args = args;
    this.command = command;
    this.requestTimeoutMs = requestTimeoutMs;
    this.child = null;
    this.pending = new Map();
    this.seq = 0;
    this.stderrTail = '';
    this.exitPromise = null;
  }

  start() {
    if (this.child) return;
    const child = spawn(this.command, this.args, {
      env: this.env,
      cwd: this.cwd,
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
    });
    this.child = child;
    child.stderr.setEncoding('utf8');
    child.stderr.on('data', (chunk) => {
      this.stderrTail = (this.stderrTail + chunk).slice(-8000);
    });
    this.exitPromise = new Promise((resolve) => {
      child.once('exit', (code, signal) => {
        const err = new McpClientError(`MCP server exited (code=${code}, signal=${signal}). ${this.stderrTail.trim().slice(-1200)}`, 'SERVER_EXITED');
        for (const { reject, timer } of this.pending.values()) {
          clearTimeout(timer);
          reject(err);
        }
        this.pending.clear();
        resolve({ code, signal });
      });
    });
    child.on('error', (err) => {
      for (const { reject, timer } of this.pending.values()) {
        clearTimeout(timer);
        reject(new McpClientError(`MCP server spawn failed: ${err.message}`, 'SPAWN_FAILED'));
      }
      this.pending.clear();
    });
    const rl = readline.createInterface({ input: child.stdout, crlfDelay: Infinity });
    rl.on('line', (line) => {
      if (line.trim() === '') return;
      let msg;
      try {
        msg = JSON.parse(line);
      } catch {
        return;
      }
      const entry = this.pending.get(msg.id);
      if (!entry) return;
      this.pending.delete(msg.id);
      clearTimeout(entry.timer);
      if (msg.error) entry.reject(new McpClientError(msg.error.message || 'JSON-RPC error', msg.error.code));
      else entry.resolve(msg.result);
    });
  }

  request(method, params = {}) {
    this.start();
    const id = ++this.seq;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        if (this.pending.delete(id)) reject(new McpClientError(`MCP request timed out: ${method}`, 'TIMEOUT'));
      }, this.requestTimeoutMs);
      timer.unref?.();
      this.pending.set(id, { resolve, reject, timer });
      try {
        this.child.stdin.write(JSON.stringify({ jsonrpc: '2.0', id, method, params }) + '\n');
      } catch (err) {
        this.pending.delete(id);
        clearTimeout(timer);
        reject(new McpClientError(`Could not write to MCP server: ${err.message}`, 'WRITE_FAILED'));
      }
    });
  }

  notify(method, params = {}) {
    this.start();
    this.child.stdin.write(JSON.stringify({ jsonrpc: '2.0', method, params }) + '\n');
  }

  async initialize(protocolVersion = '2025-06-18') {
    const result = await this.request('initialize', {
      protocolVersion,
      capabilities: {},
      clientInfo: { name: 'deskcap-client', version: '0.1.0' },
    });
    this.notify('notifications/initialized');
    return result;
  }

  listTools() {
    return this.request('tools/list');
  }

  callTool(name, args = {}) {
    return this.request('tools/call', { name, arguments: args });
  }

  async close() {
    const child = this.child;
    if (!child) return;
    try {
      child.stdin.end();
    } catch {
      // ignore
    }
    await Promise.race([this.exitPromise || Promise.resolve(), new Promise((r) => setTimeout(r, 9000))]);
    if (child.exitCode === null) {
      try {
        child.kill();
      } catch {
        // ignore
      }
      await Promise.race([this.exitPromise || Promise.resolve(), new Promise((r) => setTimeout(r, 2000))]);
    }
    this.child = null;
  }
}

/** Convert a tools/call result into the structured payload, throwing a coded error for isError results. */
export function unwrapToolResult(result) {
  if (!result) throw new McpClientError('Empty tool result', 'EMPTY_RESULT');
  if (result.isError) {
    let payload = result.structuredContent && result.structuredContent.error;
    if (!payload) {
      try {
        const parsed = JSON.parse(result.content[0].text);
        payload = parsed.error;
      } catch {
        payload = null;
      }
    }
    const message = payload && payload.message ? payload.message : (result.content && result.content[0] && result.content[0].text) || 'Tool call failed';
    throw new McpClientError(message, payload && payload.code ? payload.code : 'TOOL_ERROR');
  }
  if (result.structuredContent) return result.structuredContent;
  return JSON.parse(result.content[0].text);
}
