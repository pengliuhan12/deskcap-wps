import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawn, spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { handleRpc, RpcError, SUPPORTED_PROTOCOL_VERSIONS, SERVER_INSTRUCTIONS } from '../../src/server.mjs';
import { VERSION } from '../../src/tools.mjs';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const BIN = path.resolve(HERE, '..', '..', 'bin', 'deskcap.mjs');

function fakeRuntime() {
  const calls = [];
  return {
    calls,
    async executeTool(name, args) {
      calls.push({ name, args });
      return { isError: false, content: [{ type: 'text', text: '{}' }], structuredContent: { ok: true, echoed: args } };
    },
  };
}

test('initialize negotiates protocol version and exposes server info/instructions', async () => {
  const rt = fakeRuntime();
  for (const version of SUPPORTED_PROTOCOL_VERSIONS) {
    const res = await handleRpc({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: version, capabilities: {}, clientInfo: { name: 't', version: '1' } } }, rt);
    assert.equal(res.protocolVersion, version);
    assert.deepEqual(res.capabilities, { tools: { listChanged: false } });
    assert.equal(res.serverInfo.name, 'deskcap');
    assert.equal(res.serverInfo.version, VERSION);
    assert.match(res.serverInfo.title, /DeskCap/);
    assert.equal(res.instructions, SERVER_INSTRUCTIONS);
    assert.match(res.instructions, /dry_run/);
  }
  const fallback = await handleRpc({ jsonrpc: '2.0', id: 2, method: 'initialize', params: { protocolVersion: '1999-01-01' } }, rt);
  assert.equal(fallback.protocolVersion, SUPPORTED_PROTOCOL_VERSIONS[0]);
  const noParams = await handleRpc({ jsonrpc: '2.0', id: 3, method: 'initialize' }, rt);
  assert.equal(noParams.protocolVersion, SUPPORTED_PROTOCOL_VERSIONS[0]);
});

test('ping and tools/list', async () => {
  const rt = fakeRuntime();
  assert.deepEqual(await handleRpc({ jsonrpc: '2.0', id: 1, method: 'ping' }, rt), {});
  const list = await handleRpc({ jsonrpc: '2.0', id: 2, method: 'tools/list' }, rt);
  assert.equal(list.tools.length, 20);
  assert.ok(list.tools.some((t) => t.name === 'wps_export_pdf'));
  assert.ok(list.tools.every((t) => t.inputSchema && t.inputSchema.additionalProperties === false));
});

test('tools/call dispatches to runtime and defaults missing arguments to {}', async () => {
  const rt = fakeRuntime();
  const res = await handleRpc({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'wps_status' } }, rt);
  assert.equal(res.structuredContent.ok, true);
  assert.deepEqual(rt.calls, [{ name: 'wps_status', args: {} }]);
  await handleRpc({ jsonrpc: '2.0', id: 2, method: 'tools/call', params: { name: 'wps_read_range', arguments: { range: 'A1:B2' } } }, rt);
  assert.deepEqual(rt.calls[1], { name: 'wps_read_range', args: { range: 'A1:B2' } });
});

test('JSON-RPC errors: unknown tool, missing params, unknown method, invalid envelopes', async () => {
  const rt = fakeRuntime();
  await assert.rejects(handleRpc({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'nope' } }, rt), (e) => e instanceof RpcError && e.code === -32602);
  await assert.rejects(handleRpc({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: {} }, rt), (e) => e.code === -32602);
  await assert.rejects(handleRpc({ jsonrpc: '2.0', id: 1, method: 'tools/call' }, rt), (e) => e.code === -32602);
  await assert.rejects(handleRpc({ jsonrpc: '2.0', id: 1, method: 'resources/list' }, rt), (e) => e.code === -32601);
  await assert.rejects(handleRpc({ jsonrpc: '1.0', id: 1, method: 'ping' }, rt), (e) => e.code === -32600);
  await assert.rejects(handleRpc({ id: 1, method: 'ping' }, rt), (e) => e.code === -32600);
  await assert.rejects(handleRpc({ jsonrpc: '2.0', id: 1, method: 42 }, rt), (e) => e.code === -32600);
  await assert.rejects(handleRpc([{ jsonrpc: '2.0', id: 1, method: 'ping' }], rt), (e) => e.code === -32600);
  await assert.rejects(handleRpc(null, rt), (e) => e.code === -32600);
  await assert.rejects(handleRpc('ping', rt), (e) => e.code === -32600);
});

async function rawSession(lines) {
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'deskcap-proto-'));
  const child = spawn(process.execPath, [BIN], {
    env: { ...process.env, DESKCAP_DATA_DIR: dataDir, DESKCAP_FORCE_NEW: '1' },
    stdio: ['pipe', 'pipe', 'pipe'],
    windowsHide: true,
  });
  let stdout = '';
  let stderr = '';
  child.stdout.setEncoding('utf8');
  child.stderr.setEncoding('utf8');
  child.stdout.on('data', (c) => { stdout += c; });
  child.stderr.on('data', (c) => { stderr += c; });
  const exitPromise = new Promise((resolve) => child.once('exit', (code) => resolve(code)));
  for (const line of lines) child.stdin.write(line + '\n');
  child.stdin.end();
  let timer;
  const code = await Promise.race([
    exitPromise,
    new Promise((resolve) => { timer = setTimeout(() => resolve('TIMEOUT'), 15000); }),
  ]);
  clearTimeout(timer);
  if (code === 'TIMEOUT') child.kill();
  return { code, stdout, stderr };
}

test('stdio server: full handshake, errors, notifications, parse error, clean shutdown', async () => {
  const { code, stdout, stderr } = await rawSession([
    JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '1' } } }),
    JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }),
    JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'tools/list' }),
    JSON.stringify({ jsonrpc: '2.0', id: 3, method: 'ping' }),
    '{not json',
    JSON.stringify({ jsonrpc: '2.0', id: 4, method: 'unknown/method' }),
    JSON.stringify({ jsonrpc: '2.0', id: 5, method: 'tools/call', params: { name: 'wps_does_not_exist', arguments: {} } }),
    '',
  ]);
  assert.equal(code, 0, `stderr: ${stderr}`);
  const lines = stdout.trim().split(/\r?\n/);
  assert.ok(lines.length >= 5, stdout);
  const byId = {};
  for (const line of lines) {
    const msg = JSON.parse(line); // every stdout line must be valid JSON-RPC
    assert.equal(msg.jsonrpc, '2.0');
    byId[String(msg.id)] = msg;
  }
  assert.equal(byId['1'].result.serverInfo.name, 'deskcap');
  assert.equal(byId['2'].result.tools.length, 20);
  assert.deepEqual(byId['3'].result, {});
  assert.equal(byId['null'].error.code, -32700);
  assert.equal(byId['4'].error.code, -32601);
  assert.equal(byId['5'].error.code, -32602);
  assert.equal(Object.keys(byId).some((k) => k === 'undefined'), false, 'notifications must not produce responses');
  // No response should exist for the notification (5 request ids + 1 parse error id null).
  assert.equal(lines.length, 6);
});

test('stdio server: invalid arguments produce -32602 and do not launch PowerShell', async () => {
  const { code, stdout, stderr } = await rawSession([
    JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'wps_export_pdf', arguments: { output_path: 'x.docx' } } }),
    JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'tools/call', params: 'bad' }),
  ]);
  assert.equal(code, 0, `stderr: ${stderr}`);
  const msgs = stdout.trim().split(/\r?\n/).map((l) => JSON.parse(l));
  const byId = Object.fromEntries(msgs.map((m) => [String(m.id), m]));
  assert.equal(byId['1'].error.code, -32602);
  assert.match(byId['1'].error.message, /Invalid arguments for wps_export_pdf/);
  assert.equal(byId['2'].error.code, -32602);
  assert.equal(stderr.trim(), '');
});

test('CLI --version and --help work without touching WPS', () => {
  const v = spawnSync(process.execPath, [BIN, '--version'], { encoding: 'utf8', windowsHide: true, timeout: 10000 });
  assert.equal(v.status, 0);
  assert.equal(v.stdout.trim(), VERSION);
  const h = spawnSync(process.execPath, [BIN, '--help'], { encoding: 'utf8', windowsHide: true, timeout: 10000 });
  assert.equal(h.status, 0);
  assert.match(h.stdout, /Usage:/);
  assert.match(h.stdout, /dry_run:true/);
  const bad = spawnSync(process.execPath, [BIN, 'nonsense-command'], { encoding: 'utf8', windowsHide: true, timeout: 10000 });
  assert.equal(bad.status, 2);
  assert.match(bad.stderr, /Unknown command/);
});
