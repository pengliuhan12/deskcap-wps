import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {
  getDataDir,
  ensureDirSync,
  PolicyError,
  assertNotSystemPath,
  resolveUserPath,
  checkOverwrite,
  summarizeArgs,
  createAuditLogger,
} from '../../src/policy.mjs';

const WIN_ENV = {
  SystemRoot: process.env.SystemRoot || 'C:\\Windows',
  ProgramFiles: process.env.ProgramFiles || 'C:\\Program Files',
  'ProgramFiles(x86)': process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)',
  ProgramW6432: process.env.ProgramW6432 || 'C:\\Program Files',
  ProgramData: process.env.ProgramData || 'C:\\ProgramData',
  OS: 'Windows_NT',
};

function tmpDir(prefix) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
  return dir;
}

test('getDataDir prefers DESKCAP_DATA_DIR, then LOCALAPPDATA, then home', () => {
  const custom = path.resolve(os.tmpdir(), 'deskcap-custom-data');
  assert.equal(getDataDir({ DESKCAP_DATA_DIR: custom, LOCALAPPDATA: 'C:\\L' }), custom);
  assert.equal(getDataDir({ DESKCAP_DATA_DIR: '   ', LOCALAPPDATA: 'C:\\L' }), path.join('C:\\L', 'DeskCap'));
  assert.equal(getDataDir({}), path.join(os.homedir(), '.deskcap'));
});

test('ensureDirSync creates nested directories', () => {
  const dir = path.join(tmpDir('deskcap-policy-'), 'a', 'b', 'c');
  ensureDirSync(dir);
  assert.equal(fs.statSync(dir).isDirectory(), true);
});

test('assertNotSystemPath rejects drive roots and system directories', () => {
  const root = path.parse(path.resolve(os.tmpdir())).root;
  assert.throws(() => assertNotSystemPath(root, WIN_ENV), (e) => e instanceof PolicyError && e.code === 'PROTECTED_PATH');
  for (const key of ['SystemRoot', 'ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432', 'ProgramData']) {
    const base = WIN_ENV[key];
    if (!base) continue;
    const target = path.join(path.resolve(base), 'DeskCapTest', 'x.pdf');
    assert.throws(() => assertNotSystemPath(target, WIN_ENV), (e) => e.code === 'PROTECTED_PATH', `${key}: ${target}`);
  }
  // A sibling directory whose name only shares a prefix with a protected root must be allowed.
  const allowed = path.resolve(WIN_ENV.ProgramFiles + 'Sibling', 'x.pdf');
  assert.doesNotThrow(() => assertNotSystemPath(allowed, WIN_ENV));
  const ok = path.join(tmpDir('deskcap-policy-'), 'x.pdf');
  assert.doesNotThrow(() => assertNotSystemPath(ok, WIN_ENV));
});

test('resolveUserPath resolves, validates extensions and rejects protected targets', () => {
  const workspace = tmpDir('deskcap-ws-');
  const env = { ...WIN_ENV, DESKCAP_WORKSPACE: workspace };
  assert.equal(resolveUserPath('sub/out.pdf', { env, cwd: 'C:\\ignored', allowedExt: '.pdf' }), path.resolve(workspace, 'sub', 'out.pdf'));
  assert.equal(resolveUserPath('sub/out.PDF', { env, cwd: 'C:\\ignored', allowedExt: '.pdf' }), path.resolve(workspace, 'sub', 'out.PDF'));
  const otherCwd = tmpDir('deskcap-cwd-');
  assert.equal(resolveUserPath('o.xlsx', { env: WIN_ENV, cwd: otherCwd, allowedExt: '.xlsx' }), path.resolve(otherCwd, 'o.xlsx'));
  const abs = path.join(workspace, 'abs.pdf');
  assert.equal(resolveUserPath(abs, { env, allowedExt: '.pdf' }), abs);
  assert.throws(() => resolveUserPath('out.docx', { env, allowedExt: '.pdf' }), (e) => e.code === 'INVALID_PATH');
  assert.throws(() => resolveUserPath('', { env }), (e) => e.code === 'INVALID_PATH');
  assert.throws(() => resolveUserPath('a\0.pdf', { env }), (e) => e.code === 'INVALID_PATH');
  assert.throws(() => resolveUserPath(42, { env }), (e) => e.code === 'INVALID_PATH');
  assert.throws(() => resolveUserPath(path.join(WIN_ENV.SystemRoot, 'x.pdf'), { env, allowedExt: '.pdf' }), (e) => e.code === 'PROTECTED_PATH');
  // '~' expands to the home directory: allowed only if home is not protected (skip when it would be protected).
  const tilde = resolveUserPath('~/deskcap-test.pdf', { env, allowedExt: '.pdf' });
  assert.equal(tilde, path.join(os.homedir(), 'deskcap-test.pdf'));
});

test('checkOverwrite refuses silent overwrites and directories', () => {
  const dir = tmpDir('deskcap-overwrite-');
  const file = path.join(dir, 'exists.xlsx');
  fs.writeFileSync(file, 'x');
  assert.doesNotThrow(() => checkOverwrite(file, true));
  assert.throws(() => checkOverwrite(file, false), (e) => e instanceof PolicyError && e.code === 'FILE_EXISTS');
  assert.throws(() => checkOverwrite(file), (e) => e.code === 'FILE_EXISTS');
  assert.doesNotThrow(() => checkOverwrite(path.join(dir, 'missing.xlsx'), false));
  assert.throws(() => checkOverwrite(dir, false), (e) => e.code === 'PATH_IS_DIRECTORY');
  assert.throws(() => checkOverwrite(dir, true), (e) => e.code === 'PATH_IS_DIRECTORY');
});

test('summarizeArgs records metadata and digests, not bulk cell contents', () => {
  const summary = summarizeArgs('wps_write_range', {
    range: 'A1', sheet: 'S', dry_run: false,
    values: [['TOP-SECRET-VALUE', 2, '=A1+B1'], ['more-private-text', 4, true]],
  });
  const text = JSON.stringify(summary);
  assert.equal(text.includes('TOP-SECRET-VALUE'), false);
  assert.equal(text.includes('more-private-text'), false);
  assert.equal(summary.range, 'A1');
  assert.equal(summary.sheet, 'S');
  assert.equal(summary.dry_run, false);
  assert.deepEqual({ rows: summary.values.rows, cols: summary.values.cols, formulas: summary.values.formulas }, { rows: 2, cols: 3, formulas: 1 });
  assert.match(summary.values.sha256, /^[0-9a-f]{16}$/);

  const fmt = summarizeArgs('wps_format_range', { range: 'A1:B2', bold: true, number_format: '0.0%', dry_run: false });
  assert.equal(fmt.bold, true);
  assert.equal(fmt.number_format, '0.0%');
  const filter = summarizeArgs('wps_filter_range', { range: 'A1:C5', field: 2, criteria: '华东', dry_run: false });
  assert.equal(filter.field, 2);
  assert.equal(filter.criteria, '华东');
  const chart = summarizeArgs('wps_chart', { source_range: 'A1:B5', chart_type: 'column', title: 'T', width: 400, height: 300, dry_run: false });
  assert.equal(chart.width, 400);
  assert.equal(chart.height, 300);
  assert.equal(chart.source_range, 'A1:B5');
});

test('createAuditLogger appends JSONL entries with timestamps and never throws on write failure', () => {
  const dir = tmpDir('deskcap-audit-');
  const audit = createAuditLogger(dir);
  audit.log({ tool: 'wps_status', ok: true });
  audit.log({ tool: 'wps_write_range', ok: false, error: { code: 'X', message: 'y' } });
  const lines = fs.readFileSync(audit.file, 'utf8').trim().split(/\r?\n/).map((l) => JSON.parse(l));
  assert.equal(lines.length, 2);
  assert.equal(lines[0].tool, 'wps_status');
  assert.equal(lines[0].ok, true);
  assert.ok(!Number.isNaN(Date.parse(lines[0].ts)));
  assert.equal(lines[1].error.code, 'X');

  // Point the data dir at an existing regular file: append must fail harmlessly and only warn once.
  const bogusDir = path.join(dir, 'not-a-dir');
  fs.writeFileSync(bogusDir, 'x');
  const broken = createAuditLogger(bogusDir);
  const originalError = console.error;
  let warnings = 0;
  console.error = () => { warnings++; };
  try {
    assert.doesNotThrow(() => broken.log({ tool: 'a', ok: true }));
    assert.doesNotThrow(() => broken.log({ tool: 'b', ok: true }));
  } finally {
    console.error = originalError;
  }
  assert.equal(warnings, 1);
});
