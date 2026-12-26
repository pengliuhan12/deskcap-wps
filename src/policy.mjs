// Local safety policy: data directory, output path guards, audit trail.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';

export class PolicyError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'PolicyError';
    this.code = code;
  }
}

export function getDataDir(env = process.env) {
  const override = env.DESKCAP_DATA_DIR;
  if (typeof override === 'string' && override.trim() !== '') return path.resolve(override.trim());
  if (env.LOCALAPPDATA) return path.join(env.LOCALAPPDATA, 'DeskCap');
  return path.join(os.homedir(), '.deskcap');
}

export function ensureDirSync(dir) {
  fs.mkdirSync(dir, { recursive: true });
  return dir;
}

function systemRoots(env = process.env) {
  const roots = [];
  if (env.SystemRoot) roots.push(env.SystemRoot);
  else if (env.windir) roots.push(env.windir);
  else if (process.platform === 'win32') roots.push('C:\\Windows');
  for (const key of ['ProgramFiles', 'ProgramFiles(x86)', 'ProgramW6432', 'ProgramData']) {
    if (env[key]) roots.push(env[key]);
  }
  if (process.platform === 'win32' && roots.length === 0) {
    roots.push('C:\\Windows', 'C:\\Program Files', 'C:\\Program Files (x86)');
  }
  return roots.map((r) => path.resolve(r));
}

/** Refuse writing into Windows / Program Files / ProgramData or at a drive root. */
export function assertNotSystemPath(absPath, env = process.env) {
  const resolved = path.resolve(absPath);
  const parsed = path.parse(resolved);
  if (resolved === parsed.root) throw new PolicyError('PROTECTED_PATH', `Refusing to write to a drive root: ${resolved}`);
  const fold = (p) => (process.platform === 'win32' || env.OS === 'Windows_NT' ? p.toLowerCase() : p);
  for (const root of systemRoots(env)) {
    const r = fold(root);
    const target = fold(resolved);
    if (target === r || target.startsWith(r.endsWith(path.sep) ? r : r + path.sep)) {
      throw new PolicyError('PROTECTED_PATH', `Refusing to write inside a protected system directory (${root}): ${resolved}`);
    }
  }
}

/** Resolve a user-supplied output path against DESKCAP_WORKSPACE or the server cwd, then guard it. */
export function resolveUserPath(input, { env = process.env, cwd = process.cwd(), allowedExt } = {}) {
  if (typeof input !== 'string' || input.length === 0) throw new PolicyError('INVALID_PATH', 'path must be a non-empty string');
  if (input.includes('\0')) throw new PolicyError('INVALID_PATH', 'path must not contain NUL bytes');
  let expanded = input;
  if (expanded === '~' || /^~[\\/]/.test(expanded)) expanded = path.join(os.homedir(), expanded.slice(1));
  const workspace = typeof env.DESKCAP_WORKSPACE === 'string' && env.DESKCAP_WORKSPACE.trim() !== '' ? env.DESKCAP_WORKSPACE.trim() : cwd;
  const resolved = path.isAbsolute(expanded) ? path.resolve(expanded) : path.resolve(workspace, expanded);
  if (allowedExt && path.extname(resolved).toLowerCase() !== allowedExt.toLowerCase()) {
    throw new PolicyError('INVALID_PATH', `path must end with ${allowedExt}: ${resolved}`);
  }
  assertNotSystemPath(resolved, env);
  return resolved;
}

/**
 * Resolve an existing input file against DESKCAP_WORKSPACE or cwd, enforce an extension allow-list,
 * block protected system directories (including via symlinks/junctions) and require a regular file.
 */
export function resolveExistingPath(input, { env = process.env, cwd = process.cwd(), allowedExt } = {}) {
  if (typeof input !== 'string' || input.length === 0) throw new PolicyError('INVALID_PATH', 'path must be a non-empty string');
  if (input.includes('\0')) throw new PolicyError('INVALID_PATH', 'path must not contain NUL bytes');
  let expanded = input;
  if (expanded === '~' || /^~[\\/]/.test(expanded)) expanded = path.join(os.homedir(), expanded.slice(1));
  const workspace = typeof env.DESKCAP_WORKSPACE === 'string' && env.DESKCAP_WORKSPACE.trim() !== '' ? env.DESKCAP_WORKSPACE.trim() : cwd;
  const resolved = path.isAbsolute(expanded) ? path.resolve(expanded) : path.resolve(workspace, expanded);
  const allowed = Array.isArray(allowedExt) ? allowedExt : allowedExt ? [allowedExt] : null;
  if (allowed) {
    const ext = path.extname(resolved).toLowerCase();
    if (!allowed.some((e) => e.toLowerCase() === ext)) {
      throw new PolicyError('INVALID_PATH', `path must end with one of ${allowed.join(', ')}: ${resolved}`);
    }
  }
  assertNotSystemPath(resolved, env);
  let real;
  try {
    real = fs.realpathSync.native(resolved);
  } catch (err) {
    if (err && err.code === 'ENOENT') throw new PolicyError('FILE_NOT_FOUND', `Input file not found: ${resolved}`);
    throw new PolicyError('PATH_UNREADABLE', `Cannot inspect input path ${resolved}: ${err.message}`);
  }
  assertNotSystemPath(real, env);
  let stat;
  try {
    stat = fs.statSync(real);
  } catch (err) {
    throw new PolicyError('PATH_UNREADABLE', `Cannot inspect input path ${resolved}: ${err.message}`);
  }
  if (stat.isDirectory()) throw new PolicyError('PATH_IS_DIRECTORY', `Input path is a directory, not a file: ${resolved}`);
  if (!stat.isFile()) throw new PolicyError('INVALID_PATH', `Input path is not a regular file: ${resolved}`);
  return resolved;
}

/** Refuse silent overwrites; allow if overwrite === true. Directories are never valid targets. */
export function checkOverwrite(absPath, overwrite = false) {
  let stat = null;
  try {
    stat = fs.statSync(absPath);
  } catch (err) {
    if (err && err.code === 'ENOENT') return;
    throw new PolicyError('PATH_UNREADABLE', `Cannot inspect target path ${absPath}: ${err.message}`);
  }
  if (stat.isDirectory()) throw new PolicyError('PATH_IS_DIRECTORY', `Target is a directory, not a file: ${absPath}`);
  if (overwrite !== true) {
    throw new PolicyError('FILE_EXISTS', `Refusing to overwrite existing file: ${absPath}. Pass overwrite:true to replace it.`);
  }
}

function compactCommon(args) {
  const out = {};
  for (const key of [
    'workbook', 'sheet', 'range', 'dry_run', 'overwrite', 'source_range', 'chart_type', 'title', 'anchor_cell',
    'output_path', 'path', 'pdf_path', 'read_only', 'save', 'operation', 'index', 'count', 'merge', 'rows', 'columns',
    'target', 'sort_by', 'order', 'has_header', 'new_name', 'position', 'chart_name', 'chart_index', 'legend',
    'data_labels', 'x_axis_title', 'y_axis_title', 'width', 'height', 'start_page', 'max_pages', 'layout', 'borders',
    'row_height', 'vertical_alignment',
  ]) {
    if (args[key] !== undefined) out[key] = args[key];
  }
  return out;
}

/** Audit entries keep operational metadata, not bulk cell contents. */
export function summarizeArgs(toolName, args) {
  const base = compactCommon(args);
  if (toolName === 'wps_write_range' && Array.isArray(args.values)) {
    const rows = args.values.length;
    const cols = Array.isArray(args.values[0]) ? args.values[0].length : 0;
    let formulas = 0;
    for (const row of args.values) for (const cell of row) if (typeof cell === 'string' && cell.startsWith('=')) formulas++;
    const digest = crypto.createHash('sha256').update(JSON.stringify(args.values)).digest('hex').slice(0, 16);
    base.values = { rows, cols, formulas, sha256: digest };
  }
  if (toolName === 'wps_format_range') {
    for (const key of ['bold', 'number_format', 'bg_color', 'font_color', 'font_size', 'wrap_text', 'horizontal_alignment', 'vertical_alignment', 'column_width', 'row_height', 'borders']) {
      if (args[key] !== undefined) base[key] = args[key];
    }
  }
  if (toolName === 'wps_filter_range') {
    if (args.clear) base.clear = true;
    if (args.field !== undefined) base.field = args.field;
    if (args.criteria !== undefined) base.criteria = args.criteria;
  }
  if (toolName === 'wps_chart') {
    base.width = args.width;
    base.height = args.height;
  }
  return base;
}

export function createAuditLogger(dataDir) {
  const file = path.join(dataDir, 'audit.jsonl');
  let warned = false;
  return {
    file,
    log(entry) {
      try {
        ensureDirSync(dataDir);
        fs.appendFileSync(file, JSON.stringify({ ts: new Date().toISOString(), ...entry }) + '\n', 'utf8');
        warned = false;
      } catch (err) {
        if (!warned) {
          warned = true;
          console.error(`[deskcap] audit log write failed: ${err.message}`);
        }
      }
    },
  };
}
