// DeskCap MCP stdio server. Implements the MCP JSON-RPC methods DeskCap needs, with zero runtime dependencies.
import readline from 'node:readline';
import { WpsBridge, BridgeError } from './bridge.mjs';
import { reviewPdf } from './pdf.mjs';
import { VERSION, TOOL_MAP, listTools, ValidationError } from './tools.mjs';
import {
  getDataDir,
  ensureDirSync,
  PolicyError,
  resolveUserPath,
  resolveExistingPath,
  checkOverwrite,
  summarizeArgs,
  createAuditLogger,
} from './policy.mjs';

export const SUPPORTED_PROTOCOL_VERSIONS = ['2025-06-18', '2025-03-26', '2024-11-05'];

export const SERVER_INSTRUCTIONS = [
  'DeskCap is a safety-first gateway to WPS Spreadsheets (WPS Office) on this Windows desktop.',
  'Start with wps_status to see the connected session and open workbooks.',
  'Read tools (wps_status, wps_read_range, wps_list_charts) are side-effect free; wps_review_pdf only reads a PDF and writes preview PNGs into DeskCap\'s data directory.',
  'Every mutating tool defaults to dry_run:true: it returns a preview and changes nothing. Inspect the preview, then call the same tool again with dry_run:false only when the preview matches your intent.',
  'When dry_run:false succeeds, DeskCap first saves a backup copy of the workbook into its data directory (backups/) and appends an audit record (audit.jsonl).',
  'Use wps_open_workbook / wps_close_workbook to manage workbooks; closing discards unsaved changes unless save:true (which cannot save an unsaved or read-only workbook).',
  'For PDF reports, pass page setup in wps_export_pdf\'s layout object, then call wps_review_pdf and inspect the returned page images for clipped columns, overflow or broken pagination before calling the export finished.',
  'Keep ranges small: reads return at most 4,000 cells; writes are limited to 4,000 cells per call.',
  'Never loop on a failing call with the same arguments; read the error code and adjust.',
].join(' ');

export class RpcError extends Error {
  constructor(code, message, data) {
    super(message);
    this.name = 'RpcError';
    this.code = code;
    this.data = data;
  }
}

function toolError(code, message) {
  const payload = { error: { code, message } };
  return {
    isError: true,
    content: [{ type: 'text', text: JSON.stringify(payload) }],
    structuredContent: payload,
  };
}

function toolSuccess(result) {
  return {
    isError: false,
    content: [{ type: 'text', text: JSON.stringify(result, null, 2) }],
    structuredContent: result,
  };
}

export function createRuntime({ env = process.env, cwd = process.cwd(), timeoutMs = 90000 } = {}) {
  const dataDir = getDataDir(env);
  ensureDirSync(dataDir);
  const audit = createAuditLogger(dataDir);
  const bridgeEnv = { ...env, DESKCAP_DATA_DIR: dataDir };
  const bridge = new WpsBridge({ env: bridgeEnv, timeoutMs });

  async function executeTool(name, rawArgs = {}) {
    const tool = TOOL_MAP.get(name);
    if (!tool) throw new RpcError(-32602, `Unknown tool: ${name}`);
    let args;
    try {
      args = tool.validate(rawArgs === undefined ? {} : rawArgs);
    } catch (err) {
      if (err instanceof ValidationError) {
        audit.log({ tool: name, ok: false, stage: 'validate', error: { code: 'INVALID_ARGUMENTS', message: err.message } });
        throw new RpcError(-32602, `Invalid arguments for ${name}: ${err.message}`, { tool: name });
      }
      throw err;
    }

    // Resolve user paths and enforce overwrite/system-directory policy on the Node side before any COM work.
    try {
      if (name === 'wps_export_pdf') {
        args.output_path = resolveUserPath(args.output_path, { env, cwd, allowedExt: '.pdf' });
        checkOverwrite(args.output_path, args.overwrite);
      } else if (name === 'wps_save_workbook' && args.path !== undefined) {
        args.path = resolveUserPath(args.path, { env, cwd, allowedExt: '.xlsx' });
        checkOverwrite(args.path, args.overwrite);
      } else if (name === 'wps_open_workbook') {
        args.path = resolveExistingPath(args.path, { env, cwd, allowedExt: ['.xlsx', '.xlsm', '.xls', '.et'] });
      } else if (name === 'wps_review_pdf') {
        args.pdf_path = resolveExistingPath(args.pdf_path, { env, cwd, allowedExt: '.pdf' });
      }
    } catch (err) {
      if (err instanceof PolicyError) {
        audit.log({ tool: name, args: summarizeArgs(name, args), ok: false, stage: 'policy', error: { code: err.code, message: err.message } });
        return toolError(err.code, err.message);
      }
      throw err;
    }

    const started = Date.now();
    try {
      if (name === 'wps_review_pdf') {
        const { summary, images } = await reviewPdf({
          pdfPath: args.pdf_path,
          startPage: args.start_page,
          maxPages: args.max_pages,
          width: args.width,
          dataDir,
          env,
          timeoutMs,
        });
        audit.log({
          tool: name,
          args: summarizeArgs(name, args),
          ok: true,
          duration_ms: Date.now() - started,
          dry_run: null,
          applied: null,
          backup: null,
          page_count: summary.page_count,
          rendered_pages: summary.returned_pages,
        });
        return {
          isError: false,
          content: [
            { type: 'text', text: JSON.stringify(summary, null, 2) },
            ...images.map((img) => ({ type: 'image', data: img.data, mimeType: img.mimeType })),
          ],
          structuredContent: summary,
        };
      }
      const result = await bridge.request(tool.action, args);
      audit.log({
        tool: name,
        args: summarizeArgs(name, args),
        ok: true,
        duration_ms: Date.now() - started,
        dry_run: typeof result.dryRun === 'boolean' ? result.dryRun : null,
        applied: typeof result.applied === 'boolean' ? result.applied : null,
        backup: result.backup || null,
      });
      return toolSuccess(result);
    } catch (err) {
      const code = err && err.code ? err.code : 'WPS_ERROR';
      const message = err && err.message ? err.message : String(err);
      audit.log({
        tool: name,
        args: summarizeArgs(name, args),
        ok: false,
        stage: 'bridge',
        duration_ms: Date.now() - started,
        error: { code, message },
      });
      return toolError(code, message);
    }
  }

  return {
    dataDir,
    auditFile: audit.file,
    bridge,
    executeTool,
    async close() {
      await bridge.close();
    },
  };
}

export async function handleRpc(message, runtime) {
  if (Array.isArray(message)) throw new RpcError(-32600, 'JSON-RPC batch requests are not supported');
  if (!message || typeof message !== 'object' || message.jsonrpc !== '2.0' || typeof message.method !== 'string') {
    throw new RpcError(-32600, 'Invalid JSON-RPC 2.0 request');
  }
  const { method, params } = message;

  if (method === 'initialize') {
    const requested = params && typeof params === 'object' ? params.protocolVersion : undefined;
    const protocolVersion = SUPPORTED_PROTOCOL_VERSIONS.includes(requested) ? requested : SUPPORTED_PROTOCOL_VERSIONS[0];
    return {
      protocolVersion,
      capabilities: { tools: { listChanged: false } },
      serverInfo: { name: 'deskcap', title: 'DeskCap — WPS Spreadsheets Gateway', version: VERSION },
      instructions: SERVER_INSTRUCTIONS,
    };
  }
  if (method === 'ping') return {};
  if (method === 'tools/list') return { tools: listTools() };
  if (method === 'tools/call') {
    if (!params || typeof params !== 'object' || typeof params.name !== 'string') {
      throw new RpcError(-32602, 'tools/call requires params.name');
    }
    if (!TOOL_MAP.has(params.name)) throw new RpcError(-32602, `Unknown tool: ${params.name}`);
    const rawArgs = params.arguments === undefined ? {} : params.arguments;
    return runtime.executeTool(params.name, rawArgs);
  }
  throw new RpcError(-32601, `Method not found: ${method}`);
}

function writeLine(output, obj) {
  try {
    output.write(JSON.stringify(obj) + '\n');
  } catch {
    // peer went away
  }
}

/** Run the MCP stdio server until input closes, then drain in-flight calls and shut down the bridge. */
export async function runStdioServer({ env = process.env, cwd = process.cwd(), input = process.stdin, output = process.stdout, timeoutMs = 90000 } = {}) {
  const runtime = createRuntime({ env, cwd, timeoutMs });
  const rl = readline.createInterface({ input, crlfDelay: Infinity });
  const inflight = new Set();
  let closing = false;
  rl.on('line', (line) => {
    if (closing || line.trim() === '') return;
    let msg;
    try {
      msg = JSON.parse(line);
    } catch (err) {
      writeLine(output, { jsonrpc: '2.0', id: null, error: { code: -32700, message: `Parse error: ${err.message}` } });
      return;
    }
    const hasId = msg !== null && typeof msg === 'object' && !Array.isArray(msg) && Object.prototype.hasOwnProperty.call(msg, 'id');
    if (!hasId) return; // notifications (initialized, cancelled, ...) need no response
    const p = Promise.resolve()
      .then(() => handleRpc(msg, runtime))
      .then((result) => {
        writeLine(output, { jsonrpc: '2.0', id: msg.id, result });
      })
      .catch((err) => {
        if (err instanceof RpcError) {
          const error = { code: err.code, message: err.message };
          if (err.data !== undefined) error.data = err.data;
          writeLine(output, { jsonrpc: '2.0', id: msg.id, error });
        } else {
          writeLine(output, { jsonrpc: '2.0', id: msg.id, error: { code: -32603, message: err && err.message ? err.message : String(err) } });
        }
      });
    inflight.add(p);
    p.finally(() => inflight.delete(p));
  });

  await new Promise((resolve) => rl.once('close', resolve));
  closing = true;
  await Promise.allSettled([...inflight]);
  await runtime.close();
}
