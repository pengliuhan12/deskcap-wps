#!/usr/bin/env node
// DeskCap CLI. With no arguments it speaks MCP over stdio (for Claude Desktop, Codex, Cursor, Cline, DSH, ...).
import { runStdioServer, createRuntime, RpcError } from '../src/server.mjs';
import { VERSION, TOOL_MAP } from '../src/tools.mjs';

const USAGE = `DeskCap ${VERSION} — WPS Spreadsheets gateway for coding agents (MCP over stdio)

Usage:
  deskcap                       Speak MCP JSON-RPC over stdin/stdout (what MCP clients launch)
  deskcap serve                 Same as above
  deskcap doctor                Probe WPS through the bridge and print a JSON status report
  deskcap call <tool> [json]    Call one tool directly; json defaults to {}, use "-" to read stdin
  deskcap demo                  Run the full end-to-end demo on a hidden WPS instance
  deskcap --help | --version

Examples:
  deskcap call wps_status
  deskcap call wps_new_workbook '{"dry_run":false}'
  deskcap call wps_read_range '{"range":"A1:C4"}'

Environment:
  DESKCAP_FORCE_NEW=1           Always start a private hidden WPS instance (never attach to the user's open one)
  DESKCAP_DATA_DIR=<dir>        Where audit.jsonl and backups/ live (default: %LOCALAPPDATA%\\DeskCap)
  DESKCAP_WORKSPACE=<dir>       Base directory for relative output paths (default: current directory)
  DESKCAP_REQUIRE_OWNED=1       Refuse to attach to an existing WPS instance; force a private one

Tools (all mutating tools default to dry_run:true):
  wps_status, wps_read_range, wps_new_workbook, wps_write_range, wps_format_range,
  wps_filter_range, wps_chart, wps_save_workbook, wps_export_pdf
`;

function printUsage(stream = process.stdout) {
  stream.write(USAGE);
}

async function runSingle(name, args) {
  if (!TOOL_MAP.has(name)) {
    process.stderr.write(`Unknown tool: ${name}\nRun "deskcap --help" to list tools.\n`);
    return 2;
  }
  const runtime = createRuntime({ env: process.env, cwd: process.cwd() });
  try {
    const res = await runtime.executeTool(name, args);
    if (res.isError) {
      process.stderr.write(res.content[0].text + '\n');
      return 1;
    }
    process.stdout.write((res.structuredContent ? JSON.stringify(res.structuredContent, null, 2) : res.content[0].text) + '\n');
    return 0;
  } finally {
    await runtime.close();
  }
}

async function main() {
  const argv = process.argv.slice(2);
  const cmd = argv[0];

  if (cmd === undefined || cmd === 'serve' || cmd === '--stdio' || cmd === 'stdio') {
    await runStdioServer({ env: process.env, cwd: process.cwd() });
    return 0;
  }
  if (cmd === '--help' || cmd === '-h' || cmd === 'help') {
    printUsage();
    return 0;
  }
  if (cmd === '--version' || cmd === '-v' || cmd === 'version') {
    process.stdout.write(VERSION + '\n');
    return 0;
  }
  if (cmd === 'doctor') {
    return await runSingle('wps_status', {});
  }
  if (cmd === 'call') {
    const name = argv[1];
    if (!name) {
      process.stderr.write('Usage: deskcap call <tool> [json]\n');
      return 2;
    }
    let raw = argv[2];
    if (raw === '-') raw = await new Promise((resolve, reject) => {
      let buf = '';
      process.stdin.setEncoding('utf8');
      process.stdin.on('data', (c) => { buf += c; });
      process.stdin.on('end', () => resolve(buf));
      process.stdin.on('error', reject);
    });
    if (raw === undefined || raw.trim() === '') raw = '{}';
    let args;
    try {
      args = JSON.parse(raw);
    } catch (err) {
      process.stderr.write(`Invalid JSON arguments: ${err.message}\n`);
      return 2;
    }
    return await runSingle(name, args);
  }
  if (cmd === 'demo') {
    const mod = await import('../scripts/demo.mjs');
    return await mod.runDemo({ outDir: argv[1] || undefined });
  }

  process.stderr.write(`Unknown command: ${cmd}\n\n`);
  printUsage(process.stderr);
  return 2;
}

main()
  .then((code) => {
    process.exitCode = typeof code === 'number' ? code : 0;
  })
  .catch((err) => {
    if (err instanceof RpcError) process.stderr.write(`DeskCap error (${err.code}): ${err.message}\n`);
    else process.stderr.write(`DeskCap failed: ${err && err.stack ? err.stack : err}\n`);
    process.exitCode = 1;
  });
