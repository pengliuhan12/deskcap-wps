// Read-only probe of the upstream lc2panda/wps-skills MCP server, for comparison with DeskCap.
// It performs ONLY: initialize, tools/list, connection check, ping, and "get active workbook" (no mutations).
// Usage: node scripts/probe-upstream.mjs [path-to-wps-skills-repo]   (or set WPS_SKILLS_ROOT)
import fs from 'node:fs';
import path from 'node:path';
import { McpClient } from '../src/client.mjs';

function parseRoot() {
  const argv = process.argv.slice(2).filter((a) => !a.startsWith('--'));
  const fromFlag = process.argv.indexOf('--root');
  const root = (fromFlag !== -1 && process.argv[fromFlag + 1]) || argv[0] || process.env.WPS_SKILLS_ROOT || '';
  return root ? path.resolve(root) : '';
}

function textOf(result) {
  try {
    return (result?.content || []).map((c) => c.text || '').join('\n').slice(0, 1200);
  } catch {
    return '';
  }
}

const root = parseRoot();
if (!root) {
  console.error('Usage: node scripts/probe-upstream.mjs <path-to-wps-skills-repo>  (or set WPS_SKILLS_ROOT)');
  process.exit(2);
}
const entry = path.join(root, 'wps-office-mcp', 'dist', 'index.js');
if (!fs.existsSync(entry)) {
  console.error(`Upstream MCP entry not found: ${entry}`);
  console.error('Clone lc2panda/wps-skills, then run: cd wps-office-mcp && npm install && npm run build');
  process.exit(2);
}

const client = new McpClient({
  command: process.execPath,
  args: [entry],
  cwd: path.dirname(entry),
  env: { ...process.env },
  requestTimeoutMs: 30000,
});

const out = {
  root,
  entry,
  readOnlyProbe: true,
  note: 'Only initialize / tools/list / connection-check / ping / get-active-workbook are called. No document is modified.',
};
try {
  const init = await client.initialize();
  out.protocolVersion = init.protocolVersion;
  out.serverInfo = init.serverInfo;
  const list = await client.listTools();
  const tools = list.tools || [];
  const names = tools.map((t) => t.name);
  out.toolsCount = names.length;
  const countBy = (re) => names.filter((n) => re.test(n)).length;
  out.byCategory = {
    excel: countBy(/^wps_excel_/),
    word: countBy(/^wps_word_/),
    ppt: countBy(/^wps_ppt_/),
    common: countBy(/^wps_common_/),
    other: names.filter((n) => !/^wps_(excel|word|ppt|common)_/.test(n)).length,
  };
  out.sampleTools = names.slice(0, 12);
  out.indexingTools = names.filter((n) => /formula|diagnose|pivot|evaluate_formula/.test(n)).slice(0, 15);

  for (const name of ['wps_check_connection', 'wps_common_ping', 'wps_get_active_workbook']) {
    if (!names.includes(name)) {
      out[name] = '(tool not exposed)';
      continue;
    }
    try {
      const res = await client.callTool(name, {});
      out[name] = { isError: res.isError === true, text: textOf(res) };
    } catch (err) {
      out[name] = { rpcError: err.message };
    }
  }
  console.log(JSON.stringify(out, null, 2));
} catch (err) {
  console.error('UPSTREAM_PROBE_FAILED:', err.message);
  process.exitCode = 1;
} finally {
  try {
    await client.close();
  } catch {
    /* ignore */
  }
}
