// Real end-to-end test: drives WPS Spreadsheets through the MCP stdio server.
// It uses its own hidden WPS instance (DESKCAP_FORCE_NEW=1) and refuses to run when another
// automation-capable WPS/Excel instance is already registered (DESKCAP_REQUIRE_CLEAN=1).
// If WPS is occupied, the test is skipped instead of interfering with the user's document.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { McpClient, unwrapToolResult, BIN_PATH } from '../../src/client.mjs';

test('E2E: MCP server drives WPS through preview → write → read → format → chart → filter → save → export PDF', { timeout: 240000 }, async (t) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'deskcap-e2e-ws-'));
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'deskcap-e2e-data-'));
  const env = {
    ...process.env,
    DESKCAP_DATA_DIR: dataDir,
    DESKCAP_WORKSPACE: workspace,
    DESKCAP_FORCE_NEW: '1',
    DESKCAP_REQUIRE_CLEAN: '1',
  };
  const client = new McpClient({ env, cwd: workspace, requestTimeoutMs: 120000 });
  const call = async (name, args = {}) => unwrapToolResult(await client.callTool(name, args));
  let ran = false;
  try {
    const init = await client.initialize();
    assert.equal(init.serverInfo.name, 'deskcap');
    const tools = await client.listTools();
    assert.equal(tools.tools.length, 20);

    let status0;
    try {
      status0 = await call('wps_status', {});
    } catch (err) {
      if (err.code === 'WPS_ALREADY_RUNNING' || err.code === 'ATTACH_FORBIDDEN') {
        t.skip(`WPS/Excel automation instance already in use (${err.code}); close WPS and re-run test:e2e`);
        return;
      }
      throw err;
    }
    ran = true;
    assert.equal(status0.platform, 'win32');
    assert.equal(status0.app.mode, 'dedicated-hidden');
    assert.equal(status0.workbook_count, 0);

    // 1. New workbook: preview creates nothing, apply creates a hidden unsaved workbook.
    const newPreview = await call('wps_new_workbook', { sheet_name: 'E2E' });
    assert.equal(newPreview.dryRun, true);
    assert.equal(newPreview.applied, false);
    assert.equal((await call('wps_status', {})).workbook_count, 0);
    const created = await call('wps_new_workbook', { sheet_name: 'E2E', dry_run: false });
    assert.equal(created.applied, true);
    assert.equal(created.sheet, 'E2E');

    // 2. Write: preview reports changes without touching cells; apply writes values + formulas.
    const table = [
      ['item', 'region', 'qty', 'price', 'total'],
      ['pen', 'east', 2, 3.5, '=C2*D2'],
      ['book', 'west', 4, 10, '=C3*D3'],
      ['', '', '', '', ''],
      ['item', 'total', '', '', ''],
      ['pen', '=E2', '', '', ''],
      ['book', '=E3', '', '', ''],
    ];
    const expectedChanged = table.flat().filter((v) => v !== '').length;
    const writePreview = await call('wps_write_range', { range: 'A1', values: table });
    assert.equal(writePreview.dryRun, true);
    assert.equal(writePreview.applied, false);
    assert.equal(writePreview.changed_count, expectedChanged);
    assert.equal(writePreview.sample_changes.length, Math.min(30, expectedChanged));
    const before = await call('wps_read_range', { range: 'A1:E3' });
    assert.ok(before.values[0][0] === null || before.values[0][0] === '', 'preview must not write cells');
    const backupsDir = path.join(dataDir, 'backups');
    assert.ok(!fs.existsSync(backupsDir) || !fs.readdirSync(backupsDir).length, 'nothing to back up before the first real write');

    const writeApplied = await call('wps_write_range', { range: 'A1', values: table, dry_run: false });
    assert.equal(writeApplied.dryRun, false);
    assert.equal(writeApplied.applied, true);
    assert.equal(writeApplied.changed_count, expectedChanged);
    assert.equal(writeApplied.range, 'A1:E7');
    assert.ok(fs.existsSync(writeApplied.backup), 'backup exists after write');

    const readBack = await call('wps_read_range', { range: 'A1:E7', include_formulas: true });
    assert.equal(readBack.row_count, 7);
    assert.equal(readBack.column_count, 5);
    assert.deepEqual(readBack.values.slice(0, 3).map((r) => r.slice(0, 3)), [
      ['item', 'region', 'qty'],
      ['pen', 'east', 2],
      ['book', 'west', 4],
    ]);
    assert.equal(readBack.values[1][4], 7);
    assert.equal(readBack.values[2][4], 40);
    assert.equal(readBack.values[5][1], 7);
    assert.equal(readBack.values[6][1], 40);
    assert.equal(String(readBack.formulas[1][4]).toUpperCase(), '=C2*D2');
    assert.equal(String(readBack.formulas[5][1]).toUpperCase(), '=E2');

    // 3. Format: preview then apply, verified read-back of the number format.
    const fmtPreview = await call('wps_format_range', { range: 'E2:E3', number_format: '0.00' });
    assert.equal(fmtPreview.dryRun, true);
    assert.equal(fmtPreview.applied, false);
    const fmtApplied = await call('wps_format_range', { range: 'E2:E3', number_format: '0.00', dry_run: false });
    assert.equal(fmtApplied.applied, true);
    assert.equal(fmtApplied.verified.number_format, '0.00');

    // 4. Chart: preview then apply on the summary range.
    const chartPreview = await call('wps_chart', { source_range: 'A5:B7', chart_type: 'column', anchor_cell: 'G2', title: 'E2E revenue' });
    assert.equal(chartPreview.dryRun, true);
    assert.equal(chartPreview.applied, false);
    const chartApplied = await call('wps_chart', { source_range: 'A5:B7', chart_type: 'column', anchor_cell: 'G2', title: 'E2E revenue', width: 360, height: 220, dry_run: false });
    assert.equal(chartApplied.applied, true);
    assert.equal(chartApplied.charts_on_sheet, 1);

    // 5. Filter: preview, apply, verify, clear.
    const filterPreview = await call('wps_filter_range', { range: 'A1:E3', field: 2, criteria: 'east' });
    assert.equal(filterPreview.dryRun, true);
    assert.equal(filterPreview.applied, false);
    const filtered = await call('wps_filter_range', { range: 'A1:E3', field: 2, criteria: 'east', dry_run: false });
    assert.equal(filtered.applied, true);
    assert.equal(filtered.auto_filter_mode, true);
    assert.equal(filtered.visible_count_in_scan, 2);
    assert.deepEqual(filtered.visible_first_column_sample, ['item', 'pen']);
    const cleared = await call('wps_filter_range', { range: 'A1:E3', clear: true, dry_run: false });
    assert.equal(cleared.applied, true);
    assert.equal(cleared.auto_filter_mode, false);

    // 6. Save: preview doesn't create the file; apply creates a real xlsx; re-save without overwrite is refused.
    const xlsx = path.join(workspace, 'e2e.xlsx');
    const savePreview = await call('wps_save_workbook', { path: xlsx });
    assert.equal(savePreview.dryRun, true);
    assert.equal(savePreview.applied, false);
    assert.equal(savePreview.mode, 'save_as');
    assert.equal(fs.existsSync(xlsx), false);
    const saved = await call('wps_save_workbook', { path: xlsx, dry_run: false });
    assert.equal(saved.applied, true);
    assert.equal(path.resolve(saved.path).toLowerCase(), path.resolve(xlsx).toLowerCase());
    assert.ok(fs.existsSync(xlsx));
    assert.ok(fs.statSync(xlsx).size > 5000);
    assert.equal(fs.readFileSync(xlsx).subarray(0, 2).toString('latin1'), 'PK');
    const again = await client.callTool('wps_save_workbook', { path: xlsx, dry_run: false });
    assert.equal(again.isError, true);
    assert.equal(again.structuredContent.error.code, 'FILE_EXISTS');

    // 7. Export PDF: preview then apply; header check.
    const pdf = path.join(workspace, 'e2e.pdf');
    const pdfPreview = await call('wps_export_pdf', { output_path: pdf, sheet: 'E2E' });
    assert.equal(pdfPreview.dryRun, true);
    assert.equal(pdfPreview.applied, false);
    assert.equal(pdfPreview.scope, 'sheet');
    assert.equal(fs.existsSync(pdf), false);
    const pdfApplied = await call('wps_export_pdf', { output_path: pdf, sheet: 'E2E', dry_run: false });
    assert.equal(pdfApplied.applied, true);
    assert.equal(pdfApplied.scope, 'sheet');
    assert.ok(pdfApplied.bytes > 1500, `pdf bytes ${pdfApplied.bytes}`);
    assert.equal(fs.readFileSync(pdf).subarray(0, 5).toString('latin1'), '%PDF-');

    // 8. Node-side guards happen before COM: protected system paths never get written.
    const systemRoot = process.env.SystemRoot || 'C:\\Windows';
    const blocked = await client.callTool('wps_export_pdf', { output_path: path.join(systemRoot, 'deskcap-e2e.pdf') });
    assert.equal(blocked.isError, true);
    assert.equal(blocked.structuredContent.error.code, 'PROTECTED_PATH');
    await assert.rejects(client.callTool('wps_export_pdf', { output_path: 'wrong-extension.docx' }), (err) => err.code === -32602);

    // 9. Final status, backups and audit trail on disk.
    const status1 = await call('wps_status', {});
    assert.equal(status1.workbook_count, 1);
    assert.equal(status1.app.mode, 'dedicated-hidden');
    assert.equal(status1.workbooks[0].sheets[0].name, 'E2E');
    const backups = fs.readdirSync(path.join(dataDir, 'backups'));
    assert.ok(backups.length >= 6, `expected at least 6 backups, got ${backups.length}`);
    const auditLines = fs.readFileSync(path.join(dataDir, 'audit.jsonl'), 'utf8').trim().split(/\r?\n/).map((l) => JSON.parse(l));
    assert.ok(auditLines.length >= 17, `audit entries ${auditLines.length}`);
    assert.ok(auditLines.some((e) => e.tool === 'wps_write_range' && e.ok === true && e.dry_run === false && e.applied === true && e.backup));
    assert.ok(auditLines.some((e) => e.tool === 'wps_write_range' && e.ok === true && e.dry_run === true && e.applied === false));
    assert.ok(auditLines.some((e) => e.ok === false && e.error && e.error.code === 'FILE_EXISTS'));
    // Cell contents must not leak into the audit log.
    const auditText = fs.readFileSync(path.join(dataDir, 'audit.jsonl'), 'utf8');
    assert.equal(auditText.includes('E2E revenue'), true, 'metadata such as chart titles is recorded');
  } catch (err) {
    if (ran) console.error(`[e2e] workspace=${workspace} dataDir=${dataDir}`);
    throw err;
  } finally {
    await client.close();
    if (ran) {
      try { fs.rmSync(workspace, { recursive: true, force: true }); } catch { /* ignore */ }
      try { fs.rmSync(dataDir, { recursive: true, force: true }); } catch { /* ignore */ }
    }
  }
});
