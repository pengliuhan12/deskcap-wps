// Real end-to-end test for DeskCap 0.2: workbook lifecycle, structural editing, worksheet
// management, chart presentation/editing, PDF page layout and visual preview.
import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { McpClient, unwrapToolResult } from '../../src/client.mjs';

const isBlank = (v) => v === null || v === undefined || v === '';

test('E2E 0.2: sheets, structure, charts, layout PDF and visual review through MCP', { timeout: 360000 }, async (t) => {
  const workspace = fs.mkdtempSync(path.join(os.tmpdir(), 'deskcap-e2e02-ws-'));
  const dataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'deskcap-e2e02-data-'));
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
    assert.equal(init.serverInfo.version, '0.2.0');
    const tools = await client.listTools();
    assert.equal(tools.tools.length, 20);
    const toolNames = tools.tools.map((x) => x.name);
    for (const name of [
      'wps_open_workbook', 'wps_close_workbook', 'wps_insert_delete', 'wps_merge_cells', 'wps_freeze_panes',
      'wps_sort_range', 'wps_autofit', 'wps_manage_sheets', 'wps_list_charts', 'wps_edit_chart', 'wps_review_pdf',
    ]) assert.ok(toolNames.includes(name), `missing tool ${name}`);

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
    assert.equal(status0.workbook_count, 0);

    // ---------- 1. Data sheet, formatting, autofit ----------
    await call('wps_new_workbook', { sheet_name: '数据', dry_run: false });
    const table = [
      ['产品', '销量', '单价', '销售额'],
      ['云端套件', 128, 199, '=B2*C2'],
      ['桌面版', 210, 99, '=B3*C3'],
      ['移动版', 340, 49, '=B4*C4'],
      ['服务订阅', 51, 299, '=B5*C5'],
    ];
    await call('wps_write_range', { range: 'A1', values: table, dry_run: false });
    const fmtHead = await call('wps_format_range', {
      range: 'A1:D1', bold: true, bg_color: '0F766E', font_color: 'FFFFFF', font_size: 12,
      horizontal_alignment: 'center', wrap_text: true, row_height: 24, borders: { preset: 'bottom', style: 'double', color: '0F766E' }, dry_run: false,
    });
    assert.equal(fmtHead.applied, true);
    assert.equal(fmtHead.verified.bold, true);
    assert.equal(fmtHead.verified.font_size, 12);
    assert.ok(fmtHead.verified.borders.bottom !== 0, 'bottom border applied');
    assert.ok(fmtHead.verified.row_height >= 20, `row height ${fmtHead.verified.row_height}`);
    const fmtMoney = await call('wps_format_range', { range: 'D2:D5', number_format: '#,##0.00', dry_run: false });
    assert.equal(fmtMoney.verified.number_format, '#,##0.00');
    const autofit = await call('wps_autofit', { target: 'columns', dry_run: false });
    assert.equal(autofit.applied, true);
    assert.ok(autofit.column_widths.length >= 4);
    assert.ok(autofit.column_widths.slice(0, 4).every((w) => typeof w === 'number' && w > 0));
    const data0 = await call('wps_read_range', { range: 'A1:D5', include_formulas: true });
    assert.equal(data0.values[1][3], 25472);
    assert.equal(data0.values[4][3], 15249);
    assert.equal(String(data0.formulas[1][3]).toUpperCase(), '=B2*C2');

    const freeze1 = await call('wps_freeze_panes', { rows: 1, columns: 0, dry_run: false });
    assert.equal(freeze1.applied, true);
    assert.equal(freeze1.frozen, true);
    assert.equal(freeze1.split_row, 1);
    assert.equal(freeze1.split_column, 0);

    // ---------- 2. Chart creation, presentation, listing, editing, deletion ----------
    const chartArgs = {
      source_range: 'A1:B5', chart_type: 'column', title: '销量对比', legend: false, data_labels: true,
      x_axis_title: '产品', y_axis_title: '销量', anchor_cell: 'F2', width: 420, height: 260,
    };
    const chartPreview = await call('wps_chart', chartArgs);
    assert.equal(chartPreview.dryRun, true);
    assert.equal(chartPreview.applied, false);
    assert.equal((await call('wps_list_charts', {})).count, 0, 'preview must not create the chart');
    const chart1 = await call('wps_chart', { ...chartArgs, dry_run: false });
    assert.equal(chart1.applied, true);
    assert.equal(chart1.charts_on_sheet, 1);
    assert.equal(chart1.chart.chart_type, 'column');
    assert.equal(chart1.chart.title, '销量对比');
    assert.equal(chart1.chart.legend, false);
    assert.equal(chart1.chart.data_labels, true);
    assert.ok(chart1.chart.x_axis_title.includes('产品'));
    assert.ok(chart1.chart.y_axis_title.includes('销量'));
    assert.ok(Math.abs(chart1.chart.width - 420) <= 1, `width ${chart1.chart.width}`);
    assert.ok(Math.abs(chart1.chart.height - 260) <= 1, `height ${chart1.chart.height}`);

    let charts = await call('wps_list_charts', {});
    assert.equal(charts.count, 1);
    const originalChart = charts.charts[0];
    assert.equal(originalChart.index, 1);
    assert.equal(originalChart.chart_type, 'column');

    const editPreview = await call('wps_edit_chart', { chart_index: 1, title: '预览不应生效' });
    assert.equal(editPreview.dryRun, true);
    assert.equal(editPreview.applied, false);
    assert.equal((await call('wps_list_charts', {})).charts[0].title, '销量对比');

    const edited = await call('wps_edit_chart', {
      chart_index: 1, chart_type: 'bar', title: '销量排名', legend: true, data_labels: false,
      x_axis_title: '产品', y_axis_title: '销量', source_range: 'A1:B4', anchor_cell: 'F8', width: 460, height: 280, dry_run: false,
    });
    assert.equal(edited.applied, true);
    assert.equal(edited.chart.chart_type, 'bar');
    assert.equal(edited.chart.title, '销量排名');
    assert.equal(edited.chart.legend, true);
    assert.equal(edited.chart.data_labels, false);
    assert.equal(edited.chart.anchor_cell, 'F8');
    assert.ok(Math.abs(edited.chart.width - 460) <= 1, `width ${edited.chart.width}`);
    assert.ok(Math.abs(edited.chart.height - 280) <= 1, `height ${edited.chart.height}`);

    // A second temporary chart: delete it by name, proving chart selection + deletion.
    const tmp = await call('wps_chart', {
      source_range: 'A1:B5', chart_type: 'pie', title: '临时图表', legend: true, anchor_cell: 'H24', width: 300, height: 200, dry_run: false,
    });
    assert.equal(tmp.charts_on_sheet, 2);
    charts = await call('wps_list_charts', {});
    assert.equal(charts.count, 2);
    const tmpChart = charts.charts.find((c) => c.title === '临时图表');
    assert.ok(tmpChart, 'temporary chart visible in list');
    assert.equal(tmpChart.chart_type, 'pie');
    assert.equal(tmpChart.legend, true);
    const deleted = await call('wps_edit_chart', { chart_name: tmpChart.name, operation: 'delete', dry_run: false });
    assert.equal(deleted.applied, true);
    assert.equal(deleted.operation, 'delete');
    assert.equal(deleted.deleted_chart, tmpChart.name);
    assert.equal(deleted.charts_on_sheet, 1);
    charts = await call('wps_list_charts', {});
    assert.equal(charts.count, 1);
    assert.equal(charts.charts[0].name, originalChart.name);

    // ---------- 3. Worksheet management + sort/structure edits on helper sheets ----------
    const addDetail = await call('wps_manage_sheets', { operation: 'add', new_name: '明细', dry_run: false });
    assert.equal(addDetail.applied, true);
    assert.equal(addDetail.sheet, '明细');
    assert.equal(addDetail.position, 2);
    assert.deepEqual(addDetail.sheets, ['数据', '明细']);

    const detailRows = [['序号', '项目', '金额', '备注']];
    for (let i = 1; i <= 25; i++) {
      detailRows.push([i, `项目 ${i}`, Number((i * 125.5).toFixed(2)), `这是一条用于测试分页与视觉回看的中文说明，编号 ${i}。`]);
    }
    await call('wps_write_range', { range: 'A1', values: detailRows, sheet: '明细', dry_run: false });
    const fmtDetail = await call('wps_format_range', {
      range: 'A1:D1', bold: true, bg_color: '0F766E', font_color: 'FFFFFF', horizontal_alignment: 'center', wrap_text: true, dry_run: false, sheet: '明细',
    });
    assert.equal(fmtDetail.applied, true);
    await call('wps_format_range', { range: 'A2:A26', column_width: 8, horizontal_alignment: 'center', sheet: '明细', dry_run: false });
    await call('wps_format_range', { range: 'B2:B26', column_width: 14, sheet: '明细', dry_run: false });
    await call('wps_format_range', { range: 'C2:C26', column_width: 12, number_format: '#,##0.00', sheet: '明细', dry_run: false });
    await call('wps_format_range', { range: 'D2:D26', column_width: 40, wrap_text: true, sheet: '明细', dry_run: false });
    const detailRead = await call('wps_read_range', { range: 'A1:D26', sheet: '明细' });
    assert.equal(detailRead.row_count, 26);
    assert.equal(detailRead.column_count, 4);
    assert.equal(detailRead.values[25][0], 25);
    assert.equal(detailRead.values[1][1], '项目 1');

    const addSort = await call('wps_manage_sheets', { operation: 'add', new_name: '排序测试', dry_run: false });
    assert.equal(addSort.position, 3);
    assert.deepEqual(addSort.sheets, ['数据', '明细', '排序测试']);
    await call('wps_write_range', {
      range: 'A1', sheet: '排序测试', dry_run: false,
      values: [['名称', '数值'], ['B', 30], ['A', 10], ['C', 20]],
    });

    const sortPreview = await call('wps_sort_range', { range: 'A1:B4', sort_by: 2, order: 'desc', sheet: '排序测试' });
    assert.equal(sortPreview.dryRun, true);
    assert.equal(sortPreview.applied, false);
    let sortRead = await call('wps_read_range', { range: 'A1:B4', sheet: '排序测试' });
    assert.deepEqual(sortRead.values.slice(1).map((r) => r[0]), ['B', 'A', 'C'], 'preview must not sort');
    const sortedDesc = await call('wps_sort_range', { range: 'A1:B4', sort_by: 2, order: 'desc', sheet: '排序测试', dry_run: false });
    assert.equal(sortedDesc.applied, true);
    assert.equal(sortedDesc.first_sorted_key, 30);
    sortRead = await call('wps_read_range', { range: 'A1:B4', sheet: '排序测试' });
    assert.deepEqual(sortRead.values, [['名称', '数值'], ['B', 30], ['C', 20], ['A', 10]]);
    const sortedAsc = await call('wps_sort_range', { range: 'A1:B4', sort_by: 1, order: 'asc', sheet: '排序测试', dry_run: false });
    assert.equal(sortedAsc.applied, true);
    assert.equal(sortedAsc.first_sorted_key, 'A');
    sortRead = await call('wps_read_range', { range: 'A1:B4', sheet: '排序测试' });
    assert.deepEqual(sortRead.values, [['名称', '数值'], ['A', 10], ['B', 30], ['C', 20]]);

    // Insert / delete rows and columns, verifying cell contents shift as expected.
    const insRow = await call('wps_insert_delete', { operation: 'insert_rows', index: 2, count: 1, sheet: '排序测试', dry_run: false });
    assert.equal(insRow.applied, true);
    let structRead = await call('wps_read_range', { range: 'A1:B5', sheet: '排序测试' });
    assert.ok(isBlank(structRead.values[1][0]) && isBlank(structRead.values[1][1]), 'inserted row is blank');
    assert.deepEqual(structRead.values.slice(2).map((r) => r[0]), ['A', 'B', 'C']);
    await call('wps_write_range', { range: 'A2:B2', values: [['D', 40]], sheet: '排序测试', dry_run: false });
    const insCol = await call('wps_insert_delete', { operation: 'insert_columns', index: 2, count: 1, sheet: '排序测试', dry_run: false });
    assert.equal(insCol.applied, true);
    structRead = await call('wps_read_range', { range: 'A1:C5', sheet: '排序测试' });
    assert.deepEqual(structRead.values[0], ['名称', null, '数值'].map((v, i) => (isBlank(structRead.values[0][i]) ? v : structRead.values[0][i])));
    assert.equal(structRead.values[1][0], 'D');
    assert.ok(isBlank(structRead.values[1][1]), 'inserted column is blank');
    assert.equal(structRead.values[1][2], 40);
    assert.deepEqual(structRead.values.slice(2).map((r) => r[0]), ['A', 'B', 'C']);
    const delCol = await call('wps_insert_delete', { operation: 'delete_columns', index: 2, count: 1, sheet: '排序测试', dry_run: false });
    assert.equal(delCol.applied, true);
    const delRow = await call('wps_insert_delete', { operation: 'delete_rows', index: 2, count: 1, sheet: '排序测试', dry_run: false });
    assert.equal(delRow.applied, true);
    structRead = await call('wps_read_range', { range: 'A1:B4', sheet: '排序测试' });
    assert.deepEqual(structRead.values, [['名称', '数值'], ['A', 10], ['B', 30], ['C', 20]]);

    const merge = await call('wps_merge_cells', { range: 'D1:E2', merge: true, sheet: '排序测试', dry_run: false });
    assert.equal(merge.applied, true);
    assert.equal(merge.merged, true);
    const unmerge = await call('wps_merge_cells', { range: 'D1:E2', merge: false, sheet: '排序测试', dry_run: false });
    assert.equal(unmerge.merged, false);
    const freeze2 = await call('wps_freeze_panes', { rows: 1, columns: 1, sheet: '排序测试', dry_run: false });
    assert.equal(freeze2.applied, true);
    assert.equal(freeze2.frozen, true);
    assert.equal(freeze2.split_row, 1);
    assert.equal(freeze2.split_column, 1);

    // Duplicate / rename / move / hide / unhide / delete.
    const dup = await call('wps_manage_sheets', { operation: 'duplicate', sheet: '数据', new_name: '归档', dry_run: false });
    assert.equal(dup.applied, true);
    assert.equal(dup.new_sheet, '归档');
    assert.deepEqual(dup.sheets, ['数据', '归档', '明细', '排序测试']);
    const renamed = await call('wps_manage_sheets', { operation: 'rename', sheet: '归档', new_name: '归档旧', dry_run: false });
    assert.equal(renamed.applied, true);
    assert.equal(renamed.previous_name, '归档');
    assert.equal(renamed.sheet, '归档旧');
    const moved = await call('wps_manage_sheets', { operation: 'move', sheet: '归档旧', position: 4, dry_run: false });
    assert.equal(moved.applied, true);
    assert.equal(moved.from_position, 2);
    assert.equal(moved.to_position, 4);
    assert.deepEqual(moved.sheets, ['数据', '明细', '排序测试', '归档旧']);
    const hidden = await call('wps_manage_sheets', { operation: 'hide', sheet: '归档旧', dry_run: false });
    assert.equal(hidden.applied, true);
    assert.equal(hidden.visible, false);
    const unhidden = await call('wps_manage_sheets', { operation: 'unhide', sheet: '归档旧', dry_run: false });
    assert.equal(unhidden.applied, true);
    assert.equal(unhidden.visible, true);
    const deletedSheet = await call('wps_manage_sheets', { operation: 'delete', sheet: '归档旧', dry_run: false });
    assert.equal(deletedSheet.applied, true);
    assert.equal(deletedSheet.deleted_sheet, '归档旧');
    assert.deepEqual(deletedSheet.sheets, ['数据', '明细', '排序测试']);
    const statusMid = await call('wps_status', {});
    assert.deepEqual(statusMid.workbooks[0].sheets.map((s) => s.name), ['数据', '明细', '排序测试']);

    // ---------- 4. Save, PDF layout export, rendered page review ----------
    const xlsx = path.join(workspace, 'deskcap-02.xlsx');
    const saved = await call('wps_save_workbook', { path: xlsx, dry_run: false });
    assert.equal(saved.applied, true);
    assert.equal(fs.readFileSync(xlsx).subarray(0, 2).toString('latin1'), 'PK');
    assert.ok(fs.statSync(xlsx).size > 8000);

    const overviewPdf = path.join(workspace, 'overview.pdf');
    const overviewLayout = {
      paper_size: 'A4', orientation: 'landscape', margins: { top: 1.0, bottom: 1.0, left: 0.6, right: 0.6 },
      fit_to_width: 1, center_horizontally: true, print_title_rows: '1:1', print_area: 'A1:K18',
    };
    const pdfPreview = await call('wps_export_pdf', { output_path: overviewPdf, sheet: '数据', layout: overviewLayout });
    assert.equal(pdfPreview.dryRun, true);
    assert.equal(pdfPreview.applied, false);
    assert.deepEqual(pdfPreview.layout, overviewLayout);
    assert.equal(fs.existsSync(overviewPdf), false);
    const pdf1 = await call('wps_export_pdf', { output_path: overviewPdf, sheet: '数据', layout: overviewLayout, dry_run: false });
    assert.equal(pdf1.applied, true);
    assert.equal(pdf1.scope, 'sheet');
    assert.ok(pdf1.bytes > 3000, `overview.pdf bytes ${pdf1.bytes}`);
    assert.equal(fs.readFileSync(overviewPdf).subarray(0, 5).toString('latin1'), '%PDF-');
    assert.ok(pdf1.backup && fs.existsSync(pdf1.backup), 'layout export keeps a workbook backup');
    assert.deepEqual(pdf1.layout_applied_to, ['数据']);
    assert.equal(pdf1.page_setup.orientation, 2);
    assert.equal(pdf1.page_setup.fit_to_pages_wide, 1);
    assert.equal(pdf1.page_setup.center_horizontally, true);

    const detailPdf = path.join(workspace, 'detail.pdf');
    const detailLayout = {
      paper_size: 'A4', orientation: 'portrait', margins: { top: 1.0, bottom: 1.0, left: 0.6, right: 0.6 },
      fit_to_width: 1, center_horizontally: true, print_title_rows: '1:1', print_area: 'A1:D26', row_page_breaks: [11, 21],
    };
    const pdf2 = await call('wps_export_pdf', { output_path: detailPdf, sheet: '明细', layout: detailLayout, dry_run: false });
    assert.equal(pdf2.applied, true);
    assert.ok(pdf2.bytes > 3000, `detail.pdf bytes ${pdf2.bytes}`);
    assert.deepEqual(pdf2.layout_applied_to, ['明细']);
    assert.equal(pdf2.page_setup.orientation, 1);
    assert.equal(pdf2.page_setup.fit_to_pages_wide, 1);

    // wps_review_pdf raw result: text JSON + one PNG image block per rendered page.
    const raw1 = await client.callTool('wps_review_pdf', { pdf_path: overviewPdf, start_page: 1, max_pages: 2, width: 900 });
    assert.equal(raw1.isError, false);
    const review1 = raw1.structuredContent;
    assert.equal(path.resolve(review1.pdf_path).toLowerCase(), path.resolve(overviewPdf).toLowerCase());
    assert.ok(review1.page_count >= 1, `page_count ${review1.page_count}`);
    assert.equal(review1.start_page, 1);
    assert.equal(review1.returned_pages, Math.min(2, review1.page_count));
    assert.equal(review1.has_more, review1.returned_pages < review1.page_count);
    assert.equal(review1.next_start_page, review1.has_more ? review1.returned_pages + 1 : null);
    assert.equal(review1.pages[0].page, 1);
    assert.equal(review1.pages[0].width, 900);
    assert.ok(review1.pages[0].height > 500);
    assert.ok(review1.pages[0].bytes > 1000);
    assert.ok(path.resolve(review1.preview_dir).toLowerCase().startsWith(path.resolve(dataDir, 'previews').toLowerCase()));
    const imageBlocks1 = raw1.content.filter((b) => b.type === 'image');
    assert.equal(imageBlocks1.length, review1.returned_pages);
    assert.equal(raw1.content.filter((b) => b.type === 'text').length, 1);
    const png1 = Buffer.from(imageBlocks1[0].data, 'base64');
    assert.equal(png1[0], 0x89);
    assert.equal(png1.toString('ascii', 1, 4), 'PNG');
    assert.equal(fs.existsSync(review1.pages[0].path), true);
    assert.equal(fs.readFileSync(review1.pages[0].path).length, png1.length);
    assert.equal(imageBlocks1[0].mimeType, 'image/png');

    const raw2 = await client.callTool('wps_review_pdf', { pdf_path: detailPdf, start_page: 2, max_pages: 2, width: 700 });
    assert.equal(raw2.isError, false);
    const review2 = raw2.structuredContent;
    assert.ok(review2.page_count >= 2, `detail page_count ${review2.page_count}`);
    assert.equal(review2.start_page, 2);
    assert.equal(review2.pages[0].page, 2);
    assert.equal(review2.pages[0].width, 700);
    const expectedReturned = Math.min(2, review2.page_count - 1);
    assert.equal(review2.returned_pages, expectedReturned);
    assert.equal(review2.has_more, 1 + expectedReturned < review2.page_count);
    assert.equal(review2.next_start_page, review2.has_more ? review2.pages[review2.returned_pages - 1].page + 1 : null);
    const imageBlocks2 = raw2.content.filter((b) => b.type === 'image');
    assert.equal(imageBlocks2.length, expectedReturned);
    for (const block of imageBlocks2) {
      const buf = Buffer.from(block.data, 'base64');
      assert.equal(buf[0], 0x89);
      assert.equal(buf.toString('ascii', 1, 4), 'PNG');
    }

    // ---------- 5. Close, reopen, already-open, read-only guard ----------
    const closePreview = await call('wps_close_workbook', { save: false });
    assert.equal(closePreview.dryRun, true);
    assert.equal(closePreview.applied, false);
    assert.equal((await call('wps_status', {})).workbook_count, 1);
    const closed = await call('wps_close_workbook', { save: false, dry_run: false });
    assert.equal(closed.applied, true);
    assert.equal(closed.saved, false);
    assert.deepEqual(closed.remaining_workbooks, []);
    assert.equal((await call('wps_status', {})).workbook_count, 0);

    const openPreview = await call('wps_open_workbook', { path: xlsx });
    assert.equal(openPreview.dryRun, true);
    assert.equal(openPreview.applied, false);
    assert.equal((await call('wps_status', {})).workbook_count, 0, 'preview must not open the file');
    const opened = await call('wps_open_workbook', { path: xlsx, dry_run: false });
    assert.equal(opened.applied, true);
    assert.equal(opened.already_open, false);
    assert.equal(opened.workbook, 'deskcap-02.xlsx');
    assert.equal(opened.read_only, false);
    assert.deepEqual(opened.sheets, ['数据', '明细', '排序测试']);
    assert.equal(path.resolve(opened.path).toLowerCase(), path.resolve(xlsx).toLowerCase());
    const again = await call('wps_open_workbook', { path: xlsx, dry_run: false });
    assert.equal(again.already_open, true);
    assert.equal(again.applied, false);
    assert.equal((await call('wps_status', {})).workbook_count, 1);

    const reopenedData = await call('wps_read_range', { range: 'A1:D5', sheet: '数据', include_formulas: true });
    assert.equal(reopenedData.values[0][0], '产品');
    assert.equal(reopenedData.values[1][3], 25472);
    assert.equal(reopenedData.values[3][0], '移动版');
    assert.equal(String(reopenedData.formulas[5 - 1][3]).toUpperCase(), '=B5*C5');
    const reopenedCharts = await call('wps_list_charts', { sheet: '数据' });
    assert.equal(reopenedCharts.count, 1);
    assert.equal(reopenedCharts.charts[0].chart_type, 'bar');
    assert.equal(reopenedCharts.charts[0].title, '销量排名');
    assert.equal(reopenedCharts.charts[0].legend, true);
    assert.equal(reopenedCharts.charts[0].anchor_cell, 'F8');
    assert.ok(Math.abs(reopenedCharts.charts[0].width - 460) <= 1);
    assert.ok(Math.abs(reopenedCharts.charts[0].height - 280) <= 1);
    const reopenedDetail = await call('wps_read_range', { range: 'A1:D26', sheet: '明细' });
    assert.equal(reopenedDetail.values[25][0], 25);
    assert.ok(String(reopenedDetail.values[25][3]).includes('编号 25'));

    await call('wps_close_workbook', { save: false, dry_run: false });
    const readOnly = await call('wps_open_workbook', { path: xlsx, read_only: true, dry_run: false });
    assert.equal(readOnly.applied, true);
    assert.equal(readOnly.read_only, true);
    assert.equal(readOnly.already_open, false);
    const refusedSave = await client.callTool('wps_close_workbook', { save: true, dry_run: false });
    assert.equal(refusedSave.isError, true);
    assert.equal(refusedSave.structuredContent.error.code, 'READ_ONLY');
    const closedRo = await call('wps_close_workbook', { save: false, dry_run: false });
    assert.equal(closedRo.applied, true);
    assert.equal((await call('wps_status', {})).workbook_count, 0);

    // ---------- 6. Audit trail + preview artifacts ----------
    const backups = fs.readdirSync(path.join(dataDir, 'backups'));
    assert.ok(backups.length >= 20, `expected >= 20 backups, got ${backups.length}`);
    const audit = fs.readFileSync(path.join(dataDir, 'audit.jsonl'), 'utf8').trim().split(/\r?\n/).map((l) => JSON.parse(l));
    const succeededApplied = (tool) => audit.some((e) => e.tool === tool && e.ok === true && e.applied === true && e.dry_run === false);
    for (const tool of [
      'wps_autofit', 'wps_freeze_panes', 'wps_edit_chart', 'wps_sort_range', 'wps_insert_delete', 'wps_merge_cells',
      'wps_manage_sheets', 'wps_open_workbook', 'wps_close_workbook', 'wps_export_pdf',
    ]) assert.ok(succeededApplied(tool), `audit has applied entry for ${tool}`);
    assert.ok(audit.some((e) => e.tool === 'wps_review_pdf' && e.ok === true && e.page_count >= 1 && e.rendered_pages >= 1));
    const previewDirs = fs.readdirSync(path.join(dataDir, 'previews'));
    assert.ok(previewDirs.length >= 2, 'two visual reviews created preview directories');
    // Cell contents must not be written into the audit log.
    const auditText = fs.readFileSync(path.join(dataDir, 'audit.jsonl'), 'utf8');
    assert.equal(auditText.includes('云端套件'), false, 'cell values must not leak into audit.jsonl');
    assert.equal(auditText.includes('销量排名'), true, 'chart title metadata is recorded');
  } catch (err) {
    if (ran) console.error(`[e2e-02] workspace=${workspace} dataDir=${dataDir}`);
    throw err;
  } finally {
    await client.close();
    if (ran) {
      try { fs.rmSync(workspace, { recursive: true, force: true }); } catch { /* ignore */ }
      try { fs.rmSync(dataDir, { recursive: true, force: true }); } catch { /* ignore */ }
    }
  }
});
