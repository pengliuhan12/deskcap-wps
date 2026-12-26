import test from 'node:test';
import assert from 'node:assert/strict';
import {
  listTools,
  validateToolArgs,
  normalizeA1,
  normalizeHexColor,
  colNumber,
  LIMITS,
  ValidationError,
  VERSION,
} from '../../src/tools.mjs';

const MUTATING = [
  'wps_new_workbook',
  'wps_write_range',
  'wps_format_range',
  'wps_filter_range',
  'wps_chart',
  'wps_save_workbook',
  'wps_export_pdf',
  'wps_open_workbook',
  'wps_close_workbook',
  'wps_insert_delete',
  'wps_merge_cells',
  'wps_freeze_panes',
  'wps_sort_range',
  'wps_autofit',
  'wps_manage_sheets',
  'wps_edit_chart',
];

const READ_ONLY = ['wps_status', 'wps_read_range', 'wps_list_charts'];

function validArgs(name) {
  switch (name) {
    case 'wps_status': return {};
    case 'wps_read_range': return { range: 'A1:B2' };
    case 'wps_new_workbook': return {};
    case 'wps_write_range': return { range: 'A1', values: [['a', 1, true]] };
    case 'wps_format_range': return { range: 'A1:B2', bold: true };
    case 'wps_filter_range': return { range: 'A1:C5', field: 1, criteria: 'x' };
    case 'wps_chart': return { source_range: 'A1:B5', chart_type: 'column' };
    case 'wps_save_workbook': return { path: 'out.xlsx' };
    case 'wps_export_pdf': return { output_path: 'out.pdf' };
    case 'wps_open_workbook': return { path: 'in.xlsx' };
    case 'wps_close_workbook': return {};
    case 'wps_insert_delete': return { operation: 'insert_rows', index: 3 };
    case 'wps_merge_cells': return { range: 'A1:C1' };
    case 'wps_freeze_panes': return { rows: 1 };
    case 'wps_sort_range': return { range: 'A1:C5', sort_by: 2 };
    case 'wps_autofit': return {};
    case 'wps_manage_sheets': return { operation: 'add' };
    case 'wps_list_charts': return {};
    case 'wps_edit_chart': return { title: 'New title' };
    case 'wps_review_pdf': return { pdf_path: 'out.pdf' };
    default: throw new Error('unexpected ' + name);
  }
}

function throwsValidation(name, args, label) {
  assert.throws(() => validateToolArgs(name, args), ValidationError, label || `${name} ${JSON.stringify(args)}`);
}

test('tool catalog: 20 unique tools with strict input schemas', () => {
  const tools = listTools();
  assert.equal(tools.length, 20);
  assert.equal(VERSION, '0.2.0');
  assert.equal(new Set(tools.map((t) => t.name)).size, 20);
  for (const t of tools) {
    assert.equal(t.inputSchema.type, 'object');
    assert.equal(t.inputSchema.additionalProperties, false, `${t.name} must reject unknown args`);
    assert.equal(typeof t.description, 'string');
    assert.ok(t.description.length > 30);
    assert.equal(t.validate, undefined, 'internal validate must not leak into MCP listTools');
    assert.equal(t.action, undefined, 'internal action must not leak into MCP listTools');
    assert.ok(Array.isArray(t.inputSchema.required) || t.inputSchema.required === undefined);
  }
  const byName = Object.fromEntries(tools.map((t) => [t.name, t]));
  for (const name of READ_ONLY) assert.equal(byName[name].annotations.readOnlyHint, true, name);
  assert.equal(byName.wps_open_workbook.annotations.readOnlyHint, false);
  assert.equal(byName.wps_open_workbook.annotations.destructiveHint, false);
  assert.equal(byName.wps_review_pdf.annotations.readOnlyHint, false);
  for (const name of MUTATING) {
    assert.equal(byName[name].annotations.readOnlyHint, false, name);
    assert.ok(byName[name].inputSchema.properties.dry_run, `${name} must expose dry_run`);
    assert.equal(byName[name].inputSchema.properties.dry_run.default, true, `${name} dry_run default`);
  }
  assert.ok(Object.values(LIMITS).every((v) => Number.isInteger(v) && v > 0));
  for (const t of tools) assert.doesNotThrow(() => validateToolArgs(t.name, validArgs(t.name)), t.name);
});

test('every mutating tool defaults to dry_run:true', () => {
  for (const name of MUTATING) {
    const normalized = validateToolArgs(name, validArgs(name));
    assert.equal(normalized.dry_run, true, name);
  }
});

test('unknown tool returns null', () => {
  assert.equal(validateToolArgs('wps_nope', {}), null);
});

test('normalizeA1 canonicalization and rejection rules', () => {
  assert.equal(normalizeA1(' a1:c3 '), 'A1:C3');
  assert.equal(normalizeA1('$B$2'), 'B2');
  assert.equal(normalizeA1('XFD1048576'), 'XFD1048576');
  assert.equal(colNumber('XFD'), 16384);
  assert.equal(normalizeA1('E2', 'anchor_cell', { singleCell: true }), 'E2');
  for (const bad of ['A0', '1A', 'A', 'A1:B', 'A1:A0', 'A1\n', 'A1:B2:C3', '', 'A1048577', 'XFE1', 'A1:XFE2', 123, null, undefined]) {
    assert.throws(() => normalizeA1(bad), ValidationError, `should reject ${String(bad)}`);
  }
  assert.throws(() => normalizeA1('A1:B2', 'anchor_cell', { singleCell: true }), ValidationError);
});

test('normalizeHexColor', () => {
  assert.equal(normalizeHexColor('#0f766e', 'c'), '0F766E');
  assert.equal(normalizeHexColor('ffffff', 'c'), 'FFFFFF');
  for (const bad of ['#FFF', '#GGGGGG', 'red', '#0F766E00', 123, null]) {
    assert.throws(() => normalizeHexColor(bad, 'c'), ValidationError);
  }
});

test('wps_write_range validation: types, shapes, limits, formulas', () => {
  const ok = validateToolArgs('wps_write_range', {
    range: 'b2', values: [['text', 1.5, true, '=SUM(A1:A2)'], ['', -3, false, 0]], sheet: 'Data', workbook: 'Book.xlsx',
  });
  assert.deepEqual(ok, {
    range: 'B2',
    values: [['text', 1.5, true, '=SUM(A1:A2)'], ['', -3, false, 0]],
    dry_run: true,
    sheet: 'Data',
    workbook: 'Book.xlsx',
  });
  const badCases = [
    {}, { range: 'A1' }, { range: 'A1', values: [] }, { range: 'A1', values: [1, 2] }, { range: 'A1', values: [[]] },
    { range: 'A1', values: [[1], [1, 2]] }, { range: 'A1', values: [[null]] }, { range: 'A1', values: [[{}]] },
    { range: 'A1', values: [[NaN]] }, { range: 'A1', values: [[Infinity]] }, { range: 'A1', values: [[undefined]] },
    { range: 'A1', values: [[' ']], extra: 1 }, { range: 'A1', values: [['x']], dry_run: 'false' }, { range: 'A1', values: [['x']], sheet: '' },
    { range: 'A1', values: [['x'.repeat(LIMITS.maxCellTextLength + 1)]] },
    { range: 'A1', values: [['=' + 'A'.repeat(LIMITS.maxFormulaLength)]] },
    { range: 'A1', values: Array.from({ length: 401 }, () => ['x']) },
    { range: 'A1', values: [Array.from({ length: 101 }, () => 'x')] },
    { range: 'A1', values: Array.from({ length: 41 }, () => Array.from({ length: 100 }, () => 'x')) },
  ];
  for (const args of badCases) throwsValidation('wps_write_range', args, JSON.stringify(args).slice(0, 60));
  const atLimit = Array.from({ length: 40 }, () => Array.from({ length: 100 }, () => 1));
  assert.equal(validateToolArgs('wps_write_range', { range: 'A1', values: atLimit }).values.length, 40);
});

test('wps_read_range validation', () => {
  assert.deepEqual(validateToolArgs('wps_read_range', {}), { max_rows: 200, max_cols: 30, include_formulas: true });
  assert.deepEqual(validateToolArgs('wps_read_range', { range: 'a1:b2', max_rows: 400, max_cols: 60, include_formulas: false, sheet: 'S' }), {
    range: 'A1:B2', max_rows: 400, max_cols: 60, include_formulas: false, sheet: 'S',
  });
  for (const args of [
    { max_rows: 0 }, { max_rows: 401 }, { max_rows: 1.5 }, { max_rows: '10' },
    { max_cols: 0 }, { max_cols: 61 }, { include_formulas: 'yes' }, { range: 'A0' }, { foo: 1 },
  ]) throwsValidation('wps_read_range', args);
});

test('wps_new_workbook and wps_status validation', () => {
  assert.deepEqual(validateToolArgs('wps_new_workbook', {}), { dry_run: true });
  assert.deepEqual(validateToolArgs('wps_new_workbook', { sheet_name: '销售看板', dry_run: false }), { dry_run: false, sheet_name: '销售看板' });
  for (const sheet_name of ['', '   ', 'a/b', 'a:b', 'a*b', 'a?b', 'a[b', 'a]b', "'abc", "abc'", 'x'.repeat(32)]) {
    throwsValidation('wps_new_workbook', { sheet_name });
  }
  for (const args of [{ dry_run: 1 }, { extra: true }]) throwsValidation('wps_new_workbook', args);
  assert.deepEqual(validateToolArgs('wps_status', {}), {});
  throwsValidation('wps_status', { foo: 1 });
  throwsValidation('wps_status', []);
});

test('wps_format_range validation: alignment, row height, borders', () => {
  const full = validateToolArgs('wps_format_range', {
    range: 'a1:g1', bold: true, number_format: '#,##0.00', bg_color: '0f766e', font_color: '#ffffff', font_size: 12,
    wrap_text: false, horizontal_alignment: 'center', vertical_alignment: 'center', column_width: 18.5, row_height: 22,
    borders: { preset: 'bottom', style: 'double', color: '#0f766e' },
  });
  assert.deepEqual(full, {
    range: 'A1:G1', dry_run: true, bold: true, number_format: '#,##0.00', bg_color: '0F766E', font_color: 'FFFFFF', font_size: 12,
    wrap_text: false, horizontal_alignment: 'center', vertical_alignment: 'center', column_width: 18.5, row_height: 22,
    borders: { preset: 'bottom', style: 'double', color: '0F766E' },
  });
  const defaults = validateToolArgs('wps_format_range', { range: 'A1:B2', borders: { preset: 'all' } });
  assert.deepEqual(defaults.borders, { preset: 'all', style: 'thin', color: '000000' });
  assert.deepEqual(validateToolArgs('wps_format_range', { range: 'A1:B2', borders: { preset: 'none' } }).borders, { preset: 'none', style: 'thin', color: '000000' });
  for (const args of [
    { range: 'A1' }, { range: 'A1', horizontal_alignment: 'justify' }, { range: 'A1', vertical_alignment: 'middle' },
    { range: 'A1', number_format: '   ' }, { range: 'A1', bg_color: '#fff' }, { range: 'A1', font_color: 'red' },
    { range: 'A1', font_size: 5 }, { range: 'A1', font_size: 73 }, { range: 'A1', font_size: 10.5 },
    { range: 'A1', column_width: 0 }, { range: 'A1', column_width: 101 }, { range: 'A1', row_height: 0 }, { range: 'A1', row_height: 410 },
    { range: 'A1', bold: 'yes' }, { range: 'A1:G1', bold: true, bogus: 1 }, { range: 'A:A', bold: true },
    { range: 'A1', borders: { preset: 'inside' } }, { range: 'A1', borders: { preset: 'all', style: 'wavy' } },
    { range: 'A1', borders: { preset: 'none', style: 'thin' } }, { range: 'A1', borders: { preset: 'all', color: 'red' } },
    { range: 'A1', borders: { preset: 'all', extra: 1 } }, { range: 'A1', borders: 'all' }, { range: 'A1', borders: [] },
  ]) throwsValidation('wps_format_range', args);
});

test('wps_filter_range validation', () => {
  assert.deepEqual(validateToolArgs('wps_filter_range', { range: 'a1:g9', field: 2, criteria: '华东' }), { range: 'A1:G9', clear: false, dry_run: true, field: 2, criteria: '华东' });
  assert.deepEqual(validateToolArgs('wps_filter_range', { range: 'A1:G9', clear: true, dry_run: false }), { range: 'A1:G9', clear: true, dry_run: false });
  for (const args of [
    { range: 'A1:G9' }, { range: 'A1:G9', field: 1 }, { range: 'A1:G9', criteria: 'x' }, { range: 'A1:G9', field: 0, criteria: 'x' },
    { range: 'A1:G9', field: 101, criteria: 'x' }, { range: 'A1:G9', field: '1', criteria: 'x' }, { range: 'A1:G9', field: 1, criteria: '' },
    { range: 'A1:G9', field: 1, criteria: 'x', clear: true }, { range: 'A1:G9', criteria: 'x', clear: true },
    { range: 'A1:G9', clear: 'yes' }, { range: 'A1:G9', clear: false, field: 1, criteria: 'x', bogus: 1 },
  ]) throwsValidation('wps_filter_range', args);
});

test('wps_chart validation: presentation controls', () => {
  assert.deepEqual(validateToolArgs('wps_chart', { source_range: 'i1:j5', chart_type: 'column' }), {
    source_range: 'I1:J5', chart_type: 'column', anchor_cell: 'E2', width: 320, height: 220, dry_run: true,
  });
  const full = validateToolArgs('wps_chart', {
    source_range: 'A1:B4', chart_type: 'line', title: '趋势', legend: false, data_labels: true, x_axis_title: '月份', y_axis_title: '金额',
    anchor_cell: 'L2', width: 460, height: 280, dry_run: false, sheet: 'S',
  });
  assert.deepEqual(full, {
    source_range: 'A1:B4', chart_type: 'line', anchor_cell: 'L2', width: 460, height: 280, dry_run: false, sheet: 'S',
    title: '趋势', legend: false, data_labels: true, x_axis_title: '月份', y_axis_title: '金额',
  });
  const pie = validateToolArgs('wps_chart', { source_range: 'A1:B4', chart_type: 'pie', legend: true });
  assert.equal(pie.chart_type, 'pie');
  for (const args of [
    { source_range: 'A1:B4' },
    { source_range: 'A1:B4', chart_type: 'line', anchor_cell: 'L2:M3' }, { source_range: 'A1:B4', chart_type: 'line', anchor_cell: 'L2', width: 79 },
    { source_range: 'A1:B4', chart_type: 'line', width: 801 }, { source_range: 'A1:B4', chart_type: 'line', height: 59 },
    { source_range: 'A1:B4', chart_type: 'line', height: 601 }, { source_range: 'A1:B4', chart_type: 'line', width: 300.5 },
    { source_range: 'A1:B4', chart_type: 'line', title: '' }, { source_range: 'A1:B4', chart_type: 'line', title: '   ' },
    { source_range: 'A1:B4', chart_type: 'line', title: 'x'.repeat(121) }, { source_range: 'A1:B4', chart_type: 'line', legend: 'yes' },
    { source_range: 'A1:B4', chart_type: 'line', data_labels: 1 }, { source_range: 'A1:B4', chart_type: 'line', x_axis_title: '' },
    { source_range: 'A1:B4', chart_type: 'pie', x_axis_title: 'x' }, { source_range: 'A1:B4', chart_type: 'pie', y_axis_title: 'y' },
    { source_range: 'A1:B4', chart_type: 'line', bogus: 1 },
  ]) throwsValidation('wps_chart', args);
});

test('save and PDF export validation', () => {
  assert.deepEqual(validateToolArgs('wps_save_workbook', {}), { overwrite: false, dry_run: true });
  assert.deepEqual(validateToolArgs('wps_save_workbook', { path: 'x.XLSX', overwrite: true, dry_run: false }), { overwrite: true, dry_run: false, path: 'x.XLSX' });
  assert.deepEqual(validateToolArgs('wps_export_pdf', { output_path: 'a.PDF' }), { output_path: 'a.PDF', overwrite: false, dry_run: true });
  for (const args of [{ path: 'x.xls' }, { path: 'x.xlsm' }, { path: '' }, { path: 3 }, { overwrite: 'yes' }, { bogus: 1 }]) throwsValidation('wps_save_workbook', args);
  for (const args of [{}, { output_path: 'a.docx' }, { output_path: '' }, { output_path: 7 }, { output_path: 'a.pdf', overwrite: 1 }, { output_path: 'a.pdf', bogus: 1 }]) throwsValidation('wps_export_pdf', args);
});

test('wps_export_pdf layout validation and normalization', () => {
  const layout = {
    paper_size: 'A4', orientation: 'landscape', margins: { top: 1.2, bottom: 1.2, left: 0.8, right: 0.8, header: 0.3, footer: 0.3 },
    fit_to_width: 1, fit_to_height: 2, print_area: 'a1:j40', print_title_rows: ' 1 : 2 ', print_title_columns: 'a:b',
    center_horizontally: true, center_vertically: false, print_gridlines: false, print_headings: false, row_page_breaks: [22, 11, 22, 31],
  };
  const out = validateToolArgs('wps_export_pdf', { output_path: 'a.pdf', sheet: '销售', layout });
  assert.deepEqual(out, {
    output_path: 'a.pdf', overwrite: false, dry_run: true, sheet: '销售',
    layout: {
      paper_size: 'A4', orientation: 'landscape', margins: layout.margins, fit_to_width: 1, fit_to_height: 2,
      print_area: 'A1:J40', print_title_rows: '1:2', print_title_columns: 'A:B',
      center_horizontally: true, center_vertically: false, print_gridlines: false, print_headings: false, row_page_breaks: [11, 22, 31],
    },
  });
  assert.equal(validateToolArgs('wps_export_pdf', { output_path: 'a.pdf', sheet: 'S', layout: { row_page_breaks: [] } }).layout.row_page_breaks.length, 0);
  // General options work without sheet; sheet-only options do not.
  assert.deepEqual(validateToolArgs('wps_export_pdf', { output_path: 'a.pdf', layout: { zoom: 85, print_gridlines: true } }).layout, { zoom: 85, print_gridlines: true });
  for (const key of ['print_area', 'print_title_rows', 'print_title_columns', 'row_page_breaks']) {
    const val = key === 'print_area' ? 'A1:B2' : key === 'row_page_breaks' ? [5] : key === 'print_title_rows' ? '1:1' : 'A:A';
    throwsValidation('wps_export_pdf', { output_path: 'a.pdf', layout: { [key]: val } }, `${key} without sheet`);
  }
  for (const layout of [
    null, [], {}, { bogus: 1 },
    { paper_size: 'A2' }, { orientation: 'sideways' }, { margins: [] }, { margins: {} }, { margins: { top: -1 } }, { margins: { left: 11 } }, { margins: { top: '1' } }, { margins: { extra: 1 } },
    { zoom: 5 }, { zoom: 401 }, { zoom: 50.5 }, { zoom: 80, fit_to_width: 1 }, { zoom: 80, fit_to_height: 1 },
    { fit_to_width: 0 }, { fit_to_width: 21 }, { fit_to_height: 0 }, { fit_to_height: 21 },
    { print_area: 'A0:B2' }, { print_area: 'A1:B2:C3' }, { print_title_rows: '1' }, { print_title_rows: '2:1' }, { print_title_rows: '0:1' }, { print_title_rows: '1:1048577' }, { print_title_rows: 'A:A' },
    { print_title_columns: 'A' }, { print_title_columns: 'B:A' }, { print_title_columns: 'A1:A1' }, { print_title_columns: 'XFE:XFE' },
    { center_horizontally: 'yes' }, { center_vertically: 1 }, { print_gridlines: 0 }, { print_headings: null },
    { row_page_breaks: '1,2' }, { row_page_breaks: [1] }, { row_page_breaks: [0] }, { row_page_breaks: [1048577] }, { row_page_breaks: [2.5] }, { row_page_breaks: ['5'] },
    { row_page_breaks: Array.from({ length: 21 }, (_, i) => i + 2) },
  ]) throwsValidation('wps_export_pdf', { output_path: 'a.pdf', sheet: 'S', layout }, JSON.stringify(layout).slice(0, 80));
});

test('wps_open_workbook and wps_close_workbook validation', () => {
  assert.deepEqual(validateToolArgs('wps_open_workbook', { path: 'book.xlsx' }), { path: 'book.xlsx', read_only: false, dry_run: true });
  assert.deepEqual(validateToolArgs('wps_open_workbook', { path: 'C:\\data\\BOOK.ET', read_only: true, dry_run: false }), { path: 'C:\\data\\BOOK.ET', read_only: true, dry_run: false });
  for (const ext of ['xlsm', 'xls']) assert.equal(validateToolArgs('wps_open_workbook', { path: `a.${ext}` }).read_only, false);
  for (const args of [{}, { path: '' }, { path: 'a.docx' }, { path: 'a.pdf' }, { path: 3 }, { path: 'a.xlsx', read_only: 'yes' }, { path: 'a.xlsx', bogus: 1 }]) throwsValidation('wps_open_workbook', args);
  assert.deepEqual(validateToolArgs('wps_close_workbook', {}), { save: false, dry_run: true });
  assert.deepEqual(validateToolArgs('wps_close_workbook', { workbook: 'a.xlsx', save: true, dry_run: false }), { save: true, dry_run: false, workbook: 'a.xlsx' });
  for (const args of [{ save: 'yes' }, { workbook: '' }, { bogus: 1 }]) throwsValidation('wps_close_workbook', args);
});

test('wps_insert_delete validation', () => {
  assert.deepEqual(validateToolArgs('wps_insert_delete', { operation: 'insert_rows', index: 3 }), { operation: 'insert_rows', index: 3, count: 1, dry_run: true });
  assert.deepEqual(validateToolArgs('wps_insert_delete', { operation: 'delete_columns', index: 16384, count: 1, sheet: 'S', dry_run: false }), {
    operation: 'delete_columns', index: 16384, count: 1, dry_run: false, sheet: 'S',
  });
  assert.equal(validateToolArgs('wps_insert_delete', { operation: 'delete_rows', index: 1, count: 200 }).count, 200);
  for (const args of [
    {}, { operation: 'insert_rows' }, { operation: 'insert', index: 1 }, { operation: 'insert_rows', index: 0 }, { operation: 'insert_rows', index: '1' },
    { operation: 'insert_rows', index: 1048576, count: 2 }, { operation: 'insert_columns', index: 16384, count: 2 },
    { operation: 'delete_rows', index: 2, count: 0 }, { operation: 'delete_rows', index: 2, count: 201 }, { operation: 'delete_rows', index: 2, count: 1.5 },
    { operation: 'delete_rows', index: 2, bogus: 1 },
  ]) throwsValidation('wps_insert_delete', args);
});

test('wps_merge_cells validation', () => {
  assert.deepEqual(validateToolArgs('wps_merge_cells', { range: 'a1:c1' }), { range: 'A1:C1', merge: true, dry_run: true });
  assert.deepEqual(validateToolArgs('wps_merge_cells', { range: 'B2:B4', merge: false, sheet: 'S', dry_run: false }), { range: 'B2:B4', merge: false, dry_run: false, sheet: 'S' });
  for (const args of [{}, { range: 'A1' }, { range: 'A1:B1:C1' }, { range: 'A1:C1', merge: 'no' }, { range: 'A1:C1', bogus: 1 }]) throwsValidation('wps_merge_cells', args);
});

test('wps_freeze_panes validation', () => {
  assert.deepEqual(validateToolArgs('wps_freeze_panes', {}), { rows: 0, columns: 0, dry_run: true });
  assert.deepEqual(validateToolArgs('wps_freeze_panes', { rows: 1, columns: 2, dry_run: false, sheet: 'S' }), { rows: 1, columns: 2, dry_run: false, sheet: 'S' });
  for (const args of [{ rows: -1 }, { rows: 51 }, { columns: 51 }, { rows: 1.5 }, { rows: '1' }, { bogus: 1 }]) throwsValidation('wps_freeze_panes', args);
});

test('wps_sort_range validation', () => {
  assert.deepEqual(validateToolArgs('wps_sort_range', { range: 'a1:c5', sort_by: 2 }), { range: 'A1:C5', sort_by: 2, order: 'asc', has_header: true, dry_run: true });
  assert.deepEqual(validateToolArgs('wps_sort_range', { range: 'A1:C5', sort_by: 3, order: 'desc', has_header: false, dry_run: false, sheet: 'S' }), {
    range: 'A1:C5', sort_by: 3, order: 'desc', has_header: false, dry_run: false, sheet: 'S',
  });
  for (const args of [
    {}, { range: 'A1:C5' }, { range: 'A1', sort_by: 1 }, { range: 'A1:C5', sort_by: 4 }, { range: 'A1:C5', sort_by: 0 }, { range: 'A1:C5', sort_by: '2' },
    { range: 'A1:C5', sort_by: 1, order: 'up' }, { range: 'A1:C5', sort_by: 1, has_header: 'yes' }, { range: 'A1:C5', sort_by: 1, bogus: 1 },
    { range: 'C5:A1', sort_by: 1 },
  ]) throwsValidation('wps_sort_range', args);
});

test('wps_autofit validation', () => {
  assert.deepEqual(validateToolArgs('wps_autofit', {}), { target: 'columns', dry_run: true });
  assert.deepEqual(validateToolArgs('wps_autofit', { target: 'all', range: 'a1:j20', sheet: 'S', dry_run: false }), { target: 'all', dry_run: false, sheet: 'S', range: 'A1:J20' });
  assert.equal(validateToolArgs('wps_autofit', { target: 'rows' }).target, 'rows');
  for (const args of [{ target: 'cells' }, { target: 'columns', range: 'A:A' }, { range: '' }, { target: 1 }, { bogus: 1 }]) throwsValidation('wps_autofit', args);
});

test('wps_manage_sheets validation', () => {
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'add' }), { operation: 'add', dry_run: true });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'add', new_name: '汇总', dry_run: false }), { operation: 'add', dry_run: false, new_name: '汇总' });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'rename', sheet: 'S1', new_name: 'S2' }), { operation: 'rename', dry_run: true, sheet: 'S1', new_name: 'S2' });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'duplicate', sheet: 'S1' }), { operation: 'duplicate', dry_run: true, sheet: 'S1' });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'duplicate', sheet: 'S1', new_name: '副本' }), { operation: 'duplicate', dry_run: true, sheet: 'S1', new_name: '副本' });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'delete', sheet: 'S1', dry_run: false }), { operation: 'delete', dry_run: false, sheet: 'S1' });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'move', sheet: 'S1', position: 2 }), { operation: 'move', dry_run: true, sheet: 'S1', position: 2 });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'hide', sheet: 'S1' }), { operation: 'hide', dry_run: true, sheet: 'S1' });
  assert.deepEqual(validateToolArgs('wps_manage_sheets', { operation: 'unhide', sheet: 'S1' }), { operation: 'unhide', dry_run: true, sheet: 'S1' });
  for (const args of [
    {}, { operation: 'copy', sheet: 'S1' }, { operation: 'add', sheet: 'S1' }, { operation: 'add', position: 1 }, { operation: 'add', new_name: 'bad/name' },
    { operation: 'rename', sheet: 'S1' }, { operation: 'rename', new_name: 'S2' }, { operation: 'rename', sheet: 'S1', new_name: 'bad:name' },
    { operation: 'duplicate', sheet: 'S1', position: 2 }, { operation: 'duplicate', sheet: 'S1', new_name: '' }, { operation: 'duplicate' },
    { operation: 'delete', sheet: 'S1', new_name: 'X' }, { operation: 'delete', sheet: 'S1', position: 1 }, { operation: 'delete' },
    { operation: 'move', sheet: 'S1' }, { operation: 'move', position: 1 }, { operation: 'move', sheet: 'S1', position: 0 }, { operation: 'move', sheet: 'S1', position: 1001 }, { operation: 'move', sheet: 'S1', position: 2, new_name: 'X' },
    { operation: 'hide', new_name: 'X' }, { operation: 'hide', sheet: 'S1', new_name: 'X' }, { operation: 'unhide', sheet: 'S1', position: 1 }, { operation: 'hide', bogus: 1 },
  ]) throwsValidation('wps_manage_sheets', args);
});

test('wps_list_charts validation', () => {
  assert.deepEqual(validateToolArgs('wps_list_charts', {}), {});
  assert.deepEqual(validateToolArgs('wps_list_charts', { workbook: 'Book.xlsx', sheet: 'S' }), { workbook: 'Book.xlsx', sheet: 'S' });
  for (const args of [{ chart_name: 'Chart 1' }, { bogus: 1 }, { workbook: '' }]) throwsValidation('wps_list_charts', args);
});

test('wps_edit_chart validation', () => {
  assert.deepEqual(validateToolArgs('wps_edit_chart', { title: 'Title' }), { operation: 'update', dry_run: true, title: 'Title' });
  const full = validateToolArgs('wps_edit_chart', {
    workbook: 'B.xlsx', sheet: 'S', chart_name: 'Chart 1', title: '', legend: false, data_labels: true, chart_type: 'bar', source_range: 'a1:c9',
    x_axis_title: '', y_axis_title: '金额', anchor_cell: 'h3', width: 500, height: 300, dry_run: false,
  });
  assert.deepEqual(full, {
    operation: 'update', dry_run: false, workbook: 'B.xlsx', sheet: 'S', chart_name: 'Chart 1', title: '', legend: false, data_labels: true,
    chart_type: 'bar', source_range: 'A1:C9', x_axis_title: '', y_axis_title: '金额', anchor_cell: 'H3', width: 500, height: 300,
  });
  assert.deepEqual(validateToolArgs('wps_edit_chart', { chart_index: 1, legend: false }), { operation: 'update', dry_run: true, chart_index: 1, legend: false });
  assert.deepEqual(validateToolArgs('wps_edit_chart', { operation: 'delete' }), { operation: 'delete', dry_run: true });
  assert.deepEqual(validateToolArgs('wps_edit_chart', { operation: 'delete', chart_name: 'Chart 1', dry_run: false }), { operation: 'delete', dry_run: false, chart_name: 'Chart 1' });
  for (const args of [
    {}, { operation: 'replace' }, { operation: 'update', title: 'x', bogus: 1 }, { title: '   ' }, { title: 'x'.repeat(121) }, { x_axis_title: 'x'.repeat(121) },
    { chart_name: '' }, { chart_index: 0 }, { chart_index: 201 }, { chart_index: 1.5 }, { chart_name: 'Chart 1', chart_index: 1 },
    { legend: 'yes' }, { data_labels: 1 }, { chart_type: 'area' }, { source_range: 'A0' }, { anchor_cell: 'A1:B2' }, { width: 79 }, { width: 801 }, { height: 59 }, { height: 601 },
    { chart_type: 'pie', x_axis_title: 'x' }, { x_axis_title: 'x', chart_type: 'pie' },
    { operation: 'delete', title: 'x' }, { operation: 'delete', legend: true }, { operation: 'delete', chart_type: 'bar' }, { operation: 'delete', bogus: 1 },
  ]) throwsValidation('wps_edit_chart', args, JSON.stringify(args).slice(0, 80));
});

test('wps_review_pdf validation', () => {
  assert.deepEqual(validateToolArgs('wps_review_pdf', { pdf_path: 'out.pdf' }), { pdf_path: 'out.pdf', start_page: 1, max_pages: 4, width: 1200 });
  assert.deepEqual(validateToolArgs('wps_review_pdf', { pdf_path: 'a.PDF', start_page: 3, max_pages: 10, width: 2400 }), { pdf_path: 'a.PDF', start_page: 3, max_pages: 10, width: 2400 });
  for (const args of [
    {}, { pdf_path: 'a.docx' }, { pdf_path: '' }, { pdf_path: 1 }, { pdf_path: 'a.pdf', start_page: 0 }, { pdf_path: 'a.pdf', start_page: 10001 },
    { pdf_path: 'a.pdf', max_pages: 0 }, { pdf_path: 'a.pdf', max_pages: 11 }, { pdf_path: 'a.pdf', width: 399 }, { pdf_path: 'a.pdf', width: 2401 },
    { pdf_path: 'a.pdf', width: 1200.5 }, { pdf_path: 'a.pdf', bogus: 1 },
  ]) throwsValidation('wps_review_pdf', args);
});

test('non-object args are rejected', () => {
  for (const name of ['wps_status', 'wps_read_range', 'wps_new_workbook', 'wps_save_workbook', 'wps_manage_sheets', 'wps_edit_chart', 'wps_review_pdf']) {
    for (const args of [[], 'x', 5, null]) throwsValidation(name, args, `${name} ${JSON.stringify(args)}`);
  }
});
