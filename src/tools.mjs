// DeskCap tool catalog + strict argument validation. Zero runtime dependencies.

export const VERSION = '0.2.0';

export const LIMITS = {
  maxReadRows: 400,
  maxReadCols: 60,
  maxReadCells: 4000,
  maxWriteRows: 400,
  maxWriteCols: 100,
  maxWriteCells: 4000,
  maxCellTextLength: 32767,
  maxFormulaLength: 8192,
  maxChartTitle: 120,
  maxStructureCount: 200,
  maxPdfReviewPages: 10,
};

export class ValidationError extends Error {
  constructor(message) {
    super(message);
    this.name = 'ValidationError';
    this.code = 'INVALID_ARGUMENTS';
  }
}

const A1_RE = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6}))?$/;
const MAX_COL = 16384;
const MAX_ROW = 1048576;
const HEX_RE = /^#?([0-9a-fA-F]{6})$/;
const SHEET_BAD_RE = /[\\/?*[\]:]/;

export function colNumber(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function normalizeA1(value, label = 'range', { singleCell = false } = {}) {
  if (typeof value !== 'string') throw new ValidationError(`${label} must be an A1-notation string`);
  if (/[\r\n\0]/.test(value)) throw new ValidationError(`${label} must be a single-line A1 reference`);
  const m = A1_RE.exec(value.trim());
  if (!m) throw new ValidationError(`${label} must use A1 notation such as "A1" or "A1:C10"`);
  if (singleCell && m[3]) throw new ValidationError(`${label} must be a single cell such as "E2"`);
  const c1 = colNumber(m[1]);
  const r1 = Number(m[2]);
  if (c1 > MAX_COL || r1 > MAX_ROW) throw new ValidationError(`${label} is outside the worksheet bounds`);
  if (m[3]) {
    const c2 = colNumber(m[3]);
    const r2 = Number(m[4]);
    if (c2 > MAX_COL || r2 > MAX_ROW) throw new ValidationError(`${label} is outside the worksheet bounds`);
    if (c2 < c1 || r2 < r1) throw new ValidationError(`${label} must run from top-left to bottom-right`);
    return `${m[1].toUpperCase()}${r1}:${m[3].toUpperCase()}${r2}`;
  }
  return `${m[1].toUpperCase()}${r1}`;
}

export function normalizeHexColor(value, label) {
  if (typeof value !== 'string') throw new ValidationError(`${label} must be a hex color such as "#0F766E" or "0F766E"`);
  const m = HEX_RE.exec(value.trim());
  if (!m) throw new ValidationError(`${label} must be a 6-digit hex color such as "#0F766E"`);
  return m[1].toUpperCase();
}

function requireObject(args) {
  if (args === null || typeof args !== 'object' || Array.isArray(args)) {
    throw new ValidationError('arguments must be a JSON object');
  }
}

function allowOnly(args, allowed, toolName) {
  for (const key of Object.keys(args)) {
    if (!allowed.includes(key)) throw new ValidationError(`Unknown argument "${key}" for ${toolName}`);
  }
}

function str(args, key, { required = false, max = 255, min = 1, label = key, trim = false } = {}) {
  const v = args[key];
  if (v === undefined) {
    if (required) throw new ValidationError(`${key} is required`);
    return undefined;
  }
  if (typeof v !== 'string') throw new ValidationError(`${key} must be a string`);
  const out = trim ? v.trim() : v;
  if (out.length < min) throw new ValidationError(`${key} must not be empty`);
  if (out.length > max) throw new ValidationError(`${key} exceeds ${max} characters`);
  if (out.includes('\0')) throw new ValidationError(`${key} must not contain NUL bytes`);
  void label;
  return out;
}

function bool(args, key, defaultValue) {
  const v = args[key];
  if (v === undefined) return defaultValue;
  if (typeof v !== 'boolean') throw new ValidationError(`${key} must be a boolean`);
  return v;
}

function int(args, key, { defaultValue, min, max } = {}) {
  const v = args[key];
  if (v === undefined) return defaultValue;
  if (typeof v !== 'number' || !Number.isInteger(v)) throw new ValidationError(`${key} must be an integer`);
  if (v < min || v > max) throw new ValidationError(`${key} must be between ${min} and ${max}`);
  return v;
}

function num(args, key, { defaultValue, min, max } = {}) {
  const v = args[key];
  if (v === undefined) return defaultValue;
  if (typeof v !== 'number' || !Number.isFinite(v)) throw new ValidationError(`${key} must be a finite number`);
  if (v < min || v > max) throw new ValidationError(`${key} must be between ${min} and ${max}`);
  return v;
}

function workbookArg(args, out) {
  const v = str(args, 'workbook', { max: 255 });
  if (v !== undefined) out.workbook = v;
}
function sheetArg(args, out) {
  const v = str(args, 'sheet', { max: 255 });
  if (v !== undefined) out.sheet = v;
}

function validSheetName(args, key, { required = false } = {}) {
  const sn = str(args, key, { required, max: 31 });
  if (sn === undefined) return undefined;
  if (sn.trim().length === 0) throw new ValidationError(`${key} must not be blank`);
  if (SHEET_BAD_RE.test(sn)) throw new ValidationError(`${key} cannot contain \\ / ? * [ ] :`);
  if (sn.startsWith("'") || sn.endsWith("'")) throw new ValidationError(`${key} cannot start or end with an apostrophe`);
  return sn;
}

function flexText(args, key, { max = 120, allowEmpty = false } = {}) {
  const s = str(args, key, { max, min: 0 });
  if (s === undefined) return undefined;
  if (s.length === 0) {
    if (allowEmpty) return '';
    throw new ValidationError(`${key} must not be blank`);
  }
  if (s.trim().length === 0) throw new ValidationError(`${key} must not be blank`);
  return s;
}

const BORDER_PRESETS = ['all', 'outer', 'top', 'bottom', 'left', 'right', 'none'];
const BORDER_STYLES = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'];

function normalizeBorders(value) {
  if (value === null || typeof value !== 'object' || Array.isArray(value)) {
    throw new ValidationError('borders must be an object such as {"preset":"bottom","style":"double"}');
  }
  for (const key of Object.keys(value)) {
    if (!['preset', 'style', 'color'].includes(key)) throw new ValidationError(`Unknown borders option "${key}"`);
  }
  if (!BORDER_PRESETS.includes(value.preset)) {
    throw new ValidationError(`borders.preset must be one of: ${BORDER_PRESETS.join(', ')}`);
  }
  const style = value.style === undefined ? 'thin' : value.style;
  if (!BORDER_STYLES.includes(style)) throw new ValidationError(`borders.style must be one of: ${BORDER_STYLES.join(', ')}`);
  const color = value.color === undefined ? '000000' : normalizeHexColor(value.color, 'borders.color');
  if (value.preset === 'none' && value.style !== undefined) {
    throw new ValidationError('borders.style cannot be combined with preset "none"');
  }
  return { preset: value.preset, style, color };
}

const LAYOUT_KEYS = [
  'paper_size', 'orientation', 'margins', 'zoom', 'fit_to_width', 'fit_to_height',
  'print_area', 'print_title_rows', 'print_title_columns',
  'center_horizontally', 'center_vertically', 'print_gridlines', 'print_headings',
  'row_page_breaks',
];
const SHEET_ONLY_LAYOUT_KEYS = ['print_area', 'print_title_rows', 'print_title_columns', 'row_page_breaks'];
const MARGIN_KEYS = ['top', 'bottom', 'left', 'right', 'header', 'footer'];

function normalizePrintTitleRows(value) {
  if (typeof value !== 'string') throw new ValidationError('layout.print_title_rows must be a row range string such as "1:1" or "1:2"');
  const m = /^\s*([1-9]\d{0,6})\s*:\s*([1-9]\d{0,6})\s*$/.exec(value);
  if (!m) throw new ValidationError('layout.print_title_rows must look like "1:1" or "1:2"');
  const r1 = Number(m[1]);
  const r2 = Number(m[2]);
  if (r1 > MAX_ROW || r2 > MAX_ROW || r2 < r1) throw new ValidationError('layout.print_title_rows must be an ordered row range inside the worksheet (1..1048576)');
  return `${r1}:${r2}`;
}

function normalizePrintTitleColumns(value) {
  if (typeof value !== 'string') throw new ValidationError('layout.print_title_columns must be a column range string such as "A:A" or "A:B"');
  const m = /^\s*([A-Za-z]{1,3})\s*:\s*([A-Za-z]{1,3})\s*$/.exec(value);
  if (!m) throw new ValidationError('layout.print_title_columns must look like "A:A" or "A:B"');
  const c1 = colNumber(m[1]);
  const c2 = colNumber(m[2]);
  if (c1 > MAX_COL || c2 > MAX_COL || c2 < c1) throw new ValidationError('layout.print_title_columns must be an ordered column range inside the worksheet (A..XFD)');
  return `${m[1].toUpperCase()}:${m[2].toUpperCase()}`;
}

function validatePdfLayout(layout, hasSheet) {
  if (layout === undefined) return undefined;
  if (layout === null || typeof layout !== 'object' || Array.isArray(layout)) {
    throw new ValidationError('layout must be an object of PDF page-setup options');
  }
  for (const key of Object.keys(layout)) {
    if (!LAYOUT_KEYS.includes(key)) throw new ValidationError(`Unknown layout option "${key}"`);
  }
  const keys = Object.keys(layout);
  if (keys.length === 0) throw new ValidationError('layout must contain at least one page-setup option');
  if (!hasSheet) {
    for (const key of SHEET_ONLY_LAYOUT_KEYS) {
      if (layout[key] !== undefined) {
        throw new ValidationError(`layout.${key} requires sheet: sheet-specific print settings only work when exporting a single named worksheet`);
      }
    }
  }
  const out = {};
  if (layout.paper_size !== undefined) {
    if (!['A4', 'A3', 'A5', 'Letter', 'Legal'].includes(layout.paper_size)) throw new ValidationError('layout.paper_size must be one of: A4, A3, A5, Letter, Legal');
    out.paper_size = layout.paper_size;
  }
  if (layout.orientation !== undefined) {
    if (!['portrait', 'landscape'].includes(layout.orientation)) throw new ValidationError('layout.orientation must be "portrait" or "landscape"');
    out.orientation = layout.orientation;
  }
  if (layout.margins !== undefined) {
    const margins = layout.margins;
    if (margins === null || typeof margins !== 'object' || Array.isArray(margins)) throw new ValidationError('layout.margins must be an object of centimeter values');
    const clean = {};
    for (const key of Object.keys(margins)) {
      if (!MARGIN_KEYS.includes(key)) throw new ValidationError(`Unknown layout.margins option "${key}" (use top, bottom, left, right, header, footer)`);
      const v = margins[key];
      if (typeof v !== 'number' || !Number.isFinite(v) || v < 0 || v > 10) throw new ValidationError(`layout.margins.${key} must be a finite number of centimeters between 0 and 10`);
      clean[key] = v;
    }
    if (Object.keys(clean).length === 0) throw new ValidationError('layout.margins must contain at least one of: top, bottom, left, right, header, footer');
    out.margins = clean;
  }
  const hasZoom = layout.zoom !== undefined;
  const hasFitW = layout.fit_to_width !== undefined;
  const hasFitH = layout.fit_to_height !== undefined;
  if (hasZoom && (hasFitW || hasFitH)) throw new ValidationError('layout.zoom cannot be combined with layout.fit_to_width or layout.fit_to_height');
  if (hasZoom) out.zoom = int(layout, 'zoom', { min: 10, max: 400 });
  if (hasFitW) out.fit_to_width = int(layout, 'fit_to_width', { min: 1, max: 20 });
  if (hasFitH) out.fit_to_height = int(layout, 'fit_to_height', { min: 1, max: 20 });
  if (layout.print_area !== undefined) out.print_area = normalizeA1(layout.print_area, 'layout.print_area');
  if (layout.print_title_rows !== undefined) out.print_title_rows = normalizePrintTitleRows(layout.print_title_rows);
  if (layout.print_title_columns !== undefined) out.print_title_columns = normalizePrintTitleColumns(layout.print_title_columns);
  for (const key of ['center_horizontally', 'center_vertically', 'print_gridlines', 'print_headings']) {
    if (layout[key] !== undefined) {
      if (typeof layout[key] !== 'boolean') throw new ValidationError(`layout.${key} must be a boolean`);
      out[key] = layout[key];
    }
  }
  if (layout.row_page_breaks !== undefined) {
    if (!Array.isArray(layout.row_page_breaks)) throw new ValidationError('layout.row_page_breaks must be an array of row numbers (or [] to clear manual breaks)');
    if (layout.row_page_breaks.length > 20) throw new ValidationError('layout.row_page_breaks supports at most 20 rows per call');
    const rows = [];
    for (const row of layout.row_page_breaks) {
      if (typeof row !== 'number' || !Number.isInteger(row) || row < 2 || row > MAX_ROW) {
        throw new ValidationError('each layout.row_page_breaks entry must be an integer row number between 2 and 1048576 (a page starts at that row)');
      }
      rows.push(row);
    }
    out.row_page_breaks = [...new Set(rows)].sort((a, b) => a - b);
  }
  return out;
}

const DRY_RUN_SCHEMA = {
  type: 'boolean',
  default: true,
  description: 'Safety preview. Defaults to true: returns what would change and touches nothing. You must explicitly pass false to actually apply the operation.',
};
const WORKBOOK_SCHEMA = { type: 'string', maxLength: 255, description: 'Optional workbook file name or full path. Defaults to the active workbook.' };
const SHEET_SCHEMA = { type: 'string', maxLength: 255, description: 'Optional worksheet name. Defaults to the active sheet of the resolved workbook.' };

function validateValues(values) {
  if (!Array.isArray(values) || values.length === 0) throw new ValidationError('values must be a non-empty 2D array (array of rows)');
  if (values.length > LIMITS.maxWriteRows) throw new ValidationError(`values has too many rows (max ${LIMITS.maxWriteRows})`);
  const cols = Array.isArray(values[0]) ? values[0].length : -1;
  if (cols < 1) throw new ValidationError('each row of values must be a non-empty array');
  if (cols > LIMITS.maxWriteCols) throw new ValidationError(`values has too many columns (max ${LIMITS.maxWriteCols})`);
  if (values.length * cols > LIMITS.maxWriteCells) throw new ValidationError(`values exceeds ${LIMITS.maxWriteCells} cells per call`);
  const out = [];
  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    if (!Array.isArray(row)) throw new ValidationError(`values[${r}] must be an array`);
    if (row.length !== cols) throw new ValidationError('values must be rectangular: every row needs the same number of cells');
    const cleanRow = [];
    for (let c = 0; c < cols; c++) {
      const cell = row[c];
      const type = typeof cell;
      if (type === 'string') {
        if (cell.length > LIMITS.maxCellTextLength) throw new ValidationError(`values[${r}][${c}] exceeds Excel's ${LIMITS.maxCellTextLength} character cell limit`);
        if (cell.startsWith('=') && cell.length > LIMITS.maxFormulaLength) throw new ValidationError(`values[${r}][${c}] formula exceeds ${LIMITS.maxFormulaLength} characters`);
        cleanRow.push(cell);
      } else if (type === 'number') {
        if (!Number.isFinite(cell)) throw new ValidationError(`values[${r}][${c}] must be a finite number`);
        cleanRow.push(cell);
      } else if (type === 'boolean') {
        cleanRow.push(cell);
      } else {
        throw new ValidationError(`values[${r}][${c}] must be a string, finite number or boolean (formulas start with "=")`);
      }
    }
    out.push(cleanRow);
  }
  return out;
}

const TOOL_IMPLS = [
  {
    name: 'wps_status',
    title: 'WPS status',
    action: 'status',
    description: 'Inspect the WPS Spreadsheets session DeskCap talks to: connection mode (attached to your WPS or a dedicated hidden instance), open workbooks, sheets and used ranges. Read-only and safe to call first.',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    annotations: { title: 'WPS status', readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, [], 'wps_status');
      return {};
    },
  },
  {
    name: 'wps_read_range',
    title: 'Read a WPS range',
    action: 'read_range',
    description: 'Read cell values and formulas from a WPS Spreadsheets range (or the used range when range is omitted). Automatically truncates large ranges; at most 4,000 cells per call. Read-only.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        range: { type: 'string', description: 'Optional A1 range such as "A1:G9". Omit to read the worksheet used range.' },
        max_rows: { type: 'integer', minimum: 1, maximum: LIMITS.maxReadRows, default: 200, description: 'Row cap for this read (default 200).' },
        max_cols: { type: 'integer', minimum: 1, maximum: LIMITS.maxReadCols, default: 30, description: 'Column cap for this read (default 30).' },
        include_formulas: { type: 'boolean', default: true, description: 'Also return the Formula view of each cell (default true).' },
      },
      additionalProperties: false,
    },
    annotations: { title: 'Read WPS range', readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'range', 'max_rows', 'max_cols', 'include_formulas'], 'wps_read_range');
      const out = {
        max_rows: int(args, 'max_rows', { defaultValue: 200, min: 1, max: LIMITS.maxReadRows }),
        max_cols: int(args, 'max_cols', { defaultValue: 30, min: 1, max: LIMITS.maxReadCols }),
        include_formulas: bool(args, 'include_formulas', true),
      };
      workbookArg(args, out);
      sheetArg(args, out);
      if (args.range !== undefined) out.range = normalizeA1(args.range, 'range');
      return out;
    },
  },
  {
    name: 'wps_new_workbook',
    title: 'Create a blank WPS workbook',
    action: 'new_workbook',
    description: 'Create a new unsaved workbook in the WPS session and optionally name its first sheet. dry_run defaults to true and only previews; pass dry_run:false to create it. Nothing is written to disk until you call wps_save_workbook.',
    inputSchema: {
      type: 'object',
      properties: {
        dry_run: DRY_RUN_SCHEMA,
        sheet_name: { type: 'string', maxLength: 31, description: 'Optional name for the first worksheet (max 31 chars; cannot contain \\ / ? * [ ] :).' },
      },
      additionalProperties: false,
    },
    annotations: { title: 'New WPS workbook', readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['dry_run', 'sheet_name'], 'wps_new_workbook');
      const out = { dry_run: bool(args, 'dry_run', true) };
      const sn = str(args, 'sheet_name', { max: 31 });
      if (sn !== undefined) {
        if (sn.trim().length === 0) throw new ValidationError('sheet_name must not be blank');
        if (SHEET_BAD_RE.test(sn)) throw new ValidationError('sheet_name cannot contain \\ / ? * [ ] :');
        if (sn.startsWith("'") || sn.endsWith("'")) throw new ValidationError("sheet_name cannot start or end with an apostrophe");
        out.sheet_name = sn;
      }
      return out;
    },
  },
  {
    name: 'wps_write_range',
    title: 'Write values and formulas to a WPS range',
    action: 'write_range',
    description: 'Write a rectangular 2D array of values/formulas into a sheet, starting at the top-left cell of range. Strings beginning with "=" become formulas (e.g. "=SUM(A1:A5)"). dry_run defaults to true and returns a cell-level diff preview without changing anything; pass dry_run:false to apply, which first saves a backup copy of the workbook in DeskCap\'s backup directory.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        range: { type: 'string', description: 'Top-left anchor or matching A1 range, e.g. "A1" or "A1:G9".' },
        values: {
          type: 'array',
          description: '2D array of rows: string | finite number | boolean. Formula strings start with "=". Max 400 rows, 100 columns, 4,000 cells.',
          items: { type: 'array', items: {}, minItems: 1, maxItems: LIMITS.maxWriteCols },
          minItems: 1,
          maxItems: LIMITS.maxWriteRows,
        },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['range', 'values'],
      additionalProperties: false,
    },
    annotations: { title: 'Write WPS range', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'range', 'values', 'dry_run'], 'wps_write_range');
      const out = {
        range: normalizeA1(requiredValue(args, 'range'), 'range'),
        values: validateValues(args.values),
        dry_run: bool(args, 'dry_run', true),
      };
      workbookArg(args, out);
      sheetArg(args, out);
      return out;
    },
  },
  {
    name: 'wps_format_range',
    title: 'Format a WPS range',
    action: 'format_range',
    description: 'Apply presentation formatting to a range: bold, number format, background/font colors, font size, wrap text, horizontal/vertical alignment, column width, row height and cell borders. dry_run defaults to true (preview only); dry_run:false applies after saving a workbook backup. At least one formatting option is required.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        range: { type: 'string', description: 'A1 range to format, e.g. "A1:G1" or "A:A" is not supported; use "A1:A9".' },
        bold: { type: 'boolean' },
        number_format: { type: 'string', maxLength: 200, description: 'Excel/WPS number format code, e.g. "0.00" or "#,##0.00".' },
        bg_color: { type: 'string', description: 'Cell fill color, 6-digit hex such as "#0F766E".' },
        font_color: { type: 'string', description: 'Font color, 6-digit hex such as "#FFFFFF".' },
        font_size: { type: 'integer', minimum: 6, maximum: 72 },
        wrap_text: { type: 'boolean' },
        horizontal_alignment: { type: 'string', enum: ['left', 'center', 'right'] },
        vertical_alignment: { type: 'string', enum: ['top', 'center', 'bottom'] },
        column_width: { type: 'number', minimum: 1, maximum: 100, description: 'Width applied to every column the range spans.' },
        row_height: { type: 'number', minimum: 1, maximum: 409, description: 'Height in points applied to every row the range spans.' },
        borders: {
          type: 'object',
          description: 'Border preset for the range, e.g. {"preset":"bottom","style":"double"} for a report header underline or {"preset":"all","style":"thin","color":"#D1D5DB"}. preset "none" clears borders.',
          properties: {
            preset: { type: 'string', enum: BORDER_PRESETS },
            style: { type: 'string', enum: BORDER_STYLES, default: 'thin' },
            color: { type: 'string', description: 'Border color as 6-digit hex, default "#000000".' },
          },
          required: ['preset'],
          additionalProperties: false,
        },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['range'],
      additionalProperties: false,
    },
    annotations: { title: 'Format WPS range', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'range', 'bold', 'number_format', 'bg_color', 'font_color', 'font_size', 'wrap_text', 'horizontal_alignment', 'vertical_alignment', 'column_width', 'row_height', 'borders', 'dry_run'], 'wps_format_range');
      const out = { range: normalizeA1(requiredValue(args, 'range'), 'range'), dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      sheetArg(args, out);
      let any = false;
      if (args.bold !== undefined) { out.bold = bool(args, 'bold'); any = true; }
      if (args.number_format !== undefined) {
        const nf = str(args, 'number_format', { max: 200 });
        if (nf.trim().length === 0) throw new ValidationError('number_format must not be blank');
        out.number_format = nf; any = true;
      }
      if (args.bg_color !== undefined) { out.bg_color = normalizeHexColor(args.bg_color, 'bg_color'); any = true; }
      if (args.font_color !== undefined) { out.font_color = normalizeHexColor(args.font_color, 'font_color'); any = true; }
      if (args.font_size !== undefined) { out.font_size = int(args, 'font_size', { min: 6, max: 72 }); any = true; }
      if (args.wrap_text !== undefined) { out.wrap_text = bool(args, 'wrap_text'); any = true; }
      if (args.horizontal_alignment !== undefined) {
        if (!['left', 'center', 'right'].includes(args.horizontal_alignment)) throw new ValidationError('horizontal_alignment must be "left", "center" or "right"');
        out.horizontal_alignment = args.horizontal_alignment; any = true;
      }
      if (args.vertical_alignment !== undefined) {
        if (!['top', 'center', 'bottom'].includes(args.vertical_alignment)) throw new ValidationError('vertical_alignment must be "top", "center" or "bottom"');
        out.vertical_alignment = args.vertical_alignment; any = true;
      }
      if (args.column_width !== undefined) { out.column_width = num(args, 'column_width', { min: 1, max: 100 }); any = true; }
      if (args.row_height !== undefined) { out.row_height = num(args, 'row_height', { min: 1, max: 409 }); any = true; }
      if (args.borders !== undefined) { out.borders = normalizeBorders(args.borders); any = true; }
      if (!any) throw new ValidationError('No formatting option supplied: provide at least one of bold, number_format, bg_color, font_color, font_size, wrap_text, horizontal_alignment, vertical_alignment, column_width, row_height, borders');
      return out;
    },
  },
  {
    name: 'wps_filter_range',
    title: 'Filter a WPS range',
    action: 'filter_range',
    description: 'Turn AutoFilter on for a range using the first row as the header row and a 1-based field offset plus criteria (for example field:2, criteria:"市场部" or criteria:">1000"). Or pass clear:true to remove the sheet AutoFilter. dry_run defaults to true; applying first saves a backup.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        range: { type: 'string', description: 'A1 range including the header row, e.g. "A1:G9".' },
        field: { type: 'integer', minimum: 1, maximum: 100, description: '1-based column offset within range (1 = first column of the range).' },
        criteria: { type: 'string', maxLength: 200, description: 'AutoFilter criteria string, e.g. "市场部" or ">1000" or "<>已取消".' },
        clear: { type: 'boolean', default: false, description: 'Set true to turn off the worksheet AutoFilter. Cannot be combined with field/criteria.' },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['range'],
      additionalProperties: false,
    },
    annotations: { title: 'Filter WPS range', readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'range', 'field', 'criteria', 'clear', 'dry_run'], 'wps_filter_range');
      const out = { range: normalizeA1(requiredValue(args, 'range'), 'range'), clear: bool(args, 'clear', false), dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      sheetArg(args, out);
      if (out.clear) {
        if (args.field !== undefined || args.criteria !== undefined) throw new ValidationError('clear:true cannot be combined with field or criteria');
      } else {
        if (args.field === undefined) throw new ValidationError('field is required unless clear:true');
        if (args.criteria === undefined) throw new ValidationError('criteria is required unless clear:true');
        out.field = int(args, 'field', { min: 1, max: 100 });
        const c = str(args, 'criteria', { max: 200 });
        if (c.trim().length === 0) throw new ValidationError('criteria must not be blank');
        out.criteria = c;
      }
      return out;
    },
  },
  {
    name: 'wps_chart',
    title: 'Create a chart in WPS',
    action: 'chart',
    description: 'Create a column, bar, line or pie chart from a source range and place it on the same worksheet. Optional presentation controls: title, legend, data labels, axis titles (not for pie). dry_run defaults to true (validates & previews); dry_run:false saves a backup first, then adds the chart as a floating ChartObject anchored near anchor_cell. Use wps_list_charts to inspect existing charts and wps_edit_chart to change or delete one.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        source_range: { type: 'string', description: 'A1 range with labels and values, e.g. "I1:J4".' },
        chart_type: { type: 'string', enum: ['column', 'bar', 'line', 'pie'] },
        title: { type: 'string', maxLength: 120 },
        legend: { type: 'boolean', description: 'Show or hide the chart legend.' },
        data_labels: { type: 'boolean', description: 'Show or hide data labels on every series.' },
        x_axis_title: { type: 'string', maxLength: 120, description: 'Category axis title (column/bar/line only).' },
        y_axis_title: { type: 'string', maxLength: 120, description: 'Value axis title (column/bar/line only).' },
        anchor_cell: { type: 'string', default: 'E2', description: 'Single cell near which the chart is placed (default "E2").' },
        width: { type: 'integer', minimum: 80, maximum: 800, default: 320 },
        height: { type: 'integer', minimum: 60, maximum: 600, default: 220 },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['source_range', 'chart_type'],
      additionalProperties: false,
    },
    annotations: { title: 'Create WPS chart', readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'source_range', 'chart_type', 'title', 'legend', 'data_labels', 'x_axis_title', 'y_axis_title', 'anchor_cell', 'width', 'height', 'dry_run'], 'wps_chart');
      if (!['column', 'bar', 'line', 'pie'].includes(args.chart_type)) throw new ValidationError('chart_type must be "column", "bar", "line" or "pie"');
      const out = {
        source_range: normalizeA1(requiredValue(args, 'source_range'), 'source_range'),
        chart_type: args.chart_type,
        anchor_cell: args.anchor_cell === undefined ? 'E2' : normalizeA1(args.anchor_cell, 'anchor_cell', { singleCell: true }),
        width: int(args, 'width', { defaultValue: 320, min: 80, max: 800 }),
        height: int(args, 'height', { defaultValue: 220, min: 60, max: 600 }),
        dry_run: bool(args, 'dry_run', true),
      };
      workbookArg(args, out);
      sheetArg(args, out);
      if (args.title !== undefined) out.title = flexText(args, 'title', { max: LIMITS.maxChartTitle });
      if (args.legend !== undefined) out.legend = bool(args, 'legend');
      if (args.data_labels !== undefined) out.data_labels = bool(args, 'data_labels');
      if (args.x_axis_title !== undefined) out.x_axis_title = flexText(args, 'x_axis_title', { max: LIMITS.maxChartTitle });
      if (args.y_axis_title !== undefined) out.y_axis_title = flexText(args, 'y_axis_title', { max: LIMITS.maxChartTitle });
      if (args.chart_type === 'pie' && (out.x_axis_title !== undefined || out.y_axis_title !== undefined)) {
        throw new ValidationError('x_axis_title and y_axis_title are not supported for pie charts');
      }
      return out;
    },
  },
  {
    name: 'wps_save_workbook',
    title: 'Save a WPS workbook',
    action: 'save_workbook',
    description: 'Save the resolved workbook. With path, performs Save As to an .xlsx file (a workbook backup is written first; refuses to overwrite an existing path unless overwrite:true). Without path, saves the existing file in place; unsaved workbooks require path. dry_run defaults to true; nothing is saved until dry_run:false.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        path: { type: 'string', maxLength: 1000, description: 'Optional .xlsx destination. Relative paths resolve from DESKCAP_WORKSPACE or the server working directory.' },
        overwrite: { type: 'boolean', default: false },
        dry_run: DRY_RUN_SCHEMA,
      },
      additionalProperties: false,
    },
    annotations: { title: 'Save WPS workbook', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'path', 'overwrite', 'dry_run'], 'wps_save_workbook');
      const out = { overwrite: bool(args, 'overwrite', false), dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      const p = str(args, 'path', { max: 1000 });
      if (p !== undefined) {
        if (!/\.xlsx$/i.test(p)) throw new ValidationError('path must end with .xlsx (DeskCap save-as only writes .xlsx files)');
        out.path = p;
      }
      return out;
    },
  },
  {
    name: 'wps_export_pdf',
    title: 'Export WPS workbook or sheet to PDF',
    action: 'export_pdf',
    description: 'Export the active workbook (all sheets) or one named sheet to PDF, with optional page-setup control via layout: paper size, orientation, margins (cm), zoom or fit-to-page, print area, repeating title rows/columns, centering, gridlines/headings and manual row page breaks. Sheet-specific settings (print_area, print_title_rows, print_title_columns, row_page_breaks) require sheet. dry_run defaults to true and previews; dry_run:false writes the PDF, saving a workbook backup when layout changes are applied. Refuses to overwrite unless overwrite:true. Output paths inside Windows or Program Files directories are rejected. Follow with wps_review_pdf to visually inspect the rendered pages.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        output_path: { type: 'string', maxLength: 1000, description: '.pdf destination. Relative paths resolve from DESKCAP_WORKSPACE or the server working directory.' },
        layout: {
          type: 'object',
          description: 'Optional page setup applied before export. With sheet, applies to that worksheet; without sheet, general options apply to every worksheet in the workbook.',
          properties: {
            paper_size: { type: 'string', enum: ['A4', 'A3', 'A5', 'Letter', 'Legal'] },
            orientation: { type: 'string', enum: ['portrait', 'landscape'] },
            margins: {
              type: 'object',
              description: 'Margins in centimeters (0..10): top, bottom, left, right, header, footer.',
              properties: {
                top: { type: 'number', minimum: 0, maximum: 10 },
                bottom: { type: 'number', minimum: 0, maximum: 10 },
                left: { type: 'number', minimum: 0, maximum: 10 },
                right: { type: 'number', minimum: 0, maximum: 10 },
                header: { type: 'number', minimum: 0, maximum: 10 },
                footer: { type: 'number', minimum: 0, maximum: 10 },
              },
              additionalProperties: false,
            },
            zoom: { type: 'integer', minimum: 10, maximum: 400, description: 'Scale percentage; cannot be combined with fit_to_width/fit_to_height.' },
            fit_to_width: { type: 'integer', minimum: 1, maximum: 20, description: 'Fit to at most this many pages wide.' },
            fit_to_height: { type: 'integer', minimum: 1, maximum: 20, description: 'Fit to at most this many pages tall.' },
            print_area: { type: 'string', description: 'A1 range to print, e.g. "A1:K30" (requires sheet).' },
            print_title_rows: { type: 'string', description: 'Rows repeated on every page, e.g. "1:1" or "1:2" (requires sheet).' },
            print_title_columns: { type: 'string', description: 'Columns repeated on every page, e.g. "A:A" or "A:B" (requires sheet).' },
            center_horizontally: { type: 'boolean' },
            center_vertically: { type: 'boolean' },
            print_gridlines: { type: 'boolean' },
            print_headings: { type: 'boolean' },
            row_page_breaks: { type: 'array', items: { type: 'integer', minimum: 2, maximum: 1048576 }, maxItems: 20, description: 'Row numbers that start a new page (manual break above each; [] clears all manual breaks). Requires sheet.' },
          },
          additionalProperties: false,
        },
        overwrite: { type: 'boolean', default: false },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['output_path'],
      additionalProperties: false,
    },
    annotations: { title: 'Export WPS PDF', readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'output_path', 'layout', 'overwrite', 'dry_run'], 'wps_export_pdf');
      const out = { output_path: str(args, 'output_path', { required: true, max: 1000 }), overwrite: bool(args, 'overwrite', false), dry_run: bool(args, 'dry_run', true) };
      if (!/\.pdf$/i.test(out.output_path)) throw new ValidationError('output_path must end with .pdf');
      workbookArg(args, out);
      sheetArg(args, out);
      if (args.layout !== undefined) out.layout = validatePdfLayout(args.layout, args.sheet !== undefined);
      return out;
    },
  },
  {
    name: 'wps_open_workbook',
    title: 'Open a workbook in WPS',
    action: 'open_workbook',
    description: 'Open an existing .xlsx, .xlsm, .xls or .et workbook from disk in the connected WPS session. Macros are force-disabled while opening. Paths resolve from DESKCAP_WORKSPACE or the server working directory; protected system directories are refused. If that file is already open in the session, returns the existing workbook. dry_run defaults to true and only validates; pass dry_run:false to open.',
    inputSchema: {
      type: 'object',
      properties: {
        path: { type: 'string', maxLength: 1000, description: 'Existing workbook file: .xlsx, .xlsm, .xls or .et.' },
        read_only: { type: 'boolean', default: false, description: 'Open read-only (changes cannot be saved).' },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['path'],
      additionalProperties: false,
    },
    annotations: { title: 'Open WPS workbook', readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['path', 'read_only', 'dry_run'], 'wps_open_workbook');
      const p = str(args, 'path', { required: true, max: 1000 });
      if (!/\.(xlsx|xlsm|xls|et)$/i.test(p)) throw new ValidationError('path must end with .xlsx, .xlsm, .xls or .et');
      return { path: p, read_only: bool(args, 'read_only', false), dry_run: bool(args, 'dry_run', true) };
    },
  },
  {
    name: 'wps_close_workbook',
    title: 'Close an open WPS workbook',
    action: 'close_workbook',
    description: 'Close an open workbook. save defaults to false, meaning unsaved changes are discarded; save:true saves in place first (creating a backup) and is refused for unsaved or read-only workbooks — use wps_save_workbook first in that case. dry_run defaults to true; dry_run:false closes. Without workbook, closes the active workbook.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        save: { type: 'boolean', default: false, description: 'Save in place before closing (default false = discard unsaved changes).' },
        dry_run: DRY_RUN_SCHEMA,
      },
      additionalProperties: false,
    },
    annotations: { title: 'Close WPS workbook', readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'save', 'dry_run'], 'wps_close_workbook');
      const out = { save: bool(args, 'save', false), dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      return out;
    },
  },
  {
    name: 'wps_insert_delete',
    title: 'Insert or delete rows or columns',
    action: 'insert_delete',
    description: 'Insert or delete whole rows or columns at a 1-based index, shifting cells and adjusting formulas automatically. count defaults to 1 (max 200 per call). dry_run defaults to true; dry_run:false saves a workbook backup first.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        operation: { type: 'string', enum: ['insert_rows', 'delete_rows', 'insert_columns', 'delete_columns'] },
        index: { type: 'integer', minimum: 1, description: '1-based first row (up to 1048576) or first column (up to 16384).' },
        count: { type: 'integer', minimum: 1, maximum: LIMITS.maxStructureCount, default: 1 },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['operation', 'index'],
      additionalProperties: false,
    },
    annotations: { title: 'Insert/delete rows or columns', readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'operation', 'index', 'count', 'dry_run'], 'wps_insert_delete');
      const op = args.operation;
      if (!['insert_rows', 'delete_rows', 'insert_columns', 'delete_columns'].includes(op)) {
        throw new ValidationError('operation must be one of: insert_rows, delete_rows, insert_columns, delete_columns');
      }
      if (args.index === undefined) throw new ValidationError('index is required');
      const isColumn = op.endsWith('columns');
      const limit = isColumn ? MAX_COL : MAX_ROW;
      const index = int(args, 'index', { min: 1, max: limit });
      const count = int(args, 'count', { defaultValue: 1, min: 1, max: LIMITS.maxStructureCount });
      if (index + count - 1 > limit) throw new ValidationError(`index + count - 1 must not exceed ${isColumn ? 'the last worksheet column (16384)' : 'the last worksheet row (1048576)'}`);
      const out = { operation: op, index, count, dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      sheetArg(args, out);
      return out;
    },
  },
  {
    name: 'wps_merge_cells',
    title: 'Merge or unmerge cells',
    action: 'merge_cells',
    description: 'Merge a rectangular range into one cell (keeping the top-left value), or unmerge it with merge:false. Only the top-left value survives a merge. dry_run defaults to true; dry_run:false saves a workbook backup first.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        range: { type: 'string', description: 'A1 range spanning at least two cells, e.g. "A1:C1".' },
        merge: { type: 'boolean', default: true, description: 'true merges, false unmerges.' },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['range'],
      additionalProperties: false,
    },
    annotations: { title: 'Merge/unmerge WPS cells', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'range', 'merge', 'dry_run'], 'wps_merge_cells');
      const range = normalizeA1(requiredValue(args, 'range'), 'range');
      const m = A1_RE.exec(range);
      if (!m[3] || (colNumber(m[1]) === colNumber(m[3]) && Number(m[2]) === Number(m[4]))) {
        throw new ValidationError('range must span at least two cells, e.g. "A1:C1"');
      }
      const out = { range, merge: bool(args, 'merge', true), dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      sheetArg(args, out);
      return out;
    },
  },
  {
    name: 'wps_freeze_panes',
    title: 'Freeze or unfreeze panes',
    action: 'freeze_panes',
    description: 'Freeze the top N rows and/or the left N columns of a worksheet, or remove the freeze with rows:0, columns:0. Defaults to rows:0, columns:0. The target sheet is activated. dry_run defaults to true; dry_run:false saves a workbook backup first.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        rows: { type: 'integer', minimum: 0, maximum: 50, default: 0, description: 'Number of top rows to freeze.' },
        columns: { type: 'integer', minimum: 0, maximum: 50, default: 0, description: 'Number of left columns to freeze.' },
        dry_run: DRY_RUN_SCHEMA,
      },
      additionalProperties: false,
    },
    annotations: { title: 'Freeze WPS panes', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'rows', 'columns', 'dry_run'], 'wps_freeze_panes');
      const out = {
        rows: int(args, 'rows', { defaultValue: 0, min: 0, max: 50 }),
        columns: int(args, 'columns', { defaultValue: 0, min: 0, max: 50 }),
        dry_run: bool(args, 'dry_run', true),
      };
      workbookArg(args, out);
      sheetArg(args, out);
      return out;
    },
  },
  {
    name: 'wps_sort_range',
    title: 'Sort a WPS range',
    action: 'sort_range',
    description: 'Sort a rectangular range by one column using WPS native sorting (formulas and cell formatting move with their rows). sort_by is a 1-based column offset inside range. has_header defaults to true (first row stays on top). dry_run defaults to true; dry_run:false saves a workbook backup first.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        range: { type: 'string', description: 'A1 range to sort, at least two rows including the header row when has_header is true, e.g. "A1:G13".' },
        sort_by: { type: 'integer', minimum: 1, maximum: 100, description: '1-based column offset inside range that holds the sort key.' },
        order: { type: 'string', enum: ['asc', 'desc'], default: 'asc' },
        has_header: { type: 'boolean', default: true },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['range', 'sort_by'],
      additionalProperties: false,
    },
    annotations: { title: 'Sort WPS range', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'range', 'sort_by', 'order', 'has_header', 'dry_run'], 'wps_sort_range');
      const range = normalizeA1(requiredValue(args, 'range'), 'range');
      const m = A1_RE.exec(range);
      if (!m[3] || Number(m[4]) - Number(m[2]) < 1) throw new ValidationError('range must span at least two rows, e.g. "A1:G13"');
      const width = colNumber(m[3]) - colNumber(m[1]) + 1;
      const sortBy = int(args, 'sort_by', { min: 1, max: 100 });
      if (sortBy === undefined) throw new ValidationError('sort_by is required');
      if (sortBy > width) throw new ValidationError(`sort_by ${sortBy} is outside range (it spans ${width} column${width === 1 ? '' : 's'})`);
      if (args.order !== undefined && !['asc', 'desc'].includes(args.order)) throw new ValidationError('order must be "asc" or "desc"');
      const out = {
        range,
        sort_by: sortBy,
        order: args.order === undefined ? 'asc' : args.order,
        has_header: bool(args, 'has_header', true),
        dry_run: bool(args, 'dry_run', true),
      };
      workbookArg(args, out);
      sheetArg(args, out);
      return out;
    },
  },
  {
    name: 'wps_autofit',
    title: 'AutoFit rows or columns',
    action: 'autofit',
    description: 'AutoFit column widths and/or row heights so content is not clipped. target defaults to "columns"; range defaults to the worksheet UsedRange. dry_run defaults to true; dry_run:false saves a workbook backup first.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        target: { type: 'string', enum: ['columns', 'rows', 'all'], default: 'columns' },
        range: { type: 'string', description: 'Optional A1 range to autofit; defaults to UsedRange.' },
        dry_run: DRY_RUN_SCHEMA,
      },
      additionalProperties: false,
    },
    annotations: { title: 'AutoFit WPS range', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'target', 'range', 'dry_run'], 'wps_autofit');
      if (args.target !== undefined && !['columns', 'rows', 'all'].includes(args.target)) throw new ValidationError('target must be "columns", "rows" or "all"');
      const out = { target: args.target === undefined ? 'columns' : args.target, dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      sheetArg(args, out);
      if (args.range !== undefined) out.range = normalizeA1(args.range, 'range');
      return out;
    },
  },
  {
    name: 'wps_manage_sheets',
    title: 'Manage worksheets in a WPS workbook',
    action: 'manage_sheets',
    description: 'Add, rename, duplicate, delete, move, hide or unhide worksheets. add appends a new sheet (optional new_name); rename needs sheet + new_name; duplicate copies sheet (optional new_name, placed right after the source); move changes sheet to a 1-based position; delete removes sheet (never the last remaining sheet); hide/unhide toggle sheet visibility (never hides the last visible sheet). dry_run defaults to true; dry_run:false saves a workbook backup first.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: { type: 'string', maxLength: 255, description: 'Existing worksheet name (not used with add).' },
        operation: { type: 'string', enum: ['add', 'rename', 'duplicate', 'delete', 'move', 'hide', 'unhide'] },
        new_name: { type: 'string', maxLength: 31, description: 'New worksheet name for add/rename/duplicate.' },
        position: { type: 'integer', minimum: 1, maximum: 1000, description: '1-based destination position for move.' },
        dry_run: DRY_RUN_SCHEMA,
      },
      required: ['operation'],
      additionalProperties: false,
    },
    annotations: { title: 'Manage WPS worksheets', readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet', 'operation', 'new_name', 'position', 'dry_run'], 'wps_manage_sheets');
      const op = args.operation;
      if (!['add', 'rename', 'duplicate', 'delete', 'move', 'hide', 'unhide'].includes(op)) {
        throw new ValidationError('operation must be one of: add, rename, duplicate, delete, move, hide, unhide');
      }
      const out = { operation: op, dry_run: bool(args, 'dry_run', true) };
      workbookArg(args, out);
      if (op === 'add') {
        if (args.sheet !== undefined) throw new ValidationError('sheet cannot be used with operation "add"');
        if (args.position !== undefined) throw new ValidationError('position is not supported for add; new sheets are appended at the end');
        if (args.new_name !== undefined) out.new_name = validSheetName(args, 'new_name');
      } else {
        if (args.sheet === undefined) throw new ValidationError(`sheet is required for operation "${op}"`);
        sheetArg(args, out);
        if (['rename', 'duplicate'].includes(op)) {
          if (op === 'rename' && args.new_name === undefined) throw new ValidationError('new_name is required for operation "rename"');
          if (args.new_name !== undefined) out.new_name = validSheetName(args, 'new_name');
        } else if (args.new_name !== undefined) {
          throw new ValidationError(`new_name cannot be used with operation "${op}"`);
        }
        if (op === 'move') {
          if (args.position === undefined) throw new ValidationError('position is required for operation "move"');
          out.position = int(args, 'position', { min: 1, max: 1000 });
        } else if (args.position !== undefined) {
          throw new ValidationError(`position cannot be used with operation "${op}"`);
        }
      }
      return out;
    },
  },
  {
    name: 'wps_list_charts',
    title: 'List charts on a WPS worksheet',
    action: 'list_charts',
    description: 'Read-only listing of the floating charts on a worksheet: name, index, type, title, legend/data-label state, axis titles, anchor position and size. Use the returned name or index with wps_edit_chart.',
    inputSchema: {
      type: 'object',
      properties: { workbook: WORKBOOK_SCHEMA, sheet: SHEET_SCHEMA },
      additionalProperties: false,
    },
    annotations: { title: 'List WPS charts', readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['workbook', 'sheet'], 'wps_list_charts');
      const out = {};
      workbookArg(args, out);
      sheetArg(args, out);
      return out;
    },
  },
  {
    name: 'wps_edit_chart',
    title: 'Update or delete a chart in WPS',
    action: 'edit_chart',
    description: 'Change or delete an existing floating chart. Select it with chart_name or chart_index; when sheet has exactly one chart both may be omitted. operation defaults to "update": set any of title (empty string removes it), legend, data_labels, chart_type, source_range, x_axis_title/y_axis_title (empty string removes; not for pie), anchor_cell, width, height. operation "delete" removes the chart and accepts no change fields. dry_run defaults to true; dry_run:false saves a workbook backup first.',
    inputSchema: {
      type: 'object',
      properties: {
        workbook: WORKBOOK_SCHEMA,
        sheet: SHEET_SCHEMA,
        chart_name: { type: 'string', maxLength: 255, description: 'Existing chart object name, e.g. "Chart 1" (from wps_list_charts).' },
        chart_index: { type: 'integer', minimum: 1, maximum: 200, description: '1-based chart index on the sheet; alternative to chart_name.' },
        operation: { type: 'string', enum: ['update', 'delete'], default: 'update' },
        title: { type: 'string', maxLength: 120, description: 'New chart title; pass "" to remove the title.' },
        legend: { type: 'boolean' },
        data_labels: { type: 'boolean' },
        chart_type: { type: 'string', enum: ['column', 'bar', 'line', 'pie'] },
        source_range: { type: 'string', description: 'New A1 source range for the chart.' },
        x_axis_title: { type: 'string', maxLength: 120, description: 'New category axis title; "" removes it. Not for pie.' },
        y_axis_title: { type: 'string', maxLength: 120, description: 'New value axis title; "" removes it. Not for pie.' },
        anchor_cell: { type: 'string', description: 'Single cell where the chart top-left should move.' },
        width: { type: 'integer', minimum: 80, maximum: 800 },
        height: { type: 'integer', minimum: 60, maximum: 600 },
        dry_run: DRY_RUN_SCHEMA,
      },
      additionalProperties: false,
    },
    annotations: { title: 'Edit WPS chart', readOnlyHint: false, destructiveHint: true, idempotentHint: true, openWorldHint: false },
    validate(args) {
      requireObject(args);
      const changeKeys = ['title', 'legend', 'data_labels', 'chart_type', 'source_range', 'x_axis_title', 'y_axis_title', 'anchor_cell', 'width', 'height'];
      allowOnly(args, ['workbook', 'sheet', 'chart_name', 'chart_index', 'operation', 'dry_run', ...changeKeys], 'wps_edit_chart');
      const out = { operation: args.operation === undefined ? 'update' : args.operation, dry_run: bool(args, 'dry_run', true) };
      if (!['update', 'delete'].includes(out.operation)) throw new ValidationError('operation must be "update" or "delete"');
      workbookArg(args, out);
      sheetArg(args, out);
      if (args.chart_name !== undefined) out.chart_name = flexText(args, 'chart_name', { max: 255 });
      if (args.chart_index !== undefined) out.chart_index = int(args, 'chart_index', { min: 1, max: 200 });
      if (out.chart_name !== undefined && out.chart_index !== undefined) throw new ValidationError('Provide either chart_name or chart_index, not both');
      if (out.operation === 'delete') {
        for (const key of changeKeys) {
          if (args[key] !== undefined) throw new ValidationError(`${key} cannot be combined with operation "delete"`);
        }
        return out;
      }
      let any = false;
      if (args.title !== undefined) { out.title = flexText(args, 'title', { max: LIMITS.maxChartTitle, allowEmpty: true }); any = true; }
      if (args.legend !== undefined) { out.legend = bool(args, 'legend'); any = true; }
      if (args.data_labels !== undefined) { out.data_labels = bool(args, 'data_labels'); any = true; }
      if (args.chart_type !== undefined) {
        if (!['column', 'bar', 'line', 'pie'].includes(args.chart_type)) throw new ValidationError('chart_type must be "column", "bar", "line" or "pie"');
        out.chart_type = args.chart_type; any = true;
      }
      if (args.source_range !== undefined) { out.source_range = normalizeA1(args.source_range, 'source_range'); any = true; }
      if (args.x_axis_title !== undefined) { out.x_axis_title = flexText(args, 'x_axis_title', { max: LIMITS.maxChartTitle, allowEmpty: true }); any = true; }
      if (args.y_axis_title !== undefined) { out.y_axis_title = flexText(args, 'y_axis_title', { max: LIMITS.maxChartTitle, allowEmpty: true }); any = true; }
      if (args.anchor_cell !== undefined) { out.anchor_cell = normalizeA1(args.anchor_cell, 'anchor_cell', { singleCell: true }); any = true; }
      if (args.width !== undefined) { out.width = int(args, 'width', { min: 80, max: 800 }); any = true; }
      if (args.height !== undefined) { out.height = int(args, 'height', { min: 60, max: 600 }); any = true; }
      if (!any) throw new ValidationError('operation "update" requires at least one change: title, legend, data_labels, chart_type, source_range, x_axis_title, y_axis_title, anchor_cell, width or height');
      if (out.chart_type === 'pie' && (out.x_axis_title !== undefined || out.y_axis_title !== undefined)) {
        throw new ValidationError('x_axis_title and y_axis_title are not supported for pie charts');
      }
      return out;
    },
  },
  {
    name: 'wps_review_pdf',
    title: 'Visually review a PDF as images',
    action: 'review_pdf',
    description: 'Render pages of a PDF file to PNG with Windows\' built-in PDF rasterizer and return them as image content blocks for visual inspection (clipped columns, broken pagination, missing charts). Also returns page_count, has_more/next_start_page and the saved PNG paths. Works on any .pdf, including files just written by wps_export_pdf. start_page defaults to 1, max_pages defaults to 4 (max 10); call again with next_start_page to see more. No WPS COM call is involved.',
    inputSchema: {
      type: 'object',
      properties: {
        pdf_path: { type: 'string', maxLength: 1000, description: 'PDF file to inspect. Relative paths resolve from DESKCAP_WORKSPACE or the server working directory.' },
        start_page: { type: 'integer', minimum: 1, maximum: 10000, default: 1 },
        max_pages: { type: 'integer', minimum: 1, maximum: LIMITS.maxPdfReviewPages, default: 4, description: 'Number of consecutive pages to render (default 4).' },
        width: { type: 'integer', minimum: 400, maximum: 2400, default: 1200, description: 'Rendered image width in pixels (height follows the page aspect ratio).' },
      },
      required: ['pdf_path'],
      additionalProperties: false,
    },
    annotations: { title: 'Review PDF pages visually', readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    validate(args) {
      requireObject(args);
      allowOnly(args, ['pdf_path', 'start_page', 'max_pages', 'width'], 'wps_review_pdf');
      const p = str(args, 'pdf_path', { required: true, max: 1000 });
      if (!/\.pdf$/i.test(p)) throw new ValidationError('pdf_path must end with .pdf');
      return {
        pdf_path: p,
        start_page: int(args, 'start_page', { defaultValue: 1, min: 1, max: 10000 }),
        max_pages: int(args, 'max_pages', { defaultValue: 4, min: 1, max: LIMITS.maxPdfReviewPages }),
        width: int(args, 'width', { defaultValue: 1200, min: 400, max: 2400 }),
      };
    },
  },
];

function requiredValue(args, key) {
  if (args[key] === undefined) throw new ValidationError(`${key} is required`);
  return args[key];
}

export const TOOL_MAP = new Map(TOOL_IMPLS.map((t) => [t.name, t]));

/** Public MCP tool definitions (internal action/validate stripped). */
export function listTools() {
  return TOOL_IMPLS.map(({ action, validate, ...def }) => def);
}

export function validateToolArgs(name, args) {
  const tool = TOOL_MAP.get(name);
  if (!tool) return null;
  return tool.validate(args === undefined ? {} : args);
}
