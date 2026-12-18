import type { ToolDefinition } from './llmClient';
import { CHART_TYPES } from './excel/analysisTools';
import { isApiSupported } from './excel/common';

export type ToolName =
  | 'use_skill'
  | 'spawn_agents'
  | 'get_workbook_context' | 'read_range' | 'search_workbook' | 'profile_data'
  | 'trace_formula' | 'find_formula_errors' | 'read_attachment'
  | 'activate_worksheet' | 'create_worksheet' | 'rename_worksheet' | 'delete_worksheet' | 'set_worksheet_visibility'
  | 'create_named_range'
  | 'write_table' | 'convert_range_to_table' | 'import_attachment' | 'set_range_values_or_formulas' | 'clear_range'
  | 'copy_range' | 'fill_range' | 'find_replace' | 'remove_duplicates' | 'insert_range' | 'delete_range'
  | 'sort_range' | 'filter_table' | 'add_data_validation'
  | 'format_range' | 'add_conditional_format' | 'set_rows_columns' | 'freeze_panes' | 'merge_cells' | 'add_comment'
  | 'create_chart' | 'update_chart' | 'delete_chart'
  | 'create_pivot_table' | 'update_pivot_table' | 'delete_pivot_table';

export type ToolGroup = 'core' | 'inspect' | 'data' | 'structure' | 'format' | 'charts';
export const TOOL_GROUPS: readonly Exclude<ToolGroup, 'core'>[] = ['inspect', 'data', 'structure', 'format', 'charts'];

interface ToolMeta {
  group: ToolGroup;
  /** Changes the workbook: needs approval unless auto-approve is on. */
  mutating: boolean;
  /** Can't be undone: always needs approval, even with auto-approve. */
  irreversible?: boolean;
  /** Minimum ExcelApi requirement set. The manifest requires 1.9. */
  minApi?: string;
}

// Cells are typed as strings for maximum provider compatibility (some reject union types).
// The executors also accept numbers, booleans and null.
const CELL = {
  type: 'string',
  description: 'Value, date ("2024-01-31") or formula ("=SUM(B2:B10)").',
};
const MATRIX = { type: 'array', items: { type: 'array', items: CELL } };
const SHEET_NAME = { type: 'string', description: 'Exact worksheet name.' };
const RANGE = (example: string) => ({ type: 'string', description: `A1 range, e.g. "${example}".` });
const STRINGS = (description: string) => ({ type: 'array', items: { type: 'string' }, description });
const COLOR = (description: string) => ({ type: 'string', description: `${description} Hex e.g. "#FFC7CE".` });
const BOOL = (description?: string) => ({ type: 'boolean', ...(description ? { description } : {}) });
const VALUE_FIELDS = {
  type: 'array',
  description: 'Aggregations.',
  items: {
    type: 'object',
    properties: {
      field: { type: 'string', description: 'Source column.' },
      summarize_by: { type: 'string', enum: ['Sum', 'Count', 'Average', 'Max', 'Min', 'Product', 'CountNumbers', 'StandardDeviation', 'StandardDeviationP', 'Variance', 'VarianceP'] },
      number_format: { type: 'string', description: 'e.g. "$#,##0".' },
      name: { type: 'string', description: 'Display name (differs from source columns).' },
    },
    required: ['field'],
  },
};

const META: Partial<Record<ToolName, ToolMeta>> = {};

const tool = (
  name: ToolName,
  meta: ToolMeta,
  description: string,
  properties: Record<string, unknown> = {},
  required: string[] = []
): ToolDefinition => {
  META[name] = meta;
  return { type: 'function', function: { name, description, parameters: { type: 'object', properties, required } } };
};

const CORE_READ: ToolMeta = { group: 'core', mutating: false };
const read = (group: ToolGroup, minApi?: string): ToolMeta => ({ group, mutating: false, ...(minApi ? { minApi } : {}) });
const write = (group: ToolGroup, minApi?: string): ToolMeta => ({ group, mutating: true, ...(minApi ? { minApi } : {}) });
const irrev = (group: ToolGroup): ToolMeta => ({ group, mutating: true, irreversible: true });

export const TOOL_DEFINITIONS: ToolDefinition[] = [
  // --- Core (orchestrator) -----------------------------------------------------
  tool('use_skill', CORE_READ,
    'Load a skill playbook before delegating or building something it covers.',
    { skill_id: { type: 'string', description: 'Id from the skill list.' } },
    ['skill_id']),

  tool('spawn_agents', CORE_READ,
    'Delegate workbook inspection or editing to 1-6 specialist sub-agents. Read-only sub-agents run in parallel; writers (allow_write: true) run sequentially with user approval. Pass only the tool_groups each sub-agent needs.',
    {
      specs: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            name: { type: 'string', description: 'Short role name, e.g. "sales-editor".' },
            task: { type: 'string', description: 'Exact task with sheet names, ranges and requirements.' },
            tool_groups: {
              type: 'array',
              description: 'Tool groups to load (default ["inspect"]). "inspect": read/search/profile/trace; "data": write/formulas/sort/filter/validation; "structure": sheets/rows/cols/names; "format": styles/borders/conditional; "charts": charts/PivotTables.',
              items: { type: 'string', enum: [...TOOL_GROUPS] },
            },
            allow_write: BOOL('Allow mutating tools (default false = read-only).'),
            extract: { type: 'string', description: 'What to report back.' },
          },
          required: ['name', 'task'],
        },
      },
      strategy: { type: 'string' },
    },
    ['specs']),

  tool('get_workbook_context', CORE_READ,
    'Inspect workbook overview: worksheets, used ranges, sample rows, selection, tables, charts, PivotTables and named ranges.'),

  // --- Inspect and analyze ---------------------------------------------------
  tool('read_range', read('inspect'),
    'Read cell values (and optionally formulas). Truncated to maxReadCells.',
    { sheet_name: SHEET_NAME, range_address: RANGE('A1:F50'), include_formulas: BOOL('Include formulas.') },
    ['sheet_name', 'range_address']),
  tool('search_workbook', read('inspect'),
    'Find cells containing text in a sheet or the whole workbook.',
    { query: { type: 'string' }, sheet_name: { type: 'string' }, whole_cell: BOOL(), match_case: BOOL() },
    ['query']),
  tool('profile_data', read('inspect'),
    'Per-column statistics (types, blanks, distinct, min/max/mean/median/sum, top values) without reading every cell.',
    { table_name: { type: 'string' }, sheet_name: SHEET_NAME, range_address: RANGE('A1:H5000'), has_headers: BOOL('Default true.'), max_rows: { type: 'number' } }),
  tool('trace_formula', read('inspect', '1.12'),
    'List precedent or dependent cells of a formula.',
    {
      sheet_name: SHEET_NAME,
      cell: { type: 'string', description: 'Single cell, e.g. "F20".' },
      direction: { type: 'string', enum: ['precedents', 'dependents'] },
      depth: { type: 'number', description: '1-3 (default 1).' },
    },
    ['sheet_name', 'cell']),
  tool('find_formula_errors', read('inspect'),
    'Find formula error cells (#REF!, #N/A, #DIV/0!, #NAME?, #VALUE!…) in a range, sheet or workbook.',
    { sheet_name: { type: 'string' }, range_address: RANGE('A1:Z500') }),
  tool('read_attachment', read('inspect'),
    'Read more rows of a table attachment or text chunk.',
    { attachment_id: { type: 'string' }, start_row: { type: 'number', description: '1 = first data row.' }, row_count: { type: 'number' } },
    ['attachment_id']),

  // --- Sheets and names --------------------------------------------------------
  tool('activate_worksheet', read('structure'), 'Switch visible worksheet tab.', { name: SHEET_NAME }, ['name']),
  tool('create_worksheet', write('structure'), 'Create and activate a worksheet.',
    { name: { type: 'string', description: 'Max 31 chars, no \\ / ? * [ ] :' } }, ['name']),
  tool('rename_worksheet', write('structure'), 'Rename a worksheet.',
    { name: SHEET_NAME, new_name: { type: 'string', description: 'Max 31 chars, no \\ / ? * [ ] :' } }, ['name', 'new_name']),
  tool('delete_worksheet', write('structure'), 'Delete a worksheet (backup kept for undo).', { name: SHEET_NAME }, ['name']),
  tool('set_worksheet_visibility', write('structure'), 'Hide or unhide a worksheet.', { name: SHEET_NAME, visible: BOOL() }, ['name', 'visible']),
  tool('create_named_range', write('structure'), 'Create a workbook named range.',
    { name: { type: 'string' }, sheet_name: SHEET_NAME, range_address: RANGE('B2:B100'), comment: { type: 'string' } },
    ['name', 'sheet_name', 'range_address']),

  // --- Data ----------------------------------------------------------------------
  tool('write_table', write('data'),
    'Write headers + rows as a native Excel table (supports formulas and structured refs like "=[@Price]*[@Qty]").',
    {
      sheet_name: SHEET_NAME,
      start_cell: { type: 'string', description: 'e.g. "A1".' },
      headers: STRINGS('Unique column names.'),
      rows: MATRIX,
      table_name: { type: 'string' },
      table_style: { type: 'string', description: 'Default "TableStyleMedium2".' },
    },
    ['sheet_name', 'start_cell', 'headers', 'rows']),
  tool('convert_range_to_table', write('data'),
    'Convert existing range to an Excel table.',
    { sheet_name: SHEET_NAME, range_address: RANGE('A1:F200'), has_headers: BOOL('Default true.'), table_name: { type: 'string' }, table_style: { type: 'string' } },
    ['sheet_name', 'range_address']),
  tool('import_attachment', write('data'),
    'Import a CSV/TSV/JSON attachment directly into the workbook.',
    { attachment_id: { type: 'string' }, sheet_name: SHEET_NAME, start_cell: { type: 'string', description: 'e.g. "A1".' }, as_table: BOOL('Default true.'), table_name: { type: 'string' } },
    ['attachment_id', 'sheet_name', 'start_cell']),
  tool('set_range_values_or_formulas', write('data'),
    'Write values or live English formulas (e.g. "=XLOOKUP(A2,Data!A:A,Data!B:B)"). Single cell expands to fit.',
    { sheet_name: SHEET_NAME, range_address: RANGE('B2 or B2:D10'), values: MATRIX },
    ['sheet_name', 'range_address', 'values']),
  tool('clear_range', write('data'), 'Clear contents, formats, or both.',
    { sheet_name: SHEET_NAME, range_address: RANGE('A2:F100'), what: { type: 'string', enum: ['contents', 'formats', 'all'] } },
    ['sheet_name', 'range_address']),
  tool('copy_range', write('data'),
    'Copy or move a range (supports paste values/formats/formulas and transpose).',
    {
      source_sheet: SHEET_NAME,
      source_range: RANGE('A1:D20'),
      destination_sheet: { type: 'string' },
      destination_cell: { type: 'string', description: 'Top-left cell.' },
      paste: { type: 'string', enum: ['all', 'values', 'formats', 'formulas'] },
      transpose: BOOL(),
      move: BOOL('Cut instead of copy.'),
    },
    ['source_sheet', 'source_range', 'destination_cell']),
  tool('fill_range', write('data'),
    'Extend a formula, value or series from source into destination (must include source).',
    {
      sheet_name: SHEET_NAME,
      source_range: RANGE('D2'),
      destination_range: RANGE('D2:D500'),
      fill_type: { type: 'string', enum: ['FillDefault', 'FillCopy', 'FillSeries', 'FillFormats', 'FillValues', 'FillDays', 'FillWeekdays', 'FillMonths', 'FillYears', 'LinearTrend', 'GrowthTrend', 'FlashFill'] },
    },
    ['sheet_name', 'source_range', 'destination_range']),
  tool('find_replace', write('data'), 'Replace text in a range, sheet or workbook.',
    { find: { type: 'string' }, replace: { type: 'string' }, sheet_name: { type: 'string' }, range_address: RANGE('A1:F500'), whole_cell: BOOL(), match_case: BOOL() },
    ['find', 'replace']),
  tool('remove_duplicates', write('data'), 'Remove duplicate rows from a range.',
    { sheet_name: SHEET_NAME, range_address: RANGE('A1:F500'), columns: STRINGS('Headers or column letters (default all).'), has_headers: BOOL('Default true.') },
    ['sheet_name', 'range_address']),
  tool('insert_range', write('structure'),
    'Insert blank rows ("5:7"), columns ("C:D") or cells.',
    { sheet_name: SHEET_NAME, range_address: RANGE('5:7, C:D or B2:C3'), shift: { type: 'string', enum: ['Down', 'Right'] } },
    ['sheet_name', 'range_address']),
  tool('delete_range', write('structure'),
    'Delete rows ("5:7"), columns ("C:D") or cells.',
    { sheet_name: SHEET_NAME, range_address: RANGE('5:7, C:D or B2:C3'), shift: { type: 'string', enum: ['Up', 'Left'] } },
    ['sheet_name', 'range_address']),
  tool('sort_range', write('data'),
    'Sort a table or range by one or more columns.',
    {
      table_name: { type: 'string' },
      sheet_name: SHEET_NAME,
      range_address: RANGE('A1:F200'),
      sort_by: {
        type: 'array',
        items: { type: 'object', properties: { column: { type: 'string', description: 'Header or column letter.' }, ascending: BOOL('Default true.') }, required: ['column'] },
      },
      has_headers: BOOL('Default true.'),
    },
    ['sort_by']),
  tool('filter_table', write('data'), 'Filter an Excel table column or clear its filter.',
    {
      table_name: { type: 'string' },
      column: { type: 'string', description: 'Header name.' },
      values: STRINGS('Allowed values.'),
      criteria1: { type: 'string', description: 'e.g. ">100", "=Pending".' },
      criteria2: { type: 'string' },
      operator: { type: 'string', enum: ['And', 'Or'] },
      clear: BOOL('Clear filter.'),
    },
    ['table_name', 'column']),
  tool('add_data_validation', write('data'), 'Add dropdowns or input validation rules to cells.',
    {
      sheet_name: SHEET_NAME,
      range_address: RANGE('C2:C200'),
      type: { type: 'string', enum: ['list', 'whole_number', 'decimal', 'date', 'text_length', 'custom'] },
      list_values: STRINGS('Dropdown options.'),
      list_source: { type: 'string', description: 'e.g. "=Lists!$A$2:$A$10".' },
      operator: { type: 'string', enum: ['Between', 'NotBetween', 'EqualTo', 'NotEqualTo', 'GreaterThan', 'LessThan', 'GreaterThanOrEqualTo', 'LessThanOrEqualTo'] },
      value1: { type: 'string' },
      value2: { type: 'string' },
      formula: { type: 'string', description: 'For "custom".' },
      error_message: { type: 'string' },
      input_message: { type: 'string' },
      allow_blank: BOOL('Default true.'),
    },
    ['sheet_name', 'range_address', 'type']),

  // --- Formatting and layout ------------------------------------------------------
  tool('format_range', write('format'), 'Apply font, fill, number format, alignment, borders or autofit to a range.',
    {
      sheet_name: SHEET_NAME,
      range_address: RANGE('A1:D1'),
      font_bold: BOOL(),
      font_italic: BOOL(),
      font_color: COLOR('Text.'),
      font_size: { type: 'number' },
      fill_color: COLOR('Fill, or "none".'),
      num_format: { type: 'string', description: 'e.g. "$#,##0.00", "0.0%", "yyyy-mm-dd", "@".' },
      horizontal_alignment: { type: 'string', enum: ['Left', 'Center', 'Right'] },
      wrap_text: BOOL(),
      borders: { type: 'string', enum: ['all', 'outline', 'none'] },
      border_color: COLOR('Default black.'),
      autofit_columns: BOOL(),
    },
    ['sheet_name', 'range_address']),
  tool('add_conditional_format', write('format'),
    'Add conditional formatting (color scale, data bar, icon set, cell value, text, top/bottom, or formula).',
    {
      sheet_name: SHEET_NAME,
      range_address: RANGE('D2:D200'),
      type: { type: 'string', enum: ['color_scale', 'data_bar', 'icon_set', 'cell_value', 'text_contains', 'top_bottom', 'formula'] },
      min_color: COLOR('Lowest.'),
      mid_color: COLOR('Median.'),
      max_color: COLOR('Highest.'),
      bar_color: COLOR('Bar.'),
      icon_style: { type: 'string', description: 'e.g. "ThreeTrafficLights1", "ThreeArrows".' },
      operator: { type: 'string', enum: ['GreaterThan', 'LessThan', 'Between', 'NotBetween', 'EqualTo', 'NotEqualTo', 'GreaterThanOrEqual', 'LessThanOrEqual'] },
      value1: { type: 'string', description: 'Number or formula.' },
      value2: { type: 'string' },
      text: { type: 'string' },
      rank: { type: 'number', description: 'Default 10.' },
      top_bottom_type: { type: 'string', enum: ['TopItems', 'BottomItems', 'TopPercent', 'BottomPercent'] },
      formula: { type: 'string', description: 'e.g. "=$E2<TODAY()".' },
      fill_color: COLOR('Highlight fill.'),
      font_color: COLOR('Highlight text.'),
      font_bold: BOOL(),
    },
    ['sheet_name', 'range_address', 'type']),
  tool('set_rows_columns', write('format'),
    'Set column widths / row heights (> 0 points), autofit, or hide/unhide rows ("5:7") or columns ("C:D").',
    {
      sheet_name: SHEET_NAME,
      range_address: RANGE('C:D, 5:7 or A1:F1'),
      hidden: BOOL(),
      column_width: { type: 'number', description: 'Points, > 0.' },
      row_height: { type: 'number', description: 'Points, 1-409.' },
      autofit_columns: BOOL(),
      autofit_rows: BOOL(),
    },
    ['sheet_name', 'range_address']),
  tool('freeze_panes', write('format'), 'Freeze top rows and/or left columns (0 and 0 unfreezes).',
    { sheet_name: SHEET_NAME, rows: { type: 'number' }, columns: { type: 'number' } },
    ['sheet_name']),
  tool('merge_cells', write('format'), 'Merge or unmerge cells.',
    { sheet_name: SHEET_NAME, range_address: RANGE('A1:F1'), across: BOOL(), unmerge: BOOL() },
    ['sheet_name', 'range_address']),
  tool('add_comment', write('format', '1.10'), 'Add a comment to a cell.',
    { sheet_name: SHEET_NAME, cell: { type: 'string' }, text: { type: 'string' } },
    ['sheet_name', 'cell', 'text']),

  // --- Charts and PivotTables -----------------------------------------------------
  tool('create_chart', write('charts'),
    'Create a chart from a range with headers and category column.',
    {
      sheet_name: SHEET_NAME,
      data_range: RANGE('A1:C13'),
      chart_type: { type: 'string', enum: [...CHART_TYPES] },
      title: { type: 'string' },
      series_by: { type: 'string', enum: ['Auto', 'Rows', 'Columns'] },
      destination_sheet: { type: 'string' },
      anchor_cell: { type: 'string' },
      width: { type: 'number' },
      height: { type: 'number' },
      x_axis_title: { type: 'string' },
      y_axis_title: { type: 'string' },
      legend_position: { type: 'string', enum: ['Right', 'Bottom', 'Top', 'Left', 'None'] },
      chart_name: { type: 'string' },
    },
    ['sheet_name', 'data_range']),
  tool('update_chart', write('charts'), 'Update an existing chart.',
    {
      sheet_name: SHEET_NAME,
      chart_name: { type: 'string' },
      chart_type: { type: 'string', enum: [...CHART_TYPES] },
      data_range: RANGE('A1:D13'),
      series_by: { type: 'string', enum: ['Auto', 'Rows', 'Columns'] },
      title: { type: 'string' },
      x_axis_title: { type: 'string' },
      y_axis_title: { type: 'string' },
      legend_position: { type: 'string', enum: ['Right', 'Bottom', 'Top', 'Left', 'None'] },
      anchor_cell: { type: 'string' },
      width: { type: 'number' },
      height: { type: 'number' },
      new_name: { type: 'string' },
    },
    ['sheet_name', 'chart_name']),
  tool('delete_chart', irrev('charts'), 'Delete a chart (cannot be undone).',
    { sheet_name: SHEET_NAME, chart_name: { type: 'string' } }, ['sheet_name', 'chart_name']),
  tool('create_pivot_table', write('charts'),
    'Create a PivotTable on an existing non-overlapping sheet.',
    {
      source: { type: 'string', description: 'Table name or "Data!A1:F500".' },
      destination_sheet: SHEET_NAME,
      destination_cell: { type: 'string', description: 'Default "A3".' },
      rows: STRINGS('Row fields.'),
      columns: STRINGS('Column fields.'),
      values: VALUE_FIELDS,
      filters: STRINGS('Filter fields.'),
      name: { type: 'string' },
    },
    ['source', 'destination_sheet']),
  tool('update_pivot_table', write('charts'), 'Add/remove PivotTable fields or refresh it.',
    {
      name: { type: 'string' },
      add_rows: STRINGS('Row fields.'),
      add_columns: STRINGS('Column fields.'),
      add_filters: STRINGS('Filter fields.'),
      add_values: VALUE_FIELDS,
      remove_fields: STRINGS('Fields or value names to remove.'),
      refresh: BOOL(),
    },
    ['name']),
  tool('delete_pivot_table', irrev('charts'), 'Delete a PivotTable (cannot be undone).', { name: { type: 'string' } }, ['name']),
];

const TOOL_NAMES = new Set(TOOL_DEFINITIONS.map(t => t.function.name));
export const isToolName = (name: string): name is ToolName => TOOL_NAMES.has(name);
export const isMutatingTool = (name: ToolName) => META[name]?.mutating ?? true;
export const isIrreversibleTool = (name: ToolName) => META[name]?.irreversible ?? false;
export const getToolGroup = (name: ToolName): ToolGroup | undefined => META[name]?.group;

/** Tools this Excel supports, plus the names of the ones it doesn't. */
export const getAvailableTools = () => {
  const available: ToolDefinition[] = [];
  const unavailable: string[] = [];
  for (const definition of TOOL_DEFINITIONS) {
    const minApi = META[definition.function.name as ToolName]?.minApi;
    if (!minApi || isApiSupported(minApi)) available.push(definition);
    else unavailable.push(definition.function.name);
  }
  return { available, unavailable };
};

/** Lightweight toolset for the main orchestrator (keeps base prompt ~2k tokens). */
export const getOrchestratorTools = () => {
  const { available, unavailable } = getAvailableTools();
  return {
    available: available.filter(t => META[t.function.name as ToolName]?.group === 'core'),
    unavailable,
  };
};

/** Specialist toolset for a sub-agent, restricted to the requested groups and write permission. */
export const getToolsForGroups = (groups: readonly ToolGroup[], allowWrite: boolean): ToolDefinition[] => {
  const allowed = new Set<ToolGroup>(groups);
  return getAvailableTools().available.filter(t => {
    const name = t.function.name as ToolName;
    if (name === 'use_skill' || name === 'spawn_agents') return false;
    const meta = META[name];
    if (!meta || !allowed.has(meta.group)) return false;
    return allowWrite || !meta.mutating;
  });
};

const at = (args: Record<string, unknown>, key: string, sheetKey = 'sheet_name') => `${args[sheetKey] ?? '?'}!${args[key] ?? '?'}`;
const count = (value: unknown) => (Array.isArray(value) ? value.length : '?');
const dims = (matrix: unknown) =>
  Array.isArray(matrix) ? `${matrix.length}×${Array.isArray(matrix[0]) ? matrix[0].length : 0}` : '?';
const list = (value: unknown) =>
  Array.isArray(value)
    ? value.map(v => (v && typeof v === 'object' ? (v as { field?: unknown; column?: unknown }).field ?? (v as { column?: unknown }).column : v)).join(', ')
    : '';

/** Short human-readable description shown in the chat and approval cards. */
export const describeToolCall = (name: string, args: Record<string, unknown>): string => {
  switch (name) {
    case 'use_skill': return `Use skill "${args.skill_id}"`;
    case 'spawn_agents': return `Run ${count(args.specs)} sub-agent${count(args.specs) === 1 ? '' : 's'} in parallel`;
    case 'get_workbook_context': return 'Inspect workbook structure';
    case 'read_range': return `Read ${at(args, 'range_address')}`;
    case 'search_workbook': return `Search for "${args.query}"${args.sheet_name ? ` in ${args.sheet_name}` : ''}`;
    case 'profile_data': return `Profile data in ${args.table_name ?? at(args, 'range_address')}`;
    case 'trace_formula': return `Trace ${args.direction ?? 'precedents'} of ${at(args, 'cell')}`;
    case 'find_formula_errors': return `Find formula errors in ${args.range_address ? at(args, 'range_address') : args.sheet_name ?? 'the workbook'}`;
    case 'read_attachment': return `Read attachment ${args.attachment_id}`;
    case 'activate_worksheet': return `Switch to sheet "${args.name}"`;
    case 'create_worksheet': return `Create sheet "${args.name}"`;
    case 'rename_worksheet': return `Rename sheet "${args.name}" to "${args.new_name}"`;
    case 'delete_worksheet': return `Delete sheet "${args.name}"`;
    case 'set_worksheet_visibility': return `${args.visible === false || args.visible === 'false' ? 'Hide' : 'Unhide'} sheet "${args.name}"`;
    case 'create_named_range': return `Name ${at(args, 'range_address')} as "${args.name}"`;
    case 'write_table': return `Write table (${count(args.rows)} rows × ${count(args.headers)} columns) at ${at(args, 'start_cell')}`;
    case 'convert_range_to_table': return `Convert ${at(args, 'range_address')} to a table`;
    case 'import_attachment': return `Import attachment ${args.attachment_id} at ${at(args, 'start_cell')}`;
    case 'set_range_values_or_formulas': return `Write ${dims(args.values)} cells at ${at(args, 'range_address')}`;
    case 'clear_range': return `Clear ${args.what ?? 'contents'} of ${at(args, 'range_address')}`;
    case 'copy_range': return `${args.move ? 'Move' : 'Copy'} ${at(args, 'source_range', 'source_sheet')} to ${args.destination_sheet ?? args.source_sheet}!${args.destination_cell}`;
    case 'fill_range': return `Fill ${at(args, 'source_range')} into ${args.destination_range}`;
    case 'find_replace': return `Replace "${args.find}" with "${args.replace}"${args.sheet_name ? ` in ${args.sheet_name}` : ''}`;
    case 'remove_duplicates': return `Remove duplicates in ${at(args, 'range_address')}`;
    case 'insert_range': return `Insert ${at(args, 'range_address')}`;
    case 'delete_range': return `Delete ${at(args, 'range_address')}`;
    case 'sort_range': return `Sort ${args.table_name ? `table ${args.table_name}` : at(args, 'range_address')} by ${list(args.sort_by)}`;
    case 'filter_table': return args.clear ? `Clear filter on ${args.table_name}[${args.column}]` : `Filter ${args.table_name}[${args.column}]`;
    case 'add_data_validation': return `Add ${args.type ?? ''} validation to ${at(args, 'range_address')}`;
    case 'format_range': return `Format ${at(args, 'range_address')}`;
    case 'add_conditional_format': return `Add ${String(args.type ?? '').replace(/_/g, ' ')} conditional format to ${at(args, 'range_address')}`;
    case 'set_rows_columns': return `Adjust rows/columns ${at(args, 'range_address')}`;
    case 'freeze_panes': return `Freeze ${args.rows ?? 0} rows and ${args.columns ?? 0} columns on "${args.sheet_name}"`;
    case 'merge_cells': return `${args.unmerge ? 'Unmerge' : 'Merge'} ${at(args, 'range_address')}`;
    case 'add_comment': return `Comment on ${at(args, 'cell')}`;
    case 'create_chart': return `Create ${args.chart_type ?? 'ColumnClustered'} chart from ${at(args, 'data_range')}`;
    case 'update_chart': return `Update chart "${args.chart_name}"`;
    case 'delete_chart': return `Delete chart "${args.chart_name}"`;
    case 'create_pivot_table': return `Create PivotTable from ${args.source} on "${args.destination_sheet}" (rows: ${list(args.rows) || '—'}; values: ${list(args.values) || '—'})`;
    case 'update_pivot_table': return `Update PivotTable "${args.name}"`;
    case 'delete_pivot_table': return `Delete PivotTable "${args.name}"`;
    default: return `Unknown tool "${name}"`;
  }
};
