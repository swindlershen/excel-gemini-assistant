// Excel tools exposed to Gemini via function calling, plus undo snapshots.
import type { FunctionDeclaration } from "./gemini";

export type UndoOp = () => Promise<void>;

export interface ToolContext {
  undo: UndoOp[];
  createdSheets?: Set<string>;
}

export interface ChangedRange {
  sheet: string;
  address: string;
}

export interface ToolResult {
  response: Record<string, unknown>;
  changed?: ChangedRange[];
}

const MAX_READ_CELLS = 4000;
const MAX_WRITE_CELLS = 20000;
const MAX_SNAPSHOT_CELLS = 100000;
const MAX_PROPS_SNAPSHOT_CELLS = 10000;

/* ----------------------------- helpers ----------------------------- */

function splitAddress(sheet: string | undefined, address: string): { sheet?: string; address: string } {
  const m = address.trim().match(/^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/);
  if (m) return { sheet: m[1] ? m[1].replace(/''/g, "'") : m[2], address: m[3] };
  return { sheet: sheet || undefined, address: address.trim() };
}

function getSheet(ctx: Excel.RequestContext, name?: string): Excel.Worksheet {
  return name ? ctx.workbook.worksheets.getItem(name) : ctx.workbook.worksheets.getActiveWorksheet();
}

function stripSheet(address: string): string {
  const i = address.lastIndexOf("!");
  return i >= 0 ? address.slice(i + 1) : address;
}

export function colLetter(index: number): string {
  let s = "";
  let n = index + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function cellName(row: number, col: number): string {
  return `${colLetter(col)}${row + 1}`;
}

function str(v: unknown): string | undefined {
  return typeof v === "string" && v.trim() ? v.trim() : undefined;
}

function trimValue(v: unknown): unknown {
  if (typeof v === "string" && v.length > 300) return v.slice(0, 300) + "…";
  return v;
}

const PROPS_LOAD: Excel.CellPropertiesLoadOptions = {
  format: {
    fill: { color: true, pattern: true },
    font: { bold: true, italic: true, color: true, size: true, name: true, underline: true, strikethrough: true },
    horizontalAlignment: true,
    verticalAlignment: true,
    wrapText: true,
    borders: { color: true, style: true, weight: true },
  },
};

function stripNulls(o: unknown): unknown {
  if (Array.isArray(o)) return o.map(stripNulls);
  if (o && typeof o === "object") {
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(o)) {
      if (v === null || v === undefined) continue;
      const s = stripNulls(v);
      if (s && typeof s === "object" && !Array.isArray(s) && !Object.keys(s).length) continue;
      out[k] = s;
    }
    return out;
  }
  return o;
}

function sanitizeProps(cell: Excel.CellProperties): Excel.SettableCellProperties {
  const c = JSON.parse(JSON.stringify(cell)) as { format?: Record<string, any> };
  const f = c.format;
  if (f) {
    const fill = f.fill as { pattern?: string; color?: string } | undefined;
    if (fill) {
      // fill.pattern needs a newer API set; keep only a real solid color.
      if (fill.pattern === "None" || !fill.color || /^#?FFFFFF$/i.test(fill.color)) delete f.fill;
      else f.fill = { color: fill.color };
    }
    if (f.borders) {
      for (const k of Object.keys(f.borders)) {
        const b = f.borders[k];
        if (!b || b.style === "None") delete f.borders[k];
        else f.borders[k] = { style: b.style, color: b.color, weight: b.weight };
      }
    }
  }
  return stripNulls(c) as Excel.SettableCellProperties;
}

const ALL_EDGES = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"] as const;

export interface SnapshotOptions {
  includeContent?: boolean;
  includeColumnWidths?: boolean;
}

/** Captures formulas (optional), number formats, cell formatting, and column widths; returns an undo op. */
async function snapshotRange(
  sheetName: string | undefined,
  address: string,
  opts: SnapshotOptions = {}
): Promise<UndoOp | null> {
  const includeContent = opts.includeContent !== false;
  const includeColumnWidths = opts.includeColumnWidths === true;

  return Excel.run(async (ctx) => {
    const ws = getSheet(ctx, sheetName);
    ws.load("name");
    let r = ws.getRange(address);
    r.load(["cellCount", "columnCount", "address"]);
    await ctx.sync();

    // Capture original column widths before any intersection (e.g. for 'C:C' or 'A2:H10').
    let colWidths: { colIndex: number; width: number }[] | null = null;
    if (includeColumnWidths && r.columnCount <= 100) {
      r.load("columnIndex");
      const cols = Array.from({ length: r.columnCount }, (_, i) => {
        const c = r.getColumn(i);
        c.format.load("columnWidth");
        return c;
      });
      await ctx.sync();
      colWidths = cols.map((c, i) => ({ colIndex: r.columnIndex + i, width: c.format.columnWidth }));
    }

    // For whole-row/whole-column or huge ranges, shrink to the sheet's used range so snapshots don't get skipped.
    let snapAddress = stripSheet(r.address);
    if (r.cellCount > MAX_PROPS_SNAPSHOT_CELLS) {
      const used = ws.getUsedRangeOrNullObject(true);
      const inter = r.getIntersectionOrNullObject(used);
      inter.load(["cellCount", "address"]);
      await ctx.sync();
      if (!inter.isNullObject && inter.cellCount > 0) {
        r = inter;
        snapAddress = stripSheet(inter.address);
      }
    }

    const sheet = ws.name;
    if (r.cellCount > MAX_SNAPSHOT_CELLS) {
      if (!colWidths) return null;
      return async () => {
        await Excel.run(async (ctx2) => {
          const ws2 = ctx2.workbook.worksheets.getItem(sheet);
          for (const cw of colWidths!) ws2.getRangeByIndexes(0, cw.colIndex, 1, 1).format.columnWidth = cw.width;
          await ctx2.sync();
        });
      };
    }

    const loadFields = includeContent ? ["formulas", "numberFormat"] : ["numberFormat"];
    r.load(loadFields);
    let propsResult: OfficeExtension.ClientResult<Excel.CellProperties[][]> | null = null;
    if (r.cellCount <= MAX_PROPS_SNAPSHOT_CELLS) propsResult = r.getCellProperties(PROPS_LOAD);
    try {
      await ctx.sync();
    } catch {
      propsResult = null;
      r.load(loadFields);
      await ctx.sync();
    }

    const formulas = includeContent ? r.formulas : null;
    const numberFormat = r.numberFormat;
    const props = propsResult ? propsResult.value.map((row) => row.map(sanitizeProps)) : null;

    return async () => {
      const errors: string[] = [];
      const step = async (label: string, fn: (rg: Excel.Range) => void) => {
        try {
          await Excel.run(async (ctx2) => {
            fn(ctx2.workbook.worksheets.getItem(sheet).getRange(snapAddress));
            await ctx2.sync();
          });
        } catch (e) {
          errors.push(`${label}: ${(e as Error).message}`);
        }
      };

      if (includeContent && formulas) {
        await step("取消合并", (rg) => rg.unmerge());
        await step("还原内容", (rg) => (rg.formulas = formulas));
      }
      if (props) {
        // Clear all formats first so white header fonts / fills / borders reset cleanly back to defaults.
        await step("清除临时格式", (rg) => rg.clear("Formats"));
        await step("还原数字格式", (rg) => (rg.numberFormat = numberFormat));
        await step("还原格式", (rg) => rg.setCellProperties(props));
      } else {
        await step("还原数字格式", (rg) => (rg.numberFormat = numberFormat));
      }
      if (colWidths) {
        try {
          await Excel.run(async (ctx2) => {
            const ws2 = ctx2.workbook.worksheets.getItem(sheet);
            for (const cw of colWidths!) ws2.getRangeByIndexes(0, cw.colIndex, 1, 1).format.columnWidth = cw.width;
            await ctx2.sync();
          });
        } catch (e) {
          errors.push(`还原列宽: ${(e as Error).message}`);
        }
      }
      if (errors.length) throw new Error(`${sheet}!${snapAddress} ${errors.join("; ")}`);
    };
  });
}

export async function pushSnapshot(
  tctx: ToolContext,
  sheet: string | undefined,
  address: string,
  opts?: SnapshotOptions
) {
  // Sheets created in this turn are simply deleted on undo; no need to snapshot them.
  if (sheet && tctx.createdSheets?.has(sheet)) return;
  const op = await snapshotRange(sheet, address, opts);
  if (op) tctx.undo.push(op);
}

/* --------------------------- declarations -------------------------- */

const S = (description: string) => ({ type: "STRING", description });
const B = (description: string) => ({ type: "BOOLEAN", description });
const N = (description: string) => ({ type: "NUMBER", description });
const SHEET = S("表名，省略为当前表");

export const TOOL_DECLARATIONS: FunctionDeclaration[] = [
  {
    name: "get_workbook_info",
    description: "获取各工作表名称、已用范围、行列数、表/图数量及定义名称。",
    parameters: { type: "OBJECT", properties: {} },
  },
  {
    name: "read_range",
    description: "读区域计算值(values)。默认不返回公式，仅需查/改公式时传 include_formulas=true。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        address: S("A1地址，如 'A1:F50' 或 'Sheet2!B2:D10'"),
        include_formulas: B("返回公式源码，默认false"),
        include_number_format: B("返回数字格式，默认false"),
      },
      required: ["address"],
    },
  },
  {
    name: "get_selection",
    description: "获取当前选区地址和内容。",
    parameters: { type: "OBJECT", properties: {} },
  },
  {
    name: "write_range",
    description: "从 start_cell 写二维数组。'=' 开头为公式(英文函数名和逗号)。返回计算结果和错误。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        start_cell: S("左上角单元格，如 'B2'"),
        values: { type: "ARRAY", description: "二维数组(行×列)", items: { type: "ARRAY", items: { type: "STRING" } } },
      },
      required: ["start_cell", "values"],
    },
  },
  {
    name: "clear_range",
    description: "清除区域内容/格式/全部。可用逗号分隔多个区域一次清除，如 'A56:B56,D56'。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        address: S("A1地址，支持逗号分隔多区域"),
        what: { type: "STRING", enum: ["contents", "formats", "all"], description: "默认contents" },
      },
      required: ["address"],
    },
  },
  {
    name: "format_range",
    description: "设置区域格式(仅传需修改项)。改整列宽传 'C:C' + column_width 或 autofit_columns。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        address: S("A1地址"),
        bold: B("粗体"),
        italic: B("斜体"),
        font_color: S("字体色 '#FF0000'"),
        font_size: N("字号"),
        fill_color: S("填充色 '#FFF2CC' 或 'none'"),
        number_format: S("数字格式如 '#,##0.00'"),
        horizontal_alignment: { type: "STRING", enum: ["Left", "Center", "Right", "General"] },
        wrap_text: B("自动换行"),
        borders: { type: "STRING", enum: ["all", "outline", "none"] },
        merge: B("合并/取消合并"),
        autofit_columns: B("自适应列宽"),
        column_width: N("列宽(磅)"),
      },
      required: ["address"],
    },
  },
  {
    name: "get_data_validation",
    description: "读取区域的数据验证(下拉菜单)规则和引用公式。",
    parameters: {
      type: "OBJECT",
      properties: { sheet: SHEET, address: S("A1地址") },
      required: ["address"],
    },
  },
  {
    name: "set_data_validation",
    description:
      "设置或清除下拉菜单(列表数据验证)。source 可为引用公式(如 \"='参数'!$E$5:$E$11\" 或 \"=INDIRECT(\\\"'参数'!$E$5:$E$11\\\")\")或逗号分隔文本(如 \"是,否\")。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        address: S("目标区域，如 'N5:N304'"),
        source: S("下拉来源公式或逗号分隔选项"),
        clear: B("true 清除数据验证"),
      },
      required: ["address"],
    },
  },
  {
    name: "insert_cells",
    description: "插入空白单元格/行('5:7')/列('C:C')。",
    parameters: {
      type: "OBJECT",
      properties: { sheet: SHEET, address: S("A1地址"), shift: { type: "STRING", enum: ["down", "right"] } },
      required: ["address", "shift"],
    },
  },
  {
    name: "delete_cells",
    description: "删除单元格/行/列。",
    parameters: {
      type: "OBJECT",
      properties: { sheet: SHEET, address: S("A1地址"), shift: { type: "STRING", enum: ["up", "left"] } },
      required: ["address", "shift"],
    },
  },
  {
    name: "add_sheet",
    description: "新建工作表。",
    parameters: {
      type: "OBJECT",
      properties: { name: S("表名"), activate: B("是否激活，默认true") },
      required: ["name"],
    },
  },
  {
    name: "rename_sheet",
    description: "重命名工作表。",
    parameters: {
      type: "OBJECT",
      properties: { sheet: S("原表名"), new_name: S("新表名") },
      required: ["sheet", "new_name"],
    },
  },
  {
    name: "create_table",
    description: "将区域转为 Excel 表格(注意：超级表会把表头公式转为纯文本，原表表头含公式时请优先用 copy_to_new_sheet)。",
    parameters: {
      type: "OBJECT",
      properties: { sheet: SHEET, address: S("数据区域"), has_headers: B("含表头，默认true"), name: S("表名"), style: S("样式") },
      required: ["address"],
    },
  },
  {
    name: "copy_to_new_sheet",
    description: "将指定区域(省略 address 则用当前选区)按计算值复制到自动新建的工作表(不改动原表)，可选直接整理为带表头样式的表格。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        address: S("源区域，省略则使用当前选区"),
        new_sheet_name: S("新表名，默认 '结算汇总'，重名自动加序号"),
        as_table: B("是否整理为带表头样式的表格，默认 true"),
        style: S("表格样式，默认 'TableStyleMedium2'"),
      },
    },
  },
  {
    name: "create_chart",
    description: "基于数据区域建图表。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        data_address: S("数据区域"),
        chart_type: S("如 ColumnClustered, Line, Pie, BarClustered, Area, XYScatter"),
        title: S("标题"),
        anchor_cell: S("放置单元格如 'H2'"),
        series_by: { type: "STRING", enum: ["auto", "columns", "rows"] },
      },
      required: ["data_address", "chart_type"],
    },
  },
  {
    name: "sort_range",
    description: "按列排序区域。",
    parameters: {
      type: "OBJECT",
      properties: {
        sheet: SHEET,
        address: S("区域"),
        column_index: N("0基列索引"),
        ascending: B("升序，默认true"),
        has_headers: B("含表头，默认true"),
      },
      required: ["address", "column_index"],
    },
  },
  {
    name: "find_in_workbook",
    description: "全工作簿搜索文本。",
    parameters: {
      type: "OBJECT",
      properties: { text: S("搜索文本"), match_case: B("区分大小写"), complete_match: B("完全匹配") },
      required: ["text"],
    },
  },
  {
    name: "select_range",
    description: "选中并跳转到指定区域。",
    parameters: {
      type: "OBJECT",
      properties: { sheet: SHEET, address: S("A1地址") },
      required: ["address"],
    },
  },
];

export const WRITE_TOOLS = new Set([
  "write_range",
  "clear_range",
  "format_range",
  "set_data_validation",
  "insert_cells",
  "delete_cells",
  "add_sheet",
  "rename_sheet",
  "create_table",
  "copy_to_new_sheet",
  "create_chart",
  "sort_range",
]);

/** Pure terminal actions: when all calls in a step are in this set and succeed, we can skip the final summary API call. */
export const TERMINAL_WRITE_TOOLS = new Set([
  "format_range",
  "set_data_validation",
  "clear_range",
  "sort_range",
  "rename_sheet",
  "create_table",
  "copy_to_new_sheet",
  "create_chart",
  "select_range",
]);

export const TOOL_LABELS: Record<string, string> = {
  get_workbook_info: "查看工作簿结构",
  read_range: "读取区域",
  get_selection: "读取选区",
  write_range: "写入单元格",
  clear_range: "清除区域",
  format_range: "设置格式",
  get_data_validation: "查看下拉验证",
  set_data_validation: "设置下拉验证",
  insert_cells: "插入单元格",
  delete_cells: "删除单元格",
  add_sheet: "新建工作表",
  rename_sheet: "重命名工作表",
  create_table: "创建表格",
  copy_to_new_sheet: "复制到新表并整理",
  create_chart: "创建图表",
  sort_range: "排序",
  find_in_workbook: "搜索",
  select_range: "跳转到区域",
};

/* ---------------------------- executors ---------------------------- */

type Args = Record<string, unknown>;

async function readRangeData(
  sheetName: string | undefined,
  address: string,
  includeFormat: boolean,
  includeFormulas: boolean
) {
  return Excel.run(async (ctx) => {
    const ws = getSheet(ctx, sheetName);
    let r = ws.getRange(address);
    r.load(["rowCount", "columnCount", "address"]);
    await ctx.sync();
    const fullAddress = r.address;
    const totalRows = r.rowCount;
    const cols = r.columnCount;
    let truncated: string | undefined;
    if (totalRows * cols > MAX_READ_CELLS) {
      const rowsAllowed = Math.max(1, Math.floor(MAX_READ_CELLS / cols));
      const colsAllowed = Math.min(cols, MAX_READ_CELLS);
      r = r.getCell(0, 0).getResizedRange(rowsAllowed - 1, colsAllowed - 1);
      truncated = `区域共 ${totalRows} 行 × ${cols} 列，仅返回前 ${rowsAllowed} 行${colsAllowed < cols ? `、前 ${colsAllowed} 列` : ""}。请分段读取剩余部分。`;
    }
    const props: string[] = ["values", "address", "rowIndex", "columnIndex"];
    if (includeFormulas) props.push("formulas");
    if (includeFormat) props.push("numberFormat");
    r.load(props);
    await ctx.sync();

    const out: Record<string, unknown> = {
      address: fullAddress,
      returned_address: r.address,
      values: r.values.map((row) => row.map(trimValue)),
    };
    if (includeFormulas) {
      const formulas: Record<string, string> = {};
      r.formulas.forEach((row, i) =>
        row.forEach((f, j) => {
          if (typeof f === "string" && f.startsWith("=")) formulas[cellName(r.rowIndex + i, r.columnIndex + j)] = f;
        })
      );
      if (Object.keys(formulas).length) out.formulas = formulas;
    }
    if (includeFormat) out.number_format = r.numberFormat;
    if (truncated) out.note = truncated;
    return out;
  });
}

async function getWorkbookInfo() {
  return Excel.run(async (ctx) => {
    const sheets = ctx.workbook.worksheets;
    sheets.load("items/name,items/visibility,items/position");
    const active = sheets.getActiveWorksheet();
    active.load("name");
    const sel = ctx.workbook.getSelectedRange();
    sel.load("address");
    const names = ctx.workbook.names;
    names.load("items/name,items/formula");
    await ctx.sync();

    const used = sheets.items.map((ws) => {
      const u = ws.getUsedRangeOrNullObject(true);
      u.load("address,rowCount,columnCount");
      ws.tables.load("items/name");
      ws.charts.load("items/name");
      return u;
    });
    await ctx.sync();

    return {
      active_sheet: active.name,
      selection: sel.address,
      sheets: sheets.items.map((ws, i) => {
        const u = used[i];
        return {
          name: ws.name,
          visibility: ws.visibility,
          used_range: u.isNullObject ? null : stripSheet(u.address),
          rows: u.isNullObject ? 0 : u.rowCount,
          columns: u.isNullObject ? 0 : u.columnCount,
          tables: ws.tables.items.map((t) => t.name),
          charts: ws.charts.items.length,
        };
      }),
      defined_names: names.items.slice(0, 50).map((n) => ({ name: n.name, refers_to: n.formula })),
    };
  });
}

async function writeRange(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const { sheet, address: start } = splitAddress(str(a.sheet), String(a.start_cell ?? "A1"));
  const raw = (a.values as unknown[][]) ?? [];
  if (!Array.isArray(raw) || !raw.length) throw new Error("values 不能为空");
  const cols = Math.max(...raw.map((r) => (Array.isArray(r) ? r.length : 1)));
  const matrix = raw.map((r) => {
    const row = (Array.isArray(r) ? r : [r]).map((v) => (v === null || v === undefined ? "" : String(v)));
    while (row.length < cols) row.push("");
    return row;
  });
  if (matrix.length * cols > MAX_WRITE_CELLS) throw new Error(`一次最多写入 ${MAX_WRITE_CELLS} 个单元格，请分批写入`);

  // Resolve target address first, then snapshot it for undo.
  const target = await Excel.run(async (ctx) => {
    const ws = getSheet(ctx, sheet);
    ws.load("name");
    const r = ws.getRange(start).getCell(0, 0).getResizedRange(matrix.length - 1, cols - 1);
    r.load("address");
    await ctx.sync();
    return { sheet: ws.name, address: stripSheet(r.address) };
  });
  await pushSnapshot(tctx, target.sheet, target.address);

  const result = await Excel.run(async (ctx) => {
    const r = ctx.workbook.worksheets.getItem(target.sheet).getRange(target.address);
    r.formulas = matrix;
    await ctx.sync();
    r.load(["values", "valueTypes", "rowIndex", "columnIndex"]);
    await ctx.sync();
    const errors: Record<string, unknown>[] = [];
    const computed: Record<string, unknown> = {};
    let n = 0;
    r.values.forEach((row, i) =>
      row.forEach((v, j) => {
        const name = cellName(r.rowIndex + i, r.columnIndex + j);
        const f = matrix[i][j];
        if (r.valueTypes[i][j] === "Error" && errors.length < 30) errors.push({ cell: name, value: v, formula: f });
        else if (f.startsWith("=") && n < 60) {
          computed[name] = trimValue(v);
          n++;
        }
      })
    );
    return { errors, computed };
  });

  return {
    response: {
      written: `${target.sheet}!${target.address}`,
      formula_results_sample: result.computed,
      ...(result.errors.length ? { errors: result.errors, hint: "存在错误值，请检查并修正公式。" } : {}),
    },
    changed: [target],
  };
}

async function resolveTarget(a: Args): Promise<ChangedRange> {
  const { sheet, address } = splitAddress(str(a.sheet), String(a.address ?? a.data_address ?? ""));
  if (!address) throw new Error("缺少 address");
  return Excel.run(async (ctx) => {
    const ws = getSheet(ctx, sheet);
    ws.load("name");
    const r = ws.getRange(address);
    r.load("address");
    await ctx.sync();
    return { sheet: ws.name, address: stripSheet(r.address) };
  });
}

const BORDER_EDGES_OUTLINE = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"] as const;
const BORDER_EDGES_ALL = [...BORDER_EDGES_OUTLINE, "InsideHorizontal", "InsideVertical"] as const;

async function formatRange(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const t = await resolveTarget(a);
  await pushSnapshot(tctx, t.sheet, t.address, {
    includeContent: false,
    includeColumnWidths: typeof a.column_width === "number" || a.autofit_columns === true,
  });
  await Excel.run(async (ctx) => {
    const r = ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address);
    const f = r.format;
    if (typeof a.bold === "boolean") f.font.bold = a.bold;
    if (typeof a.italic === "boolean") f.font.italic = a.italic;
    if (str(a.font_color)) f.font.color = str(a.font_color)!;
    if (typeof a.font_size === "number") f.font.size = a.font_size;
    if (str(a.fill_color)) {
      if (str(a.fill_color)!.toLowerCase() === "none") f.fill.clear();
      else f.fill.color = str(a.fill_color)!;
    }
    if (str(a.number_format)) r.numberFormat = [[str(a.number_format)!]];
    if (str(a.horizontal_alignment)) f.horizontalAlignment = str(a.horizontal_alignment) as Excel.HorizontalAlignment;
    if (typeof a.wrap_text === "boolean") f.wrapText = a.wrap_text;
    if (str(a.borders)) {
      const mode = str(a.borders);
      if (mode === "none") {
        BORDER_EDGES_ALL.forEach((e) => (f.borders.getItem(e).style = "None"));
      } else {
        (mode === "all" ? BORDER_EDGES_ALL : BORDER_EDGES_OUTLINE).forEach((e) => {
          const b = f.borders.getItem(e);
          b.style = "Continuous";
          b.color = "#000000";
        });
      }
    }
    if (a.merge === true) r.merge(false);
    if (a.merge === false) r.unmerge();
    if (typeof a.column_width === "number") f.columnWidth = a.column_width;
    if (a.autofit_columns) f.autofitColumns();
    await ctx.sync();
  });
  if (a.merge === true) {
    tctx.undo.push(async () =>
      Excel.run(async (ctx) => {
        ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).unmerge();
        await ctx.sync();
      })
    );
  }
  return { response: { formatted: `${t.sheet}!${t.address}` }, changed: [t] };
}

async function clearRange(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const rawAddr = String(a.address ?? "").trim();
  if (!rawAddr) throw new Error("缺少 address");
  const parts = rawAddr.split(",").map((s) => s.trim()).filter(Boolean);
  const targets: ChangedRange[] = [];
  for (const part of parts) {
    const t = await resolveTarget({ sheet: a.sheet, address: part });
    await pushSnapshot(tctx, t.sheet, t.address);
    targets.push(t);
  }
  const what = str(a.what) ?? "contents";
  const applyTo = what === "all" ? "All" : what === "formats" ? "Formats" : "Contents";
  await Excel.run(async (ctx) => {
    for (const t of targets) {
      ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).clear(applyTo as Excel.ClearApplyTo);
    }
    await ctx.sync();
  });
  return {
    response: { cleared: targets.map((t) => `${t.sheet}!${t.address}`), what },
    changed: targets,
  };
}

async function insertCells(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const t = await resolveTarget(a);
  const down = str(a.shift) !== "right";
  await Excel.run(async (ctx) => {
    ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).insert(down ? "Down" : "Right");
    await ctx.sync();
  });
  tctx.undo.push(async () =>
    Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).delete(down ? "Up" : "Left");
      await ctx.sync();
    })
  );
  return { response: { inserted: `${t.sheet}!${t.address}`, shift: down ? "down" : "right" }, changed: [t] };
}

async function deleteCells(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const t = await resolveTarget(a);
  const up = str(a.shift) !== "left";
  const restore = await snapshotRange(t.sheet, t.address);
  await Excel.run(async (ctx) => {
    ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).delete(up ? "Up" : "Left");
    await ctx.sync();
  });
  tctx.undo.push(async () => {
    await Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).insert(up ? "Down" : "Right");
      await ctx.sync();
    });
    if (restore) await restore();
  });
  return { response: { deleted: `${t.sheet}!${t.address}` } };
}

async function addSheet(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const name = str(a.name);
  if (!name) throw new Error("缺少 name");
  await Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.add(name);
    if (a.activate !== false) ws.activate();
    await ctx.sync();
  });
  tctx.createdSheets ??= new Set();
  tctx.createdSheets.add(name);
  tctx.undo.push(async () =>
    Excel.run(async (ctx) => {
      const ws = ctx.workbook.worksheets.getItem(name);
      const sheets = ctx.workbook.worksheets;
      sheets.load("items/name,items/visibility");
      await ctx.sync();
      const other = sheets.items.find((s) => s.name !== name && s.visibility === "Visible");
      if (other) other.activate();
      ws.delete();
      await ctx.sync();
    })
  );
  return { response: { added_sheet: name } };
}

async function renameSheet(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const oldName = str(a.sheet)!;
  const newName = str(a.new_name)!;
  await Excel.run(async (ctx) => {
    ctx.workbook.worksheets.getItem(oldName).name = newName;
    await ctx.sync();
  });
  tctx.undo.push(async () =>
    Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(newName).name = oldName;
      await ctx.sync();
    })
  );
  return { response: { renamed: { from: oldName, to: newName } } };
}

async function createTable(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const t = await resolveTarget(a);
  await pushSnapshot(tctx, t.sheet, t.address);
  const tableName = await Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItem(t.sheet);
    const table = ws.tables.add(t.address, a.has_headers !== false);
    if (str(a.name)) table.name = str(a.name)!;
    if (str(a.style)) table.style = str(a.style)!;
    table.load("name");
    await ctx.sync();
    return table.name;
  });
  // Undo order is reversed: convert table back to a range first, then the snapshot restores formatting.
  tctx.undo.push(async () =>
    Excel.run(async (ctx) => {
      ctx.workbook.tables.getItem(tableName).convertToRange();
      await ctx.sync();
    })
  );
  return { response: { table: tableName, range: `${t.sheet}!${t.address}` }, changed: [t] };
}

async function createChart(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const t = await resolveTarget(a);
  const chartName = `GeminiChart_${Date.now()}`;
  const seriesBy = str(a.series_by) === "rows" ? "Rows" : str(a.series_by) === "columns" ? "Columns" : "Auto";
  await Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItem(t.sheet);
    const chart = ws.charts.add(
      (str(a.chart_type) ?? "ColumnClustered") as Excel.ChartType,
      ws.getRange(t.address),
      seriesBy as Excel.ChartSeriesBy
    );
    chart.name = chartName;
    if (str(a.title)) chart.title.text = str(a.title)!;
    if (str(a.anchor_cell)) chart.setPosition(str(a.anchor_cell)!);
    await ctx.sync();
  });
  tctx.undo.push(async () =>
    Excel.run(async (ctx) => {
      ctx.workbook.worksheets.getItem(t.sheet).charts.getItem(chartName).delete();
      await ctx.sync();
    })
  );
  return { response: { chart: chartName, data: `${t.sheet}!${t.address}` } };
}

async function sortRange(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const t = await resolveTarget(a);
  await pushSnapshot(tctx, t.sheet, t.address);
  await Excel.run(async (ctx) => {
    ctx.workbook.worksheets
      .getItem(t.sheet)
      .getRange(t.address)
      .sort.apply([{ key: Number(a.column_index ?? 0), ascending: a.ascending !== false }], false, a.has_headers !== false);
    await ctx.sync();
  });
  return { response: { sorted: `${t.sheet}!${t.address}` }, changed: [t] };
}

async function findInWorkbook(a: Args): Promise<ToolResult> {
  const text = String(a.text ?? "");
  return Excel.run(async (ctx) => {
    const sheets = ctx.workbook.worksheets;
    sheets.load("items/name");
    await ctx.sync();
    const found = sheets.items.map((ws) => {
      const f = ws.findAllOrNullObject(text, {
        completeMatch: a.complete_match === true,
        matchCase: a.match_case === true,
      });
      f.load("address,cellCount");
      return f;
    });
    await ctx.sync();
    const matches: { sheet: string; cells: string; count: number }[] = [];
    found.forEach((f, i) => {
      if (!f.isNullObject) {
        const addr = f.address.split(",").map(stripSheet).join(",");
        matches.push({
          sheet: sheets.items[i].name,
          count: f.cellCount,
          cells: addr.length > 1500 ? addr.slice(0, 1500) + "…" : addr,
        });
      }
    });
    return { response: { text, matches } };
  });
}

async function selectRange(a: Args): Promise<ToolResult> {
  const t = await resolveTarget(a);
  await selectAddress(t.sheet, t.address);
  return { response: { selected: `${t.sheet}!${t.address}` } };
}

async function getDataValidation(a: Args): Promise<ToolResult> {
  const t = await resolveTarget(a);
  const info = await Excel.run(async (ctx) => {
    const r = ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address);
    const dv = r.dataValidation;
    dv.load(["type", "rule", "ignoreBlanks"]);
    await ctx.sync();
    return { address: `${t.sheet}!${t.address}`, type: dv.type, rule: dv.rule, ignoreBlanks: dv.ignoreBlanks };
  });
  return { response: info };
}

async function setDataValidation(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const t = await resolveTarget(a);
  const prev = await Excel.run(async (ctx) => {
    const dv = ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).dataValidation;
    dv.load(["type", "rule"]);
    await ctx.sync();
    return { type: dv.type, rule: dv.rule ? JSON.parse(JSON.stringify(dv.rule)) : null };
  });
  const doClear = a.clear === true;
  const source = str(a.source);
  if (!doClear && !source) throw new Error("缺少 source（下拉来源）或 clear=true");

  await Excel.run(async (ctx) => {
    const dv = ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).dataValidation;
    if (doClear) {
      dv.clear();
    } else {
      dv.rule = { list: { inCellDropDown: true, source: source! } };
    }
    await ctx.sync();
  });

  tctx.undo.push(async () => {
    await Excel.run(async (ctx) => {
      const dv = ctx.workbook.worksheets.getItem(t.sheet).getRange(t.address).dataValidation;
      if (!prev.rule || prev.type === "None" || prev.type === "MixedCriteria") dv.clear();
      else dv.rule = prev.rule;
      await ctx.sync();
    });
  });
  return {
    response: { [doClear ? "cleared_validation" : "set_validation"]: `${t.sheet}!${t.address}`, source: source ?? null },
    changed: [t],
  };
}

export async function selectAddress(sheet: string, address: string) {
  await Excel.run(async (ctx) => {
    const ws = ctx.workbook.worksheets.getItem(sheet);
    ws.activate();
    ws.getRange(address).select();
    await ctx.sync();
  });
}

export async function getSelectionInfo(maxCells = 200, includeFormulas = false) {
  return Excel.run(async (ctx) => {
    const r = ctx.workbook.getSelectedRange();
    r.load("address,cellCount");
    const ws = ctx.workbook.worksheets.getActiveWorksheet();
    ws.load("name");
    await ctx.sync();
    const out: Record<string, unknown> = { active_sheet: ws.name, selection: r.address, cell_count: r.cellCount };
    if (r.cellCount <= maxCells) {
      r.load(includeFormulas ? ["values", "formulas"] : ["values"]);
      await ctx.sync();
      out.values = r.values.map((row) => row.map(trimValue));
      if (includeFormulas && r.formulas.some((row) => row.some((f) => typeof f === "string" && f.startsWith("="))))
        out.formulas = r.formulas;
    }
    return out;
  });
}

/** Copies a range (or current selection) by values + number formats into a brand-new sheet without touching the source. */
export async function copyToNewSheet(a: Args, tctx: ToolContext): Promise<ToolResult> {
  const baseName = str(a.new_sheet_name) ?? "结算汇总";
  const asTable = a.as_table !== false;
  const style = str(a.style) ?? "TableStyleMedium2";
  const rawAddr = str(a.address);
  const explicit = rawAddr ? splitAddress(str(a.sheet), rawAddr) : null;

  const res = await Excel.run(async (ctx) => {
    const sheets = ctx.workbook.worksheets;
    sheets.load("items/name");
    const active = sheets.getActiveWorksheet();
    active.load("name");
    const srcSheet = explicit?.sheet ? sheets.getItem(explicit.sheet) : active;
    srcSheet.load("name");
    const src = explicit ? srcSheet.getRange(explicit.address) : ctx.workbook.getSelectedRange();
    src.load(["address", "rowCount", "columnCount", "cellCount"]);
    await ctx.sync();

    if (src.cellCount < 2) throw new Error("请先在工作表中选中至少包含表头和数据的区域。");

    // Pick a unique sheet name (结算汇总, 结算汇总_2, ...).
    const existing = new Set(sheets.items.map((s) => s.name));
    let targetName = baseName;
    let idx = 2;
    while (existing.has(targetName)) targetName = `${baseName}_${idx++}`;

    const dstSheet = sheets.add(targetName);
    const dst = dstSheet.getRangeByIndexes(0, 0, src.rowCount, src.columnCount);
    dst.copyFrom(src, "Values");
    if (src.cellCount <= 20000) {
      src.load("numberFormat");
      await ctx.sync();
      dst.numberFormat = src.numberFormat;
    }

    let tableName: string | null = null;
    if (asTable) {
      const tbl = dstSheet.tables.add(dst, true);
      tbl.style = style;
      tbl.load("name");
      await ctx.sync();
      tableName = tbl.name;
    }
    dst.format.autofitColumns();
    dstSheet.freezePanes.freezeRows(1);
    dstSheet.activate();
    dst.select();
    dst.load("address");
    await ctx.sync();

    return {
      sourceSheet: srcSheet.name,
      sourceAddress: stripSheet(src.address),
      newSheet: targetName,
      newAddress: stripSheet(dst.address),
      rows: src.rowCount,
      cols: src.columnCount,
      tableName,
    };
  });

  tctx.createdSheets ??= new Set();
  tctx.createdSheets.add(res.newSheet);
  tctx.undo.push(async () =>
    Excel.run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      const orig = sheets.getItemOrNullObject(res.sourceSheet);
      const ws = sheets.getItemOrNullObject(res.newSheet);
      await ctx.sync();
      if (!orig.isNullObject) orig.activate();
      if (!ws.isNullObject) ws.delete();
      await ctx.sync();
    })
  );

  return {
    response: {
      source: `${res.sourceSheet}!${res.sourceAddress}`,
      new_sheet: res.newSheet,
      range: `${res.newSheet}!${res.newAddress}`,
      rows: res.rows,
      columns: res.cols,
      ...(res.tableName ? { table: res.tableName } : {}),
    },
    changed: [{ sheet: res.newSheet, address: res.newAddress }],
  };
}

export async function executeTool(name: string, args: Args, tctx: ToolContext): Promise<ToolResult> {
  switch (name) {
    case "get_workbook_info":
      return { response: await getWorkbookInfo() };
    case "read_range": {
      const { sheet, address } = splitAddress(str(args.sheet), String(args.address ?? ""));
      return {
        response: await readRangeData(sheet, address, args.include_number_format === true, args.include_formulas === true),
      };
    }
    case "get_selection":
      return { response: await getSelectionInfo(MAX_READ_CELLS, true) };
    case "write_range":
      return writeRange(args, tctx);
    case "clear_range":
      return clearRange(args, tctx);
    case "format_range":
      return formatRange(args, tctx);
    case "get_data_validation":
      return getDataValidation(args);
    case "set_data_validation":
      return setDataValidation(args, tctx);
    case "insert_cells":
      return insertCells(args, tctx);
    case "delete_cells":
      return deleteCells(args, tctx);
    case "add_sheet":
      return addSheet(args, tctx);
    case "rename_sheet":
      return renameSheet(args, tctx);
    case "create_table":
      return createTable(args, tctx);
    case "copy_to_new_sheet":
      return copyToNewSheet(args, tctx);
    case "create_chart":
      return createChart(args, tctx);
    case "sort_range":
      return sortRange(args, tctx);
    case "find_in_workbook":
      return findInWorkbook(args);
    case "select_range":
      return selectRange(args);
    default:
      throw new Error(`未知工具: ${name}`);
  }
}
