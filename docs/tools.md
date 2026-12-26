# DeskCap 工具参考（WPS 表格垂直版）

协议：MCP over stdio（JSON-RPC 2.0）。`initialize` 支持 `2025-06-18`、`2025-03-26`、`2024-11-05`（未识别的版本回落到 `2025-06-18`）；`tools/list` 返回 **20 个工具**（0.2 新增 11 个，见第 10–20 节；第 5、7、9 节为 0.2 扩展后的参数）；`tools/call` 返回 `{ content: [...], structuredContent: {...}, isError: boolean }`。

通用约定：

- `workbook`（string，可选）：已打开工作簿的名称或完整路径；省略时使用 `ActiveWorkbook`。找不到返回 `WORKBOOK_NOT_FOUND`；没有打开的工作簿返回 `NO_WORKBOOK`。
- `sheet`（string，可选）：工作表名称；省略时使用 `ActiveSheet`（再退到第 1 个工作表）。找不到返回 `SHEET_NOT_FOUND`。
- `range` / `source_range` / `anchor_cell`：A1 记号，大小写不敏感，允许 `$` 绝对引用，例如 `"b2"`、`"$A$1:$E$10"`；先规整再交给 COM（`" a1:c3 "` → `"A1:C3"`）。单格参数（`anchor_cell`）只接受单格；含换行/控制字符或越界（最大 `XFD1048576`）会被参数校验拒绝。
- 所有写工具的 `dry_run` 默认 `true`。`dry_run:true` 时绝不改内存里的工作簿，也绝不写盘。
- 真实写操作的成功结果都带 `applied: true`、`dryRun: false`；除 `wps_export_pdf` 外，修改工作簿的操作还带 `backup`（备份文件的绝对路径）。
- 路径参数（`wps_open_workbook.path`、`wps_save_workbook.path`、`wps_export_pdf.output_path`、`wps_review_pdf.pdf_path`）在 Node 层解析：相对路径 → `DESKCAP_WORKSPACE`（无则进程当前目录）；`~` 展开到用户主目录；打开允许 `.xlsx/.xlsm/.xls/.et`，保存必须是 `.xlsx`，导出/回看必须是 `.pdf`。输出目标已存在时默认拒绝，除非 `overwrite:true`。受保护系统目录（Windows、Program Files、ProgramData 等）一律拒绝；`wps_review_pdf` 可读取任意已存在的用户 PDF。
- 写入/读取上限：`wps_write_range` 每次最多 4,000 格；`wps_read_range` 最多返回 4,000 格并自动截断。
- `layout`（PDF 页面设置）：仅允许 `paper_size`（A4/A3/A5/Letter/Legal）、`orientation`（portrait/landscape）、`margins`（`top/bottom/left/right/header/footer`，厘米，0–10）、`zoom`（10–400）与 `fit_to_width`/`fit_to_height`（1–20，二者不能与 `zoom` 同用），以及 `print_area`、`print_title_rows`（如 `"1:1"`）、`print_title_columns`（如 `"A:A"`）、`center_horizontally`、`center_vertically`、`print_gridlines`、`print_headings`、`row_page_breaks`（最多 20 个行号，`[]` 清空）。后四类工作表级设置只有导出单个 `sheet` 时才能用。

---

## 1. `wps_status`（只读）

检查当前连接的 WPS 会话、连接模式、已打开工作簿/工作表与已用区域。安全、无副作用，建议首先调用。

参数：无（空对象 `{}`）。

返回示例（节选）：

```json
{
  "platform": "win32",
  "app": { "name": "Microsoft Excel", "version": "12.0", "mode": "dedicated-hidden" },
  "active_workbook": "销售看板.xlsx",
  "workbook_count": 1,
  "workbooks": [
    {
      "name": "销售看板.xlsx",
      "path": "D:\\work\\销售看板.xlsx",
      "saved": true,
      "active": true,
      "sheets": [{ "name": "销售看板", "used_range": "A1:J14", "rows": 14, "columns": 10 }]
    }
  ]
}
```

`app.mode`：`dedicated-hidden` 表示 DeskCap 自建的隐藏实例；`attached-existing` 表示附着到你已打开的 WPS。

---

## 2. `wps_read_range`（只读）

读取区域的值和公式；省略 `range` 时读取工作表的 `UsedRange`。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `workbook` / `sheet` | string | — | 见通用约定 |
| `range` | string | 已用区域 | A1 区域 |
| `max_rows` | integer 1–400 | 200 | 最多返回行数 |
| `max_cols` | integer 1–60 | 30 | 最多返回列数 |
| `include_formulas` | boolean | `true` | 是否同时返回公式表（`formulas`） |

超过上限时自动截断（总格数不超过 4,000），并在结果中如实标注：

```json
{
  "workbook": "销售看板.xlsx",
  "sheet": "销售看板",
  "range": "A1:G14",
  "requested_range": "A1:G14",
  "row_count": 14,
  "column_count": 7,
  "total_rows": 14,
  "total_columns": 7,
  "truncated_rows": false,
  "truncated_columns": false,
  "values": [["产品", "区域", "..."], ["云端套件", "华东", "..."]],
  "formulas": [["产品", "区域", "..."], ["云端套件", "华东", "=C2*D2", "..."]]
}
```

- `values` 是计算结果值（数字/字符串/布尔/null）；空单元格为 `null` 或 `""`。
- `formulas` 是对应位置的公式字符串（非公式单元格为原值）；跨表公式、数组公式等由 WPS 以自身格式返回。

---

## 3. `wps_new_workbook`

在当前 WPS 会话里新建一个**未保存**的工作簿，可命名第一个工作表。不写盘。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `sheet_name` | string | — | 首个工作表名称（给定时尝试重命名，非法名称返回 `INVALID_SHEET_NAME`） |
| `dry_run` | boolean | `true` | `true` 只返回预览 |

```json
// dry_run:true
{ "dryRun": true, "applied": false, "would_create": { "sheet_name": "销售看板" }, "note": "Preview only..." }
// dry_run:false
{ "dryRun": false, "applied": true, "workbook": "工作簿1", "sheet": "销售看板", "note": "Created an unsaved workbook..." }
```

> 新建的工作簿写盘必须再调用 `wps_save_workbook` 并显式 `dry_run:false`；会话关闭时未保存的更改不会保留。

---

## 4. `wps_write_range`

从 `range` 的左上角开始写入一个二维数组。字符串以 `=` 开头会被写成公式（支持 `"=SUM(A1:A5)"`、`"=C2*D2"`、`"=IF(...)"` 等）。数值、布尔、空串照常写入。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `range`（必填） | string | — | 写入锚点；实际写入区域以锚点为左上角按 `values` 尺寸展开 |
| `values`（必填） | array[array] | — | 矩形二维数组；每行长度必须一致、不能为空；元素为 string/number/boolean/null；总格数 ≤ 4,000 |
| `workbook` / `sheet` | string | — | 见通用约定 |
| `dry_run` | boolean | `true` | `true` 只预览 |

预览/应用的结果都会返回变更统计与最多 30 条抽样：

```json
// dry_run:true（cells 为示例）
{
  "dryRun": true,
  "applied": false,
  "workbook": "工作簿1",
  "sheet": "销售看板",
  "range": "A1:G14",
  "rows": 14,
  "columns": 7,
  "changed_count": 96,
  "sample_changes": [{ "cell": "A1", "from": null, "to": "产品" }],
  "note": "Preview only. Re-run with dry_run=false to apply."
}
// dry_run:false
{ "dryRun": false, "applied": true, "range": "A1:G14", "changed_count": 96, "backup": "D:\\...\\backups\\20261226-153000-123-工作簿1-write.xlsx", "sample_changes": [...] }
```

细节：

- 变更判断：普通值按字符串比较；公式与单元格当前公式 `Formula` 比较（因此同一公式重复写入不计为变更）。
- 应用到 COM 时优先整块 `Value2` 写入，失败则逐格回退；随后对每个 `=` 开头字符串再设 `Formula`，确保公式生效。任何一格失败返回 `WRITE_FAILED`（此时可能已部分写入；备份已提前生成）。
- 预览的 `changed_count` 与实际应用的 `changed_count` 来自同一套预计算，若期间单元格被其他操作改动，实际值可能不同，以回读为准。

---

## 5. `wps_format_range`

对区域应用展示格式。除 `range` 外至少提供一个格式参数。

| 参数 | 类型 | 说明 |
| --- | --- | --- |
| `range`（必填） | string | 目标区域 |
| `bold` | boolean | 字体加粗 |
| `borders` | object | `{ "preset": "all" \| "outer" \| "top" \| "bottom" \| "left" \| "right" \| "none", "style": "thin" \| "medium" \| "thick" \| "dashed" \| "dotted" \| "double", "color": "#RRGGBB" }`；`preset:"none"` 清除边框且不能带 `style` |
| `number_format` | string | 例如 `"#,##0.00"`、`"0.0%"`、`"¥#,##0.00"` |
| `bg_color` | string | 6 位十六进制，`#RRGGBB` 或 `RRGGBB` |
| `font_color` | string | 同上 |
| `font_size` | integer 6–72 | 字号 |
| `wrap_text` | boolean | 自动换行 |
| `horizontal_alignment` | `"left" \| "center" \| "right"` | 水平对齐 |
| `column_width` | number 1–100 | 列宽（作用在区域所在列；通常传单列区域） |
| `dry_run` | boolean，默认 `true` | 预览/应用 |

结果中的 `verified` 是写入后从 COM 重新读回的实际属性，例如：

```json
{
  "dryRun": false, "applied": true, "range": "A1:G1", "backup": "D:\\...\\backups\\...xlsx",
  "verified": { "bold": true, "number_format": "General", "bg_color_value": 7631385, "font_color_value": 16777215, "font_size": 11, "wrap_text": false, "horizontal_alignment": -4108, "column_width": 10.5 }
}
```

`horizontal_alignment` 为 Excel 常量（`-4131` 左、`-4108` 中、`-4152` 右）；颜色值是 COM 的 BGR 整数。

---

## 6. `wps_filter_range`

以区域首行为表头设置 AutoFilter，或清除当前工作表的 AutoFilter。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `range`（必填） | string | — | 数据区域（含表头行） |
| `field` | integer 1–100 | — | **1-based** 列偏移；`field:2` 表示区域第 2 列（设置筛选时必填） |
| `criteria` | string | — | 条件字符串，例如 `"华东"`、`">1000"`（设置筛选时必填） |
| `clear` | boolean | `false` | `true` 时清除 AutoFilter（忽略 `field`/`criteria`） |
| `dry_run` | boolean | `true` | 预览/应用 |

应用后的结果：

```json
{
  "dryRun": false, "applied": true, "range": "A1:G13", "filter": { "field": 2, "criteria": "华东" },
  "auto_filter_mode": true, "scanned_rows": 13, "visible_count_in_scan": 5,
  "visible_first_column_sample": ["产品", "云端套件", "桌面版", "移动版", "服务订阅"],
  "backup": "D:\\...xlsx"
}
```

清除后返回 `auto_filter_mode: false`。`visible_count_in_scan` / `visible_first_column_sample` 最多扫描前 200 行，不含被隐藏行。

---

## 7. `wps_chart`

在当前工作表插入浮动图表对象（ChartObject）。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `source_range`（必填） | string | — | 数据源区域（含首行分类/系列名更符合直觉） |
| `chart_type`（必填） | `"column" \| "bar" \| "line" \| "pie"` | — | 柱形 / 条形 / 折线 / 饼图 |
| `title` | string | — | 图表标题（省略则关闭标题） |
| `anchor_cell` | string（单格） | `"E2"` | 图表左上角锚定单元格附近（+4pt） |
| `width` | integer 80–800 | 320 | 宽（pt） |
| `height` | integer 60–600 | 220 | 高（pt） |
| `legend` | boolean | `true` | 是否显示图例 |
| `data_labels` | boolean | `false` | 是否显示数据标签 |
| `x_axis_title` | string（≤120） | — | 分类轴标题（饼图不支持） |
| `y_axis_title` | string（≤120） | — | 数值轴标题（饼图不支持） |
| `workbook` / `sheet` | string | — | 见通用约定 |
| `dry_run` | boolean | `true` | 预览/应用 |

应用结果：`{ dryRun:false, applied:true, chart:{ type, chart_type, source_range, title, anchor_cell, width, height, name, legend, data_labels, x_axis_title, y_axis_title }, charts_on_sheet: 1, backup }`。图表名/数量由 WPS 赋值。修改或删除已有图表用 `wps_edit_chart`（第 18 节）。

---

## 8. `wps_save_workbook`

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `path` | string | — | 给出则执行“另存为”，必须是 `.xlsx`；省略则原地保存（未保存工作簿必须有 `path`，否则 `PATH_REQUIRED`） |
| `overwrite` | boolean | `false` | 是否允许覆盖已存在的 `path` |
| `dry_run` | boolean | `true` | 预览/应用 |
| `workbook` | string | — | 目标工作簿 |

- 另存为：`dry_run:true` 只返回 `{ mode:"save_as", path, overwrite, ... }` 并不创建文件；`dry_run:false` 先备份当前工作簿，再 `SaveAs(path, 51)`（`xlOpenXMLWorkbook`）。父目录不存在时由 WPS 桥创建。
- 已存在目标文件且未设 `overwrite:true`：返回 `FILE_EXISTS`（Node 层拦截；不启动 COM）。
- 原地保存：同样先备份，再 `Workbook.Save()`。

---

## 9. `wps_export_pdf`

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `output_path`（必填） | string | — | 目标 `.pdf` 路径；相对路径按 `DESKCAP_WORKSPACE` 解析 |
| `sheet` | string | — | 给出则只导出该工作表（`scope:"sheet"`），否则导出整个工作簿（`scope:"workbook"`） |
| `layout` | object | — | 导出前应用的页面设置，见上文“通用约定”与第 10 节后的说明；给出 `sheet` 时仅作用于该表，未给 `sheet` 时通用项作用于所有工作表 |
| `overwrite` | boolean | `false` | 是否允许覆盖已存在的 PDF |
| `dry_run` | boolean | `true` | 预览/应用 |
| `workbook` | string | — | 目标工作簿 |

结果：`{ dryRun:false, applied:true, scope:"sheet"|"workbook", sheet, output_path, bytes, layout }`；`layout` 是本次实际应用的归一化设置及其作用范围（只在提供了 `layout` 时包含）。`dry_run:true` 返回 `{ exists, overwrite, scope, output_path, would_apply_layout, ... }`，其中 `exists` 表示目标当前是否已存在。导出的 PDF 头为 `%PDF-`；整本工作簿按打印分页。**需要修改页面设置时建议带 `sheet` 导出单表**（整本导出时 WPS 会按各表本身的分页设置分别打印，`print_area` 等表级项不合法）。导出后用 `wps_review_pdf` 看真实渲染页。

**layout 要点**

- `fit_to_width` / `fit_to_height` 会关闭手工缩放并设置 `Zoom=false`；若需要固定缩放百分比用 `zoom`。先清除已有 `print_area` 再设新区域，避免旧区域与新表冲突。
- `print_title_rows: "1:1"` 让第 1 行在每页顶部重复；`print_title_columns: "A:A"` 同理。它们只在打印/导出时生效，不改数据。
- `row_page_breaks` 是 1-based 行号，含义是**从第 n 行起另起一页**（demo 实测 `[15]`：共 27 行时第 1 页为 1–14 行，第 2 页从第 15 行开始并重复标题行 1–2；`[]` 清除该表全部手工行分页符）。自动分页仍可能存在，且多个手工分页符与自动分页叠加时，具体断点以 WPS 实际输出为准，务必配合 `wps_review_pdf` 检查。
- 仅导出单个工作表（`sheet` 已给）时，`layout` 中的 `print_area/print_title_rows/print_title_columns/row_page_breaks` 才被接受；只给通用项（纸张、方向、边距、缩放）且省略 `sheet` 时，会对工作簿内每个工作表应用这些通用项。
- 导出成功后若修改了页面设置，返回的 `backup` 是改动前的工作簿快照；输出 PDF 仍按 `overwrite` 规则保护。

---

## 10. `wps_open_workbook`（0.2）

打开磁盘上已有的工作簿到当前 WPS 会话。**宏强制禁用**（以 `AddToMru=false`、`Password` 缺省打开，`.xlsm/.xls/.et` 的 VBA 项目不会自动运行；DeskCap 也不提供宏执行入口）。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `path`（必填） | string | — | 已存在的 `.xlsx/.xlsm/.xls/.et`；相对路径按 `DESKCAP_WORKSPACE` 解析，受保护系统目录拒绝 |
| `read_only` | boolean | `false` | 只读打开（之后保存/关闭保存会被拒绝） |
| `dry_run` | boolean | `true` | 只校验路径/存在性/是否已打开，不打开文件 |

返回：`{ dryRun:false, applied:true, workbook, path, read_only, already_open:false, sheets:[...] }`。若该完整路径已在当前会话打开，直接返回 `{ dryRun:false, applied:false, already_open:true, workbook, path, read_only, sheets, note }`，不重复打开。路径不存在返回 `FILE_NOT_FOUND`；WPS 打不开（损坏、加密或格式不支持）返回 `OPEN_FAILED`。打开期间临时把 `AutomationSecurity` 设为强制禁用宏，`finally` 恢复原值。

## 11. `wps_close_workbook`（0.2）

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `workbook` | string | 活动工作簿 | 要关闭的工作簿名称或完整路径 |
| `save` | boolean | `false` | `true` 先原地保存（写前备份）；`false` 丢弃未保存更改 |
| `dry_run` | boolean | `true` | 只返回将关闭哪个工作簿、是否有未保存更改 |

- `save:true` 对未保存的新工作簿返回 `PATH_REQUIRED`（先用 `wps_save_workbook` 指定路径）；对只读工作簿返回 `READ_ONLY`。
- 返回：`{ dryRun:false, applied:true, workbook, saved, saved_before_close, remaining_workbooks:[...] }`；`save:true` 时还带 `backup`。`dry_run:true` 返回 `{ dryRun:true, applied:false, workbook, path, save, saved, read_only, note }`。
- 关闭后若是独立隐藏实例且没有其他工作簿，会话保持运行；如需结束进程请退出 MCP 服务（或在 CLI 里 `doctor` 观察）。`audit.jsonl` 同样记录 close。

## 12. `wps_insert_delete`（0.2）

整行/整列插入或删除，WPS 会自动平移单元格并调整公式引用。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `operation`（必填） | `"insert_rows" \| "delete_rows" \| "insert_columns" \| "delete_columns"` | — | 操作类型 |
| `index`（必填） | integer | — | 1-based 起始行号或列号 |
| `count` | integer 1–200 | 1 | 行/列数量 |
| `sheet` / `workbook` | string | — | 见通用约定 |
| `dry_run` | boolean | `true` | 预览/应用 |

`dry_run:true` 返回 `{ dryRun:true, applied:false, workbook, sheet, operation, target:"rows"|"columns", index, count, note }`；`dry_run:false` 返回同样字段加上 `backup`。删除会移动区域并可能使被引用单元格变成 `#REF!`，这是 WPS 的原生行为。`index + count - 1` 超出工作表边界在参数层拒绝；失败返回 `STRUCTURE_FAILED`。

## 13. `wps_merge_cells`（0.2）

合并区域（保留左上角值，其余值丢弃）或取消合并。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `range`（必填） | string | — | 至少跨两格的 A1 区域，如 `"A1:C1"` |
| `merge` | boolean | `true` | `false` 为取消合并 |
| `sheet` / `workbook` | string | — | 见通用约定 |
| `dry_run` | boolean | `true` | 预览/应用 |

应用后返回 `{ dryRun:false, applied:true, workbook, sheet, range, merge, merged, backup }`，`merged` 为从 COM 读回的 `MergeCells` 布尔值；失败返回 `MERGE_FAILED`。若区域与已有合并区部分重叠再 `merge:true`，由 WPS 决定行为（通常保持合并或报错）。

## 14. `wps_freeze_panes`（0.2）

冻结顶部 N 行和/或左侧 N 列，或取消冻结（`rows:0, columns:0`）。仅影响视图，不改变数据。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `rows` | integer 0–50 | 0 | 冻结顶部行数 |
| `columns` | integer 0–50 | 0 | 冻结左侧列数 |

`dry_run:false` 会激活目标工作表；独立隐藏实例里激活不会弹窗。返回 `{ dryRun:false, applied:true, workbook, sheet, rows, columns, frozen, split_row, split_column, backup }`；失败返回 `FREEZE_FAILED`。冻结位置依赖窗口，必须在有窗口的会话里使用。**WPS 12.0 实测 quirk**：请求冻结 2 行及以上时，`FreezePanes=true` 后 `ActiveWindow.SplitRow` 可能回读为 `1`（同时 `ScrollRow=2`），但冻结已实际生效；请以 `rows`（请求值）和 `frozen:true` 为准，并用 `wps_review_pdf` 或截图确认视觉效果。

## 15. `wps_sort_range`（0.2）

使用 WPS 原生的单列排序，整行一起移动（格式/公式随行走）。`sort_by` 是区域内 **1-based 列偏移**；`has_header` 默认 `true`（首行不参与排序）。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `range`（必填） | string | — | 至少两行的 A1 区域（含表头时） |
| `sort_by`（必填） | integer 1–100 | — | 区域内排序列偏移，必须 ≤ 区域宽度 |
| `order` | `"asc" \| "desc"` | `"asc"` | 升序/降序 |
| `has_header` | boolean | `true` | 首行是否保留在顶部 |

返回 `{ dryRun:false, applied:true, workbook, sheet, range, sort_by, order, has_header, first_sorted_key, backup }`；`first_sorted_key` 是排序后首条数据行的排序键值，用于快速自查。失败返回 `SORT_FAILED`。只支持单键排序；多列稳定次序请多次调用或改用 `wps_write_range` + 公式。

## 16. `wps_autofit`（0.2）

按内容自动调整列宽和/或行高，避免列宽截断。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `target` | `"columns" \| "rows" \| "all"` | `"columns"` | 调整对象 |
| `range` | string | UsedRange | 可选 A1 区域；列宽/行高作用于该区域覆盖的列/行 |

返回 `{ dryRun:false, applied:true, workbook, sheet, target, range, column_widths:[...], backup }`；`column_widths` 是调整后从 COM 读回的每列宽度（字符单位）。失败返回 `AUTOFIT_FAILED`。

## 17. `wps_manage_sheets`（0.2）

管理当前工作簿里的工作表。

| `operation` | 必填参数 | 说明 |
| --- | --- | --- |
| `add` | 可选 `new_name` | 在末尾追加新表；`new_name` 由 Node 校验（≤31 字符、不含 `\ / ? * [ ] :`、不以 `'` 开头/结尾），重名返回 `SHEET_EXISTS` |
| `rename` | `sheet` + `new_name` | 重命名为 `new_name`（同样校验，重名 `SHEET_EXISTS`） |
| `duplicate` | `sheet`，可选 `new_name` | 复制该表并放在其右侧；不给 `new_name` 时 WPS 自动命名 |
| `delete` | `sheet` | 删除该表；**绝不允许删除工作簿里最后一张工作表**（`LAST_SHEET`） |
| `move` | `sheet` + `position`（1–1000） | 移动到 1-based 位置 |
| `hide` | `sheet` | 隐藏；**绝不允许隐藏最后一个可见工作表**（`LAST_VISIBLE_SHEET`） |
| `unhide` | `sheet` | 取消隐藏（必须提供表名；不会猜） |

所有写操作默认 `dry_run:true`；`dry_run:false` 前会先备份。`dry_run:true` 返回 `dryRun:true, applied:false, workbook, operation, ...` 与 `note`。`dry_run:false` 返回 `dryRun:false, applied:true, workbook, operation, ..., sheets:[...表名], backup`，其中：add 带 `sheet`（新表名）与 `position`；rename 带 `sheet`（新名字）与 `previous_name`；duplicate 带 `new_sheet` 与 `position`；delete 带 `deleted_sheet`；move 带 `from_position`、`to_position`；hide/unhide 带 `visible`。失败返回 `SHEETS_FAILED`（或 `SHEET_EXISTS` / `LAST_SHEET` / `LAST_VISIBLE_SHEET` / `INVALID_ARGUMENT`）。

## 18. `wps_list_charts`（只读）与 `wps_edit_chart`（0.2）

`wps_list_charts`：无写参数，返回 `{ workbook, sheet, count, charts:[{ index, name, chart_type, chart_type_code, title, legend, data_labels, x_axis_title, y_axis_title, anchor_cell, left, top, width, height }] }`。

`wps_edit_chart`：修改或删除已有浮动图表。

| 参数 | 说明 |
| --- | --- |
| `chart_name` / `chart_index` | 二选一定位图表（来自 `wps_list_charts`）；若该表恰有 1 个图表可都省略 |
| `operation` | `"update"`（默认）或 `"delete"`；delete 时不能带任何变更字段 |
| `title` / `legend` / `data_labels` / `chart_type` / `source_range` / `x_axis_title` / `y_axis_title` / `anchor_cell` / `width` / `height` | update 时至少给一项；空字符串可清除标题/轴标题；`pie` 不支持轴标题；`chart_type` 支持 `column/bar/line/pie` |

update 返回 `{ dryRun:false, applied:true, workbook, sheet, operation:"update", chart:{...}, changes:{...}, backup }`；delete 返回 `{ dryRun:false, applied:true, workbook, sheet, operation:"delete", deleted_chart, charts_on_sheet, backup }`。`title` 传 `""` 会关闭标题（`HasTitle=false`）；`dry_run:true` 返回 `{ dryRun:true, applied:false, workbook, sheet, operation, chart, changes, note }`。失败返回 `CHART_EDIT_FAILED`，图表不存在返回 `CHART_NOT_FOUND`。

## 19. `wps_export_pdf` 的排版控制（0.2 扩展）

见第 9 节：新增 `layout` 对象与返回字段。综合示例：

```json
{
  "name": "wps_export_pdf",
  "arguments": {
    "sheet": "明细",
    "output_path": "detail.pdf",
    "layout": {
      "paper_size": "A4", "orientation": "landscape",
      "margins": { "top": 1.2, "bottom": 1.2, "left": 1.0, "right": 1.0 },
      "fit_to_width": 1, "fit_to_height": 1,
      "print_area": "A1:F26", "print_title_rows": "1:1",
      "row_page_breaks": [15], "center_horizontally": true
    },
    "dry_run": false
  }
}
```

`dry_run:false` 时先备份 → 应用布局 → 导出 → 读回实际版面，返回里带 `backup`、`layout_applied_to`（实际应用的表名数组）、`page_setup`（读回的 `print_area`、`print_title_rows`、`print_title_columns`、`paper_size`（整数常量）、`orientation`（1 纵向/2 横向）、`zoom`、`fit_to_pages_wide`、`fit_to_pages_tall`、居中/网格/标题开关与上下左右边距 pt）与 `note`，便于 Agent 自查。布局修改保存在内存中的工作簿里，不会自动保存回 xlsx（如需要请再调用 `wps_save_workbook(dry_run:false)`）；备份是应用布局前的工作簿快照。布局应用失败返回 `PDF_LAYOUT_FAILED`。

## 20. `wps_review_pdf`（0.2，只读回看）

调用 Windows 自带的 Windows.Data.Pdf 渲染器（通过 PowerShell 5.1 的 WinRT 投影），把 PDF 的若干页转成 PNG，并把 PNG 作为 MCP `image` content blocks 返回，供多模态 Agent 直接“看”成品；同时给出每页宽高与保存路径。不经过 WPS COM，不改任何文件内容（只在 `DESKCAP_DATA_DIR/previews/<时间>-<随机>/` 生成 PNG）。

| 参数 | 类型 | 默认 | 说明 |
| --- | --- | --- | --- |
| `pdf_path`（必填） | string | — | 要回看的 PDF；相对路径按 `DESKCAP_WORKSPACE` 解析；必须存在且是普通文件 |
| `start_page` | integer 1–10000 | 1 | 起始页（1-based） |
| `max_pages` | integer 1–10 | 4 | 最多渲染/返回的页数（超过总页数自动截断） |
| `width` | integer 400–2400 | 1200 | 输出 PNG 宽度（像素），高度按页面比例 |

返回三部分：

1. `content`: `[{ "type": "text", "text": "<JSON 摘要>" }, { "type": "image", "data": "<base64 PNG>", "mimeType": "image/png" }, ...]`；
2. `structuredContent`: `{ pdf_path, page_count, start_page, returned_pages, has_more, next_start_page, preview_dir, pages:[{ page, width, height, source_width_pt, source_height_pt, bytes, path, mime_type }], note }`；`next_start_page` 为 `null` 表示已是最后一页；
3. 若 PDF 无法打开/无页面返回 `INVALID_PDF` / `PDF_RENDER_FAILED`。

典型闭环：`wps_export_pdf(layout)` → `wps_review_pdf(pdf_path)` → 看图发现问题 → 修改 `layout` 重新导出（`overwrite:true`）→ 再看。回看不会验证“内容一定正确”，只提供真实渲染图像供模型/用户判断（例如列被截断、分页处只剩表头、图表跨页、合计不在一页）。

---

## 错误模型

- **JSON-RPC 层错误**（响应里的 `error` 对象，无 `result`）：
  - `-32600` 非法请求（非 JSON-RPC 2.0 对象/缺少 method）
  - `-32601` 未知 method（支持 `initialize`、`ping`、`tools/list`、`tools/call`；通知如 `notifications/initialized` 不出响应）
  - `-32602` 未知工具名，或 `arguments` 未通过 JSON Schema/业务校验（消息以 `Invalid arguments for <tool>:` 开头）
  - `-32700` JSON 解析失败（`id: null`）
- **工具层错误**（JSON-RPC 成功响应，但 `result.isError:true`，`structuredContent.error = { code, message }`）：
  - 参数在 Node 层通过但被 COM 桥/路径策略拒绝，例如 `PROTECTED_PATH`、`FILE_EXISTS`、`FILE_NOT_FOUND`、`PATH_IS_DIRECTORY`、`INVALID_PATH`、`WORKBOOK_NOT_FOUND`、`SHEET_NOT_FOUND`、`NO_WORKBOOK`、`NO_SHEET`、`BACKUP_FAILED`、`WRITE_FAILED`、`FORMAT_FAILED`、`FILTER_FAILED`、`CHART_FAILED`、`CHART_NOT_FOUND`、`CHART_EDIT_FAILED`、`SAVE_FAILED`、`EXPORT_FAILED`、`PDF_LAYOUT_FAILED`、`OPEN_FAILED`、`CLOSE_FAILED`、`READ_ONLY`、`STRUCTURE_FAILED`、`MERGE_FAILED`、`SORT_FAILED`、`FREEZE_FAILED`、`AUTOFIT_FAILED`、`SHEETS_FAILED`、`LAST_SHEET`、`LAST_VISIBLE_SHEET`、`SHEET_EXISTS`、`PDF_RENDER_FAILED`、`INVALID_PDF`、`WPS_ALREADY_RUNNING`、`ATTACH_FORBIDDEN`、`BRIDGE_TIMEOUT`、`BRIDGE_EXITED`、`WPS_ERROR` 等。
- **CLI**：`node bin/deskcap.mjs call ...` 把 JSON-RPC 错误打印到 stderr 并以 1 退出；未知工具/命令/非法 JSON 以 2 退出。

## 调用小抄

```jsonc
// 1) 先看现在有什么
{ "name": "wps_status", "arguments": {} }

// 2) 新建并写表（预览 → 确认）
{"name":"wps_new_workbook","arguments":{"sheet_name":"销售看板"}}
{"name":"wps_new_workbook","arguments":{"sheet_name":"销售看板","dry_run":false}}
{"name":"wps_write_range","arguments":{"range":"A1","values":[["产品","销量"],["A",10],["B",20]]}}
{"name":"wps_write_range","arguments":{"range":"A1","values":[["产品","销量"],["A",10],["B",20]],"dry_run":false}}

// 3) 格式化（表头加粗 + 青绿底；金额列数字格式）
{"name":"wps_format_range","arguments":{"range":"A1:B1","bold":true,"bg_color":"0F766E","font_color":"FFFFFF"}}
{"name":"wps_format_range","arguments":{"range":"A1:B1","bold":true,"bg_color":"0F766E","font_color":"FFFFFF","dry_run":false}}

// 4) 保存并导出
{"name":"wps_save_workbook","arguments":{"path":"report.xlsx"}}
{"name":"wps_save_workbook","arguments":{"path":"report.xlsx","dry_run":false}}
{"name":"wps_export_pdf","arguments":{"output_path":"report.pdf"}}
{"name":"wps_export_pdf","arguments":{"output_path":"report.pdf","dry_run":false}}

// 5) 0.2：结构编辑、工作表管理、图表微调、排版 + 回看
{"name":"wps_autofit","arguments":{"target":"all","dry_run":false}}
{"name":"wps_sort_range","arguments":{"range":"A2:F13","sort_by":3,"order":"desc","dry_run":false}}
{"name":"wps_manage_sheets","arguments":{"operation":"duplicate","sheet":"销售看板","new_name":"副本","dry_run":false}}
{"name":"wps_edit_chart","arguments":{"chart_index":1,"legend":true,"data_labels":true,"y_axis_title":"销售额（元）","dry_run":false}}
{"name":"wps_export_pdf","arguments":{"sheet":"销售看板","output_path":"report.pdf","layout":{"orientation":"landscape","fit_to_width":1,"print_title_rows":"1:1"},"dry_run":false}}
{"name":"wps_review_pdf","arguments":{"pdf_path":"report.pdf","start_page":1,"max_pages":4}}
```
