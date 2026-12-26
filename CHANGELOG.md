# Changelog

本项目遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 风格，版本号遵循 [Semantic Versioning](https://semver.org/lang/zh-CN/)。

## 0.2.0 — 2026-12-26

主题：从“能读写表格”升级为“能改结构、控版面、看成品”的 WPS 表格网关。

### Added

- **打开/关闭工作簿**：`wps_open_workbook`（`.xlsx/.xlsm/.xls/.et`，打开期间强制禁用宏、已打开幂等、`read_only`、路径护栏）与 `wps_close_workbook`（`save:false` 默认丢弃未保存更改；`save:true` 先备份再保存，未保存/只读工作簿明确报错）。
- **基础结构编辑**：`wps_insert_delete`（整行/整列插入删除，1-based index，单次 1–200，自动调整公式引用）、`wps_merge_cells`（合并/取消合并，至少两格，读回 `MergeCells`）、`wps_freeze_panes`（冻结/取消冻结行与列）、`wps_sort_range`（原生单列排序，整行移动，`has_header` 默认 true）。
- **工作表与布局辅助**：`wps_autofit`（`columns/rows/all`，可限定区域）、`wps_manage_sheets`（`add/rename/duplicate/delete/move/hide/unhide`，禁止删除最后一张表/隐藏最后一张可见表，工作表名校验与 `SHEET_EXISTS`）。
- **图表增强**：`wps_chart` 新增 `bar` 类型与 `data_labels`、`x_axis_title`、`y_axis_title`；新增只读 `wps_list_charts` 与 `wps_edit_chart`（改标题/图例/数据标签/类型/数据源/轴标题/锚点/宽高，或 `operation:"delete"` 删除）。
- **单元格边框**：`wps_format_range` 新增 `borders` 对象（`preset: all/outer/top/bottom/left/right/none`，`style: thin/medium/thick/dashed/dotted/double`，`color`），真实应用并读回四边线型验证。
- **PDF 排版控制**：`wps_export_pdf` 新增 `layout`（纸张 A4/A3/A5/Letter/Legal、方向、边距 cm、缩放或 fit_to_width/fit_to_height、打印区、重复标题行/列、水平/垂直居中、打印网格线/行列标题、手工行分页 `row_page_breaks`）；返回 `backup`、`layout_applied_to` 与读回的 `page_setup`；表级设置要求显式 `sheet`。
- **PDF 导出后视觉回看**：新增只读 `wps_review_pdf`，调用 `ps/render-pdf.ps1`（Windows.Data.Pdf WinRT）把指定页渲染为 PNG，并在 MCP 结果中以 `image` content blocks 返回（`start_page/max_pages/width`，默认 4 页/最大 10 页，`has_more/next_start_page` 翻页）；新增 `src/pdf.mjs`；`src/server.mjs` 为 `wps_review_pdf` 返回图片块并写审计摘要（不落图片内容）。
- **策略层**：新增 `resolveExistingPath`（打开/回看只接受已存在普通文件，仍受保护区与扩展名校验）；审计摘要支持新工具参数（布局只记归一化字段、不记单元格值）。
- **0.2 Demo**：`scripts/demo.mjs` 重写为 61 次 MCP 调用的完整演示（仪表盘 + 区域明细两表、增强柱状图、合并/排序/冻结/样式/边框/自动列宽、A4 横向 fit 1×1 PDF、带重复标题行与分页符的 2 页明细 PDF、`wps_review_pdf` 回看并复制 PNG 到 `examples/demo/`、关闭→重开校验），产物含 `regional-detail.pdf` 与 3 张 `preview-*.png`。
- **测试**：新增/重写单元测试至 **38 个**（覆盖 20 个工具的 schema/校验、PDF layout 校验、路径策略、协议与 CLI），新增 `test/e2e/wps-02.e2e.test.mjs`（0.2 全链路真实 WPS 测试）；`package.json` 增加 `test:all` 并在 `files` 包含 `test/`；`scripts/make-icons.mjs` 生成演示图标。

### Changed

- 工具数 9 → **20**；`VERSION` 0.2.0；`initialize` 指令更新包含 0.2 工作流（open → 预览 → apply → 导出 layout → `wps_review_pdf` 看图 → close）。
- `wps_format_range`/`wps_chart`/`wps_export_pdf` 的 schema 与描述扩展；相应 `dry_run:true` 的预览输出包含新参数；`wps_chart` 支持 `bar`。
- 文档全面更新：`README.md`、`docs/tools.md`（20 节 + 错误码 + 调用小抄）、`docs/architecture.md`、`docs/integrations.md`、`docs/safety.md`、`docs/comparison.md`、`SECURITY.md`。

### Known Limitations

- WPS 12.0 实测：请求冻结 2 行及以上时 `ActiveWindow.SplitRow` 回读为 1（`ScrollRow=2`），冻结实际生效；以返回的 `rows` 与 `frozen` 为准。
- `wps_review_pdf` 每页 PNG 以 base64 进入模型上下文，默认最多 4 页、单页宽 1200 px；更多页请控制分页参数并分批调用。
- 仍只支持 WPS 表格；不支持条件格式/数据透视/次坐标轴/更多图表类型/Writer/Presentation。
- `wps_export_pdf` 的手工行分页在多个分页符与自动分页叠加时，具体断点以 WPS 实际输出为准，务必配 `wps_review_pdf` 检查。

## 0.1.0 — 2026-12-26

首个公开版本：Windows 办公桌面能力网关的 **WPS 表格垂直版**。

### Added

- **MCP stdio 服务器**（`bin/deskcap.mjs serve`）：零第三方依赖，手写换行分隔 JSON-RPC 2.0，支持 `initialize`、`notifications/initialized`、`ping`、`tools/list`、`tools/call`；`initialize` 响应附带让 Agent “先预览、再确认”的使用说明。
- **9 个 WPS 表格工具**（参数由 JSON Schema 校验）：
  - 只读：`wps_status`、`wps_read_range`（单次最多 4,000 格，默认 200 行 × 30 列，自动截断）
  - 写入/编辑（默认 `dry_run:true`）：`wps_new_workbook`、`wps_write_range`、`wps_format_range`、`wps_filter_range`、`wps_chart`、`wps_save_workbook`、`wps_export_pdf`
- **PowerShell 5.1 STA COM 桥**（`ps/bridge.ps1`，ASCII-only 源码）：长驻 worker，通过 stdin/stdout 单行 JSON 与 Node 通信；固定的 action 分发（没有任意脚本/VBA 执行入口）。
- **预览先行**：写工具的默认 `dry_run:true` 只计算单元格级变更、抽样、预计结果，不触碰工作簿也不写盘；`dry_run:false` 显式确认后才应用。
- **写前备份**：每次真实写操作（写入/格式/筛选/图表/另存/导出 PDF）前通过 `SaveCopyAs` 生成工作簿快照到 `<DESKCAP_DATA_DIR>/backups/`；备份失败则中止并返回 `BACKUP_FAILED`。
- **审计**：`<DESKCAP_DATA_DIR>/audit.jsonl` 逐行记录工具名、参数摘要（`values` 只记形状/公式数/SHA-256，不落单元格文本）、耗时、结果、备份路径与错误。
- **路径护栏与覆盖保护**：相对路径基于 `DESKCAP_WORKSPACE`；拒绝驱动器根与 `SystemRoot` / `Program Files` / `Program Files (x86)` / `ProgramW6432` / `ProgramData`；保存只允许 `.xlsx`、导出只允许 `.pdf`；已存在目标默认拒绝（`FILE_EXISTS`），需显式 `overwrite:true`。
- **会话模式**：默认附着已有 `KET.Application`；无则启动独立隐藏实例（`Visible=false`、`DisplayAlerts=false`）并在服务关闭时退出；`DESKCAP_FORCE_NEW=1` 强制独立实例，`DESKCAP_REQUIRE_OWNED=1` 禁止附着，`DESKCAP_REQUIRE_CLEAN=1` 在已有 WPS 自动化对象时拒绝启动（demo / e2e 使用）。
- **CLI**：`--help`、`doctor`、`call <tool> [json|-]`、`demo`。
- **Demo**（`npm run demo`）：在干净隐藏 WPS 实例中生成 `examples/demo/quarterly-review.xlsx`、`quarterly-review.pdf`（3 页）、`demo-result.json`，并覆盖预览不落盘、格式、图表、筛选与清除、另存、导出、合计校验。
- **测试**：27 个单元/协议/CLI 测试（`npm test`）与 1 个真实 WPS 端到端测试（`npm run test:e2e`，自动在已有 WPS 自动化对象时 skip）。
- **文档**：`README.md`、`docs/tools.md`、`docs/architecture.md`、`docs/integrations.md`、`docs/safety.md`、`docs/comparison.md`（与 `dsh-plugin-wps-office` / `lc2panda/wps-skills` 的本机实测对比与定位）、`SECURITY.md`、本变更记录、MIT `LICENSE`。
- **上游只读探针**（`scripts/probe-upstream.mjs`）：`initialize`、`tools/list`、`wps_check_connection`、`wps_common_ping`、`wps_get_active_workbook`，用于复现对比数据，不修改任何文档。

### Security

- 写操作默认只预览；真实应用前强制备份；覆盖需显式允许；输出路径受限；审计摘要不落单元格内容。
- 威胁模型、非目标与部署清单见 `docs/safety.md`。

### Known Limitations

- 仅 Windows + WPS 表格（`KET.Application` COM）；不支持 WPS 文字/演示、macOS/Linux。
- 0.1 不提供 `open_workbook` 工具：`workbook`/`sheet` 只能在当前 WPS 会话已打开的工作簿中选择。
- 每进程每请求 90 秒超时；单次读写上限 4,000 格。
- 筛选 `field` 为区域内的 1-based 列偏移；图表仅 column/line/pie 且仅限同工作表；PDF 沿用 WPS 打印分页。
- 无跨进程会话锁；`backups/` 无自动清理；未捕获 SIGINT/SIGTERM 做优雅关闭（强杀后可能残留隐藏 WPS 进程）。
- 依赖本机 WPS COM 的版本行为；WPS 免费个人版若禁用/缺失 COM 注册则不可用。
