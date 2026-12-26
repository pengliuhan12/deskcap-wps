# 与 dsh-plugin-wps-office / lc2panda/wps-skills 的对比与定位

> 结论先说：**同一大类（让 Coding Agent 通过 MCP 操作真实 WPS），但是不同层次的实现。** DeskCap 不是上游 `wps-skills` 的替代品：如果只需要在 DSH 里操作 WPS Writer / Spreadsheets / Presentation 三件套，直接安装社区插件 `dsh-plugin-wps-office`（它挂载上游 `lc2panda/wps-skills` 的 `wps-office-mcp`）能力更全。DeskCap 0.2 的差异点是 **独立 stdio MCP（不绑定 DSH）+ 只做 WPS 表格 + 把 dry-run / 强制备份 / 审计 / 覆盖保护 / 路径护栏 做进执行层 + PDF 排版与导出后视觉回看闭环**。

## 被对比的两个项目

### `dsh-plugin-wps-office` 0.1.0（社区 DSH bundle）

- 作者：CatNebulaaaa；仓库：<https://github.com/CatNebulaaaa/wps-dsh-plugin>；MIT。
- 自身定位（它的 README）：**独立的 DSH 适配层**。它不复制 WPS MCP、WPS 加载项或上游 Skills，而是：
  - 通过 DSH 自带的 MCP Client 启动现有 `wps-office-mcp`；
  - 把工具暴露为 `mcp__wps-office__<上游工具名>`；
  - 注册 `wps-office-dsh` Skill，提供 DSH 专用路由、安全提醒与错误处理规则；
  - 提供只读诊断脚本 `scripts/doctor.mjs`。
- 依赖：一个已构建的 `lc2panda/wps-skills` checkout、WPS（其 README 要求按上游说明安装 WPS 加载项并重启）、Node.js 22.19+ 或 24+、DSH `0.1.0-rc.5`（按其自述）。
- 安全相关：仓库自身提供的是 Skill 规则（编辑前检查状态/读取内容、范围不明确时确认、修改后回读、失败如实报告），并提示“WPS 工具能够修改真实文档，批量或覆盖前应确认并保留备份”。**按已读的 README/SKILL，未看到它在执行层强制 dry-run、自动备份、审计或覆盖保护**；具体以它和上游的完整源码为准。

### `lc2panda/wps-skills`（上游）

- 仓库：<https://github.com/lc2panda/wps-skills>；MIT。
- 项目自述：MCP Server + Skills 框架，**231 个 MCP 专业工具 + 12 个内置工具 = 243 个**；覆盖 Excel(82) / Word(28) / PPT(112) / 通用(9)；支持 macOS / Windows / Linux。
- 上游 README 的架构图：Skills 层 → MCP Server 层 → 执行层（macOS 为 `wps-claude-assistant` HTTP 轮询；**Windows 为 `wps-com.ps1` COM 接口**）。注意 `dsh-plugin-wps-office` 的 README 强调需要 WPS 加载项；两份文档表述不完全一致，实际以各自的安装脚本与运行环境为准。

## 本机实测（2026-12-26）

环境：Windows，Node.js，WPS；上游 checkout 位于 `C:\work\wps-skills`（Git commit `a825336`，`wps-office-mcp/dist/index.js` 已构建）。`dsh-plugin-wps-office` 0.1.0 已安装在当前 DSH profile 的 `node_modules` 中。

用本仓库的只读探针复现：

```powershell
# 默认读取环境变量 WPS_SKILLS_ROOT；也可传入 --root <wps-skills 路径>
node scripts/probe-upstream.mjs
```

探针只调用 `initialize`、`tools/list`、`wps_check_connection`、`wps_common_ping`、`wps_get_active_workbook`，**不修改任何文档**。实测结果：

| 检查项 | 实测结果 |
| --- | --- |
| `initialize` | `serverInfo = { name: "wps-office-mcp", version: "1.0.0" }`，协议 `2025-06-18` |
| `tools/list` | **250 个工具**：`wps_excel_*` 82、`wps_word_*` 32、`wps_ppt_*` 115、`wps_common_*` 7、其他（通用/内置/连接等）14 |
| `wps_check_connection` | `isError:false`，`{"connected":true, ...}` |
| `wps_common_ping` | `isError:false`，文本 `WPS连接正常！pong` |
| `wps_get_active_workbook`（当时无打开工作簿） | `isError:true`，文本 `没有打开的工作簿` |
| 工具面举例 | 公式：`wps_excel_set_formula`、`generate_formula`、`diagnose_formula`、`evaluate_formula`、`set_array_formula`；数据透视：`wps_excel_create_pivot_table` 等 |

> 说明：实测工具数 250 与上游 README 自述的 243 略有差异（可能是上游文档未随构建同步）；本页以 `tools/list` 实测为准。本次没有对上游执行写入类工具，避免触碰用户文档，因此不对其写路径质量做评价。

**客观上上游强得多的是**：工具数量（250 vs 20）、覆盖三件套（Writer / Spreadsheets / Presentation）、数据透视、公式诊断、批注/保护、条件格式等高级能力，以及多平台支持。DeskCap 0.2 已补上打开/关闭、行列插入删除、合并、冻结、排序、自动列宽、工作表管理、图表创建/修改/删除与边框，但仍是上游能力的子集。

## 核心差异

| 维度 | dsh-plugin-wps-office + 上游 wps-office-mcp | DeskCap WPS 垂直版 0.2.0 |
| --- | --- | --- |
| 形态 | DSH 专用 bundle：`cordis.patch.yml` + `skill.js` + `SKILL.md` + `doctor.mjs`，包装上游 MCP | 独立 stdio MCP 服务器（`bin/deskcap.mjs serve`），不绑定 DSH；可在任何 stdio MCP 客户端注册 |
| 绑定 | 按 DSH `0.1.0-rc.5` 开发验证 | Node.js ≥ 20 + Windows PowerShell 5.1 + WPS COM（`KET.Application`） |
| 运行时依赖 | 已构建的上游 checkout（`@modelcontextprotocol/sdk`、axios、winston 等依赖），按插件 README 还需 WPS 加载项 | **零第三方 npm 依赖**；不需要加载项，也不需要构建 |
| 覆盖 | WPS 三件套，250 个工具（实测） | 仅 WPS 表格，**20 个工具**：状态、读区域、新建、写区域、格式化（含边框）、筛选、图表增强、另存 xlsx、PDF 导出（含排版）、打开/关闭、插入删除、合并、冻结、排序、自动列宽、工作表管理、列图表、改/删图表、PDF 视觉回看 |
| 写操作默认值 | 上游工具默认直接执行（是否可预览取决于上游；本次未发现强制 dry-run） | 16 个修改类工具**默认 `dry_run:true`**，只返回变更预览/计划；必须显式 `dry_run:false` 才生效；4 个只读工具（状态、读区域、列图表、PDF 回看） |
| 备份 | 依赖 Agent 自行确认/备份（SKILL 规则提醒）；未见执行层强制备份 | 每次真实写/改/保存/导出/保存关闭前 `SaveCopyAs` 到 `<DESKCAP_DATA_DIR>/backups/`，**备份失败即中止**，返回备份路径 |
| 审计 | 上游有日志（`.wps-office-mcp/logs`）；未见结构化逐次调用审计 | `audit.jsonl` 每行一条：工具、参数摘要（`values` 仅形状/公式数/SHA-256，不落单元格文本）、耗时、结果、备份路径 |
| 路径与覆盖保护 | 取决于上游工具参数；插件层未见统一护栏 | 相对路径限定 `DESKCAP_WORKSPACE`；保护系统目录；保存/导出只允许 `.xlsx`/`.pdf`，打开只允许 `.xlsx/.xlsm/.xls/.et`，回看只允许 `.pdf`；已存在目标默认 `FILE_EXISTS`，需显式 `overwrite:true`；打开/回看要求文件存在且为普通文件 |
| WPS 会话模型 | 上游客户端连接 WPS 服务（本机实测连接正常；具体见上游文档） | 默认附着已有 WPS（操作你已打开的工作簿）；无则启动隐藏实例；`FORCE_NEW`/`REQUIRE_OWNED`/`REQUIRE_CLEAN` 可强制隔离；demo/e2e 要求干净环境 |
| PDF 排版与回看 | 上游覆盖 PDF 导出能力但本次未逐项实测其排版/渲染回看 | `wps_export_pdf(layout)` 控制纸张/方向/边距/缩放或 fit/打印区/重复标题行列/居中/网格线/手工分页；`wps_review_pdf` 用 Windows 自带 PDF 渲染器逐页转 PNG 并以 MCP image blocks 返回，看真实成品 |
| 验证 | 上游为 TypeScript/Jest 项目；DSH 插件有 `doctor.mjs`（本次未跑它的测试套件） | **38 个单元/协议/CLI 测试 + 2 个真实 WPS COM 端到端测试**（0.1 回归 + 0.2 特性）；`npm run demo` 61 次 MCP 调用真实生成 xlsx + 2 个 PDF + 3 张回看 PNG，产物与审计/备份已落盘 |
| 适合谁 | 想在 DSH 里用 WPS 三件套、需要尽可能多工具能力、接受上游依赖/加载项安装 | 想要一个**可独立部署、工具面小、默认不直接改文档、每次写前可回滚、可审计、能控 PDF 版面并看图验收**的 WPS 表格 MCP 网关；或需要接入 Claude Desktop / Codex / Cursor 等其他客户端 |

## 定位与发布口径

**DeskCap 是“安全优先的 WPS 表格 MCP 网关”，不是“功能更全的 WPS 技能包”。**

- 如果对外发布，不要写成“替代 wps-skills”或“更全的 WPS MCP”——实测上游 250 个工具、三件套，这不是我们的强项，会被立刻对比下去。
- 应强调：**仅 WPS 表格 + 独立 stdio + 默认预览 + 强制备份 + 结构化审计 + 路径/覆盖护栏 + PDF 排版与视觉回看闭环 + 真实 WPS COM 端到端验证**；面向“愿意牺牲工具广度换取受控执行与成品验收”的表格自动化场景。
- 明确的差距与路线：
  - 0.2 已支持打开/关闭工作簿、行列插入删除/合并/冻结/排序、工作表管理、图表增强与 PDF 排版回看，但仍无数据透视、条件格式、批注/保护、公式诊断等——这些正是上游的强项；
  - `wps_review_pdf` 只做真实渲染回看，不自动判断版式是否正确，也不做 OCR/内容抽取；
  - 未来如果希望补广度，合理的做法是 **以 `lc2panda/wps-skills` 为执行引擎，DeskCap 提供安全包装层**（dry-run/备份/审计/护栏），而不是重复实现全部工具；或者把安全护栏贡献给上游。

## 参考

- `dsh-plugin-wps-office` 0.1.0 的 README / SKILL（本机 DSH profile 内 `node_modules/dsh-plugin-wps-office`）
- <https://github.com/CatNebulaaaa/wps-dsh-plugin>
- <https://github.com/lc2panda/wps-skills>（本机 checkout `C:\work\wps-skills`，commit `a825336`）
- 复现探针：`scripts/probe-upstream.mjs`（本仓库）
