# DeskCap — Windows 办公桌面能力网关（WPS 表格垂直版）

> **Safety-first MCP gateway that lets any coding agent read, edit, lay out and visually review real WPS Spreadsheets on Windows.**
> 预览先行 · 写前备份 · 全程审计 · 路径护栏 · PDF 排版与图片回看 · 可强制隔离到隐藏 WPS 实例。

DeskCap 是一个本地运行的 [Model Context Protocol](https://modelcontextprotocol.io/)（MCP）服务器：任何支持 stdio MCP 的 Coding Agent（Claude Desktop / Codex / Cursor / DSH / Cline…）都可以通过它操作 Windows 上真实的 **WPS 表格（KET.Application COM）**——读单元格和公式、建表、写入、格式化、结构编辑、工作表管理、筛选、建图/改图、保存 xlsx、控制打印排版导出 PDF，并把导出的 PDF 逐页渲染成 PNG 交还给模型做视觉检查。

不是“再写一个 xlsx 生成器”：Agent 操作的是桌面上的 WPS 进程，保留公式、格式、筛选器、图表与打印排版；同时 DeskCap 用一层强约束把这类“桌面控制能力”变成可审计、可预览、可回滚的工程工具。

![DeskCap 0.2 demo: 销售看板 PDF 第 1 页](examples/demo/preview-sales-dashboard-1.png)

*上图：`npm run demo` 在隐藏 WPS 实例里真实生成并用 `wps_review_pdf` 回看的 `quarterly-review.pdf`（A4 横向、fit 1×1、含边框/数字格式/SUMIF 汇总/带数据标签与轴标题的柱状图）。*

---

## 为什么需要它

| 直接让 Agent 写 WPS/COM 脚本 | 通过 DeskCap MCP |
| --- | --- |
| 每次都要拼 PowerShell、怕引号转义、错误码五花八门 | 20 个有 JSON Schema 约束的工具，参数校验在 Node 层完成，错误结构化 |
| 一次 `dry_run:false` 写错整张表，无法预知影响 | 所有写操作**默认 `dry_run:true`**：只返回单元格级变更预览或操作计划，不改任何东西 |
| 覆盖了别人的工作簿，没有后悔药 | 每次真实修改前先用 `SaveCopyAs` 做备份，备份失败则中止操作 |
| 不知道 Agent 改了哪里、传了什么数据 | `audit.jsonl` 记录每次调用（工具、参数摘要+摘要哈希、耗时、备份路径），不落盘大段单元格内容 |
| 相对路径乱飞，误写系统目录 | 统一 `DESKCAP_WORKSPACE`、扩展名校验、默认拒绝覆盖、保护 Windows / Program Files 目录 |
| PDF 导出“盲发”：列被截断、分页只剩表头也不知道 | `wps_export_pdf(layout)` 控制纸张/方向/边距/缩放/标题行重复/手工分页；`wps_review_pdf` 把真实 PDF 页面渲染成 PNG 作为 MCP image block 返回给多模态 Agent 检查 |
| 和正在编辑的 WPS 抢焦点、弹警告、弄乱文档 | 默认附着已打开的 WPS 实例以便操作用户当前工作簿；需要隔离时用 `DESKCAP_FORCE_NEW=1` 启动**独立隐藏实例**（`Visible=false`、`DisplayAlerts=false`），用完退出；demo / e2e 强制要求干净环境，不碰任何已运行的 WPS 自动化对象 |

---

## 与 dsh-plugin-wps-office / lc2panda/wps-skills 的关系

同属“让 Agent 操作真实 WPS”的 MCP 工具，但不是替代关系：

- 社区 DSH 插件 **dsh-plugin-wps-office** 是 DSH 适配层，挂载上游 **lc2panda/wps-skills** 的 `wps-office-mcp`；本机 `tools/list` 实测上游有 **250 个工具**，覆盖 Writer / Spreadsheets / Presentation 三件套，连接实测可用。要三件套、数据透视、公式诊断等广度能力，优先用上游或该插件。
- **DeskCap** 是独立的 stdio MCP（不绑定 DSH），只做 WPS 表格的 20 个工具，把差异放在**执行层安全 + PDF 视觉闭环**：默认 `dry_run`、写前强制备份、失败中止、结构化审计、覆盖保护、路径护栏、打印排版控制、PDF 页图回看、真实 COM 端到端验证。

完整实测数据、差异表与发布口径见 [docs/comparison.md](docs/comparison.md)；可运行 `node scripts/probe-upstream.mjs` 只读复现上游探测。

---

## 工具一览（20 个）

所有写操作默认 `dry_run:true`。完整参数、返回结构、错误码与示例见 [docs/tools.md](docs/tools.md)。

### 核心（0.1）

| 工具 | 只读 | 作用 | 关键点 |
| --- | :---: | --- | --- |
| `wps_status` | ✅ | 会话状态：连接模式、已打开工作簿、工作表、已用区域 | 建议每次会话先调用 |
| `wps_read_range` | ✅ | 读取区域的值与公式 | 自动截断，单次最多 4,000 格；默认 200 行 × 30 列 |
| `wps_new_workbook` | | 新建未保存工作簿，可命名首个工作表 | 不写盘，需再调 `wps_save_workbook` |
| `wps_write_range` | | 从区域左上角写入二维数组；`=` 开头字符串即公式 | 预览返回 `changed_count` 与 `sample_changes`；上限 4,000 格/次 |
| `wps_format_range` | | 加粗、数字格式、颜色、字号、换行、对齐、列宽/行高、**单元格边框** | 边框预设 `all/outer/top/bottom/left/right/none`，线型 `thin/medium/thick/dashed/dotted/double` |
| `wps_filter_range` | | 设置 AutoFilter（1-based 列偏移 + 条件）或 `clear:true` 清除 | 应用后返回可见行数与前 200 行首列抽样 |
| `wps_chart` | | 同表插入柱状/条形/折线/饼图 | **0.2 增强**：标题、图例、数据标签、X/Y 轴标题、锚点/宽高 |
| `wps_save_workbook` | | 另存为 `.xlsx` 或原地保存 | 已存在路径默认拒绝覆盖（除非 `overwrite:true`） |
| `wps_export_pdf` | | 导出整个工作簿或单表为 PDF，可选 `layout` 排版控制 | 0.2 支持纸张/方向/边距/缩放/fit/打印区/重复标题行列/手工分页；不覆盖除非 `overwrite:true` |

### 0.2 新增

| 工具 | 只读 | 作用 | 关键点 |
| --- | :---: | --- | --- |
| `wps_open_workbook` | | 打开磁盘上的 `.xlsx/.xlsm/.xls/.et` | 打开期间强制禁用宏；已在会话中打开则幂等返回 `already_open:true`；支持 `read_only` |
| `wps_close_workbook` | | 关闭工作簿；`save:true` 先原地保存并备份 | `save` 默认 `false`（丢弃未保存更改）；未保存/只读工作簿保存关闭会明确报错 |
| `wps_insert_delete` | | 整行/整列插入或删除 | 1-based `index`，`count` 1–200；公式引用自动调整；删除可能产生 `#REF!` |
| `wps_merge_cells` | | 合并/取消合并区域 | 合并只保留左上角值；`merge:false` 取消合并 |
| `wps_freeze_panes` | | 冻结顶部 N 行 / 左侧 N 列，或取消冻结 | 依赖窗口；WPS 12.0 多行冻结时 `split_row` 回读可能为 1，见文档 |
| `wps_sort_range` | | 原生单列排序（整行移动） | `sort_by` 为区域内 1-based 列偏移；`has_header` 默认 `true` |
| `wps_autofit` | | 自动调整列宽/行高（或全部） | 可限定 `range`，默认 UsedRange |
| `wps_manage_sheets` | | 工作表 `add/rename/duplicate/delete/move/hide/unhide` | 禁止删除最后一张表、禁止隐藏最后一张可见表；重名报 `SHEET_EXISTS` |
| `wps_list_charts` | ✅ | 列出工作表上的浮动图表 | 返回名称/索引/类型/标题/图例/数据标签/轴标题/锚点/宽高 |
| `wps_edit_chart` | | 修改或删除已有图表 | 可改标题、图例、数据标签、类型、数据源、轴标题、锚点、宽高；`operation:"delete"` 删除 |
| `wps_review_pdf` | ✅* | 把 PDF 逐页渲染成 PNG 供 Agent 视觉检查 | 通过 Windows 自带 PDF 渲染器；返回 MCP `image` content blocks、页数、`has_more/next_start_page` 与 PNG 路径（*\*会在数据目录写预览图，其余无副作用*） |

> `wps_export_pdf` 导出的是 WPS 排版结果（整本工作簿按打印分页；带 `layout` 时按设置的打印区/缩放/分页输出）。它不是截图；请用 `wps_review_pdf` 看真实页面。

---

## PDF 排版 → 视觉回看闭环（0.2）

```
wps_export_pdf(sheet, output_path, layout:{ paper_size, orientation, margins, fit_to_width, fit_to_height, print_area, print_title_rows, row_page_breaks, ... }, dry_run:false)
        │  先备份 → 应用页面设置 → 导出 → 读回 page_setup（纸张/方向/缩放/打印区/边距）
        ▼
wps_review_pdf(pdf_path, start_page, max_pages, width)
        │  Windows.Data.Pdf 逐页渲染 PNG → 保存到 <dataDir>/previews/<ts>-<rand>/
        ▼
MCP 返回 content: [text 摘要, image/png × N]，Agent 直接看图
        │  发现列被截断/分页断行/合计孤立/图表丢失
        ▼
调整 layout 再导出（overwrite:true）→ 再回看
```

`npm run demo` 的 `区域明细` 表演示了：

- A4 纵向、`fit_to_width:1`、`print_title_rows:"1:2"`（标题行+表头每页重复）、`row_page_breaks:[15]`；
- 27 行（标题+表头+24 行数据+合计）被分成 2 页：第 1 页 1–14 行，第 2 页 15–27 行且重复标题行、包含合计行（见下方两张预览图）；
- `wps_review_pdf` 返回的 `pages[].path` 指向真实 PNG，`has_more/next_start_page` 用于超过 `max_pages`（默认 4，最大 10）时分批查看。

![区域明细 PDF 第 2 页（重复标题行、含合计）](examples/demo/preview-regional-detail-2.png)

---

## 安全语义：预览 → 确认 → 备份 → 审计

```
Agent  tools/call wps_write_range { dry_run: true }   ← 默认
  │
  ├─ Node: JSON Schema 校验、路径解析、扩展名/系统目录/覆盖策略检查
  └─ PowerShell STA → WPS COM: 计算将变化的单元格与抽样
       返回 { dryRun: true, applied: false, changed_count, sample_changes, ... }   ← 什么都没改

Agent  tools/call wps_write_range { dry_run: false }  ← 显式确认
  │
  ├─ Backup-Workbook: SaveCopyAs → <dataDir>/backups/<时间>-<工作簿>-<tag>.xlsx（失败即中止）
  ├─ 通过 COM 批量写入/格式化/筛选/结构编辑/建图/保存/导出
  └─ 写入 audit.jsonl（含 backup 路径、耗时、dry_run/applied）
```

- **默认不写**：除只读工具外，所有工具（新建、写入、格式化、筛选、图表、保存、导出、打开、关闭、插入删除、合并、冻结、排序、自动列宽、工作表管理、改图）的 `dry_run` 默认值都是 `true`。
- **备份**：每次真实修改之前 `SaveCopyAs` 到备份目录；备份失败则报 `BACKUP_FAILED` 并中止。`wps_open_workbook` 在空会话里不涉及破坏性修改，不创建备份。
- **审计**：`audit.jsonl` 每行一条 JSON；`values` 只记录行列数、公式个数和 SHA-256 摘要，不保存业务单元格内容；图表标题等元数据会记录；`wps_review_pdf` 记录页数/渲染页数而不落图片内容。
- **路径护栏**：相对路径以 `DESKCAP_WORKSPACE`（默认当前目录）为基准；禁止打开/写入系统盘根目录以及 `SystemRoot`、`ProgramFiles`、`ProgramFiles(x86)`、`ProgramW6432`、`ProgramData` 下的文件；扩展名不符直接拒绝。
- **不静默覆盖**：目标文件/目录已存在时拒绝并返回 `FILE_EXISTS` / `PATH_IS_DIRECTORY`，除非显式 `overwrite:true`。
- **宏安全**：`wps_open_workbook` 在打开期间强制 `AutomationSecurity = msoAutomationSecurityForceDisable`，`finally` 恢复；DeskCap 没有任意脚本/VBA/公式注入执行入口。
- **会话隔离**：默认先尝试连接已有 `KET.Application`，连不到就启动独立隐藏实例；`DESKCAP_FORCE_NEW=1` 强制独立实例；`DESKCAP_REQUIRE_CLEAN=1` 检测到已有自动化对象时直接拒绝（demo / e2e 用）；`DESKCAP_REQUIRE_OWNED=1` 禁止附着已有实例。独立实例在服务关闭时退出，不保存未保存的更改。
- **非目标**：不执行 VBA/宏，不运行任意 Office 命令，不访问网络；不替代操作系统沙箱（Agent 以当前用户身份运行，仍应只连接可信的 MCP 服务器）。

更多威胁模型与边界见 [docs/safety.md](docs/safety.md)。

---

## 快速开始

**环境要求**：Windows 10/11；Node.js ≥ 20；已安装 WPS Office（系统注册了 `KET.Application` COM 对象，至少包含 WPS 表格）；Windows PowerShell 5.1；`wps_review_pdf` 使用系统自带的 `Windows.Data.Pdf`（WinRT，Windows 10/11 均可用）。

```powershell
# 在仓库目录执行
npm test            # 38 个单元测试，不启动 WPS（协议/参数校验/路径策略/工具定义/CLI）
npm run test:e2e    # 2 个真实 WPS 端到端测试（0.1 回归 + 0.2 特性；需没有正在运行的 WPS 自动化对象）
npm run test:all    # 单元 + 端到端
npm run demo        # 在隐藏 WPS 实例中生成完整示例：xlsx + 2 个 PDF + 预览 PNG + 备份 + 审计
npm run doctor      # 读取当前 WPS 会话状态（JSON）
```

没有 `npm install` 步骤：运行时零第三方依赖，只需要 Node 内置模块 + Windows PowerShell。

Demo 产物（每次运行重建 `examples/demo/`，目录中有 `.deskcap-demo` 标记）：

| 产物 | 说明 |
| --- | --- |
| [quarterly-review.xlsx](examples/demo/quarterly-review.xlsx) | 真实 WPS 保存的 xlsx：2 张工作表（`销售看板`、`区域明细`）、公式、边框、数字格式、表头/合计样式、清除后的 AutoFilter、嵌入图表 |
| [quarterly-review.pdf](examples/demo/quarterly-review.pdf) | A4 横向、`fit_to_width/height=1`、打印区 `A1:T18`，1 页看板 PDF（含表格+SUMIF 汇总+柱状图） |
| [regional-detail.pdf](examples/demo/regional-detail.pdf) | A4 纵向、重复标题行 1–2、手工分页 `[15]`，2 页区域明细 PDF |
| [demo-result.json](examples/demo/demo-result.json) | 一次成功运行的机器可读摘要（服务器暴露 20 工具、demo 用到其中 19 个、61 次 MCP 调用、33 个备份、61 条审计、文件大小与 SHA-256） |
| [preview-sales-dashboard-1.png](examples/demo/preview-sales-dashboard-1.png) · [preview-regional-detail-1.png](examples/demo/preview-regional-detail-1.png) · [preview-regional-detail-2.png](examples/demo/preview-regional-detail-2.png) | `wps_review_pdf` 实际渲染页 PNG 的拷贝，随仓库提供以便直接查看 |
| `examples/demo/.deskcap-data/` | 运行产生的 `audit.jsonl` 与 `backups/`（每次 demo 重建；已在 `.gitignore` 中） |

> `npm run test:e2e` 和 `npm run demo` 使用 `DESKCAP_FORCE_NEW=1` + `DESKCAP_REQUIRE_CLEAN=1`：如果检测到已经运行的 WPS 自动化对象会拒绝执行（e2e 会自动 skip 并提示），不会去动你正在编辑的表格。先保存并关闭 WPS 再跑最稳妥；日常使用不受此限制（默认会连接已有 WPS）。

---

## 接入任意 MCP 客户端

在 MCP 客户端里注册一个 **stdio** 服务器，指向本仓库的 `bin/deskcap.mjs`：

```json
{
  "mcpServers": {
    "deskcap-wps": {
      "command": "node",
      "args": ["C:/path/to/deskcap/bin/deskcap.mjs", "serve"],
      "env": {
        "DESKCAP_WORKSPACE": "C:/work/reports"
      }
    }
  }
}
```

- `command` 可以写 `node`（需在 `PATH` 中）或 Node 可执行文件绝对路径；`args` 用**绝对路径**指向 `bin/deskcap.mjs`。
- 客户端若支持 `env`，至少设置 `DESKCAP_WORKSPACE`，让相对输出路径落在一个可控目录；`DESKCAP_DATA_DIR` 可选（默认 `%LOCALAPPDATA%\DeskCap`）。
- Claude Desktop / Codex / Cursor / DSH 等客户端的具体配置文件位置与示例见 [docs/integrations.md](docs/integrations.md)。
- Agent 首次调用建议：`wps_status` → `wps_open_workbook`/`wps_new_workbook` → 读 → 写前先看预览 → 再 `dry_run:false` → `wps_export_pdf` → `wps_review_pdf` 看图。

### 环境变量

| 变量 | 默认 | 说明 |
| --- | --- | --- |
| `DESKCAP_DATA_DIR` | `%LOCALAPPDATA%\DeskCap`（无则 `~/.deskcap`） | `audit.jsonl`、`backups/`、`previews/` 的存放目录 |
| `DESKCAP_WORKSPACE` | 当前工作目录 | 相对文件路径（保存/导出/打开/回看的 path/pdf_path）的解析基准 |
| `DESKCAP_FORCE_NEW` | 未设置 | 设为 `1`：总是启动独立隐藏 WPS，不附着已有实例 |
| `DESKCAP_REQUIRE_CLEAN` | 未设置 | 设为 `1`：已存在可自动化 WPS 对象时报 `WPS_ALREADY_RUNNING`（demo/e2e 默认启用） |
| `DESKCAP_REQUIRE_OWNED` | 未设置 | 设为 `1`：已有 WPS 在运行时拒绝附着（报 `ATTACH_FORBIDDEN`） |
| `DESKCAP_DEBUG` | 未设置 | 设为 `1`：桥接错误消息附带 PowerShell 脚本行号，便于排查 |

### 命令行直调（不经 MCP 客户端）

```powershell
node bin/deskcap.mjs --help
node bin/deskcap.mjs doctor
node bin/deskcap.mjs call wps_status
node bin/deskcap.mjs call wps_read_range '{\"range\":\"A1:C4\"}'

# 预览（默认 dry_run:true，不写盘）
node bin/deskcap.mjs call wps_export_pdf '{\"output_path\":\"report.pdf\"}'

# 确认后才导出到 DESKCAP_WORKSPACE/report.pdf（已存在则需 overwrite:true）
'{\"output_path\":\"report.pdf\",\"dry_run\":false}' | node bin/deskcap.mjs call wps_export_pdf -

# 0.2 导出（带排版）→ 回看 PDF 页面
node bin/deskcap.mjs call wps_export_pdf '{\"sheet\":\"Sheet1\",\"output_path\":\"laid-out.pdf\",\"layout\":{\"paper_size\":\"A4\",\"orientation\":\"landscape\",\"fit_to_width\":1,\"print_title_rows\":\"1:1\"},\"dry_run\":false}'
node bin/deskcap.mjs call wps_review_pdf '{\"pdf_path\":\"laid-out.pdf\",\"max_pages\":2,\"width\":1200}'
```

退出码：`0` 成功；`1` 工具/运行错误；`2` 用法或参数 JSON 错误。

---

## 目录结构

```
deskcap/
├─ bin/deskcap.mjs          CLI 入口（无参 = MCP stdio server；doctor/call/demo）
├─ src/
│  ├─ server.mjs            JSON-RPC 2.0 分发、MCP 握手、工具调用、图片回看 content 封装与审计
│  ├─ tools.mjs             20 个工具定义、JSON Schema、参数校验、A1 记号/颜色/布局/边框校验
│  ├─ policy.mjs            数据目录、路径解析/存在性检查、保护区判定、覆盖策略、审计摘要
│  ├─ bridge.mjs            Node ↔ PowerShell STA 桥（长驻子进程、按序应答、超时/关闭）
│  ├─ pdf.mjs               wps_review_pdf：调用 render-pdf.ps1、收集 PNG、生成 MCP 图片块摘要
│  └─ client.mjs            轻量 MCP stdio 客户端（demo 与 e2e 测试使用）
├─ ps/
│  ├─ bridge.ps1            WPS COM 桥（ASCII-only，兼容 PowerShell 5.1；20 个 action 的固定分发）
│  └─ render-pdf.ps1        Windows.Data.Pdf WinRT 渲染脚本（ASCII-only，把 PDF 页转 PNG）
├─ scripts/
│  ├─ demo.mjs              真实 WPS 0.2 端到端演示（建表→结构/工作表/图表→排版导出→看图→关闭/重开校验）
│  ├─ make-icons.mjs        生成文档/演示用 PNG 图标
│  └─ probe-upstream.mjs    只读探测上游 wps-office-mcp（tools/list/连接状态）
├─ test/
│  ├─ unit/                 38 个单元测试（tools / policy / protocol）
│  └─ e2e/                  2 个真实 WPS 端到端测试（0.1 回归 + 0.2 特性）
├─ examples/demo/           demo 产物、结果摘要与回看预览 PNG
├─ docs/                    工具参考、架构、客户端集成、安全模型、上游对比与截图
└─ package.json
```

---

## 测试与已验证结果

最近一次本机验证（Windows + WPS 表格 COM `KET.Application`，版本字符串 `Microsoft Excel 12.0`）：

| 检查 | 结果 |
| --- | --- |
| `npm test` | **38 / 38 通过**（工具定义/参数校验、路径策略、协议、真实子进程 stdio 握手/错误处理/CLI） |
| `npm run test:e2e` | **2 / 2 通过**：0.1 回归 + 0.2 全链路（打开/写入/格式化+边框/autofit/冻结/增强图表+列改删/编辑/删除/排序/合并/工作表复制改名移动隐藏显示删除/PDF 排版+回看/关闭重开/只读保护/审计备份） |
| `npm run demo` | 成功：服务器暴露 20 个工具、demo 实际调用其中 19 个（`wps_insert_delete` 由 E2E 覆盖）、**61 次 MCP 调用**、33 个备份、61 条审计；`quarterly-review.xlsx` 18,344 字节；计算合计 213,135 与预期一致；`quarterly-review.pdf` 1 页 82,645 字节；`regional-detail.pdf` 2 页 41,317 字节 |
| 视觉回看 | `preview-sales-dashboard-1.png`（2100×1485）、`preview-regional-detail-1/2.png`（1650×2334）均为真实渲染页；第 2 页标题行+表头重复且合计行完整 |
| 审计/回滚 | `audit.jsonl` 含 19 个被演示工具的成功记录、dry-run/apply 标志和备份路径，不落业务单元格内容；`backups/` 33 个 `.xlsx` 快照 |

---

## 已知限制与路线

- **仅 Windows + WPS 表格**：依赖 `KET.Application` COM；不驱动 WPS 文字/演示，也不支持 macOS/Linux 或纯 WPS 个人版无 COM 的环境。
- **每进程/每请求 90 秒超时**：大型工作簿保存/导出可能超过 90 秒（`WpsBridge` 默认 `timeoutMs=90000`）；超大表请拆分区域或分批操作。
- **单次读写上限 4,000 格**：写入是二维矩形，不能跨表写；不支持条件格式、数据透视表、数组公式/动态数组校验；公式语法由 WPS 自身校验。
- **结构编辑是“整行/整列”级别**：`wps_insert_delete` 不提供局部单元格移位；删除行列导致 `#REF!` 属于 WPS 原生行为。
- **冻结窗格的 WPS quirk**：请求冻结 2 行及以上时 `ActiveWindow.SplitRow` 回读可能为 1（`ScrollRow` 体现实际冻结）；以 `rows` 与 `frozen` 为准并用回看/截图确认。
- **筛选字段是 1-based 偏移**：`field:2` 表示区域第 2 列，且筛选基于区域首行作为表头。
- **图表**：支持 column / bar / line / pie 与基础样式（标题、图例、数据标签、轴标题、位置/尺寸、类型/数据源）；不支持次坐标轴、趋势线、组合图、样式主题微调。
- **PDF 导出**：沿用 WPS 打印分页；`row_page_breaks` 与自动分页叠加时具体断点以 WPS 输出为准；`wps_review_pdf` 只负责真实渲染回看，不自动判断“内容是否正确”。
- **PDF 回看输出成本**：每页 PNG 以 base64 放进 MCP image block；默认最多 4 页、10 页上限，每页默认宽 1200 px。超大页面/更多页请显式控制 `max_pages/width` 并分批。
- **打开工作簿的安全边界**：强制禁用宏，但不做文件内容杀毒/公式沙箱；只打开可信来源的工作簿。`.xlsm/.xls/.et` 可打开但另存只支持 `.xlsx`。
- **多工作簿语义**：`workbook`/`sheet` 省略时作用于当前活动对象；`wps_manage_sheets`/`wps_freeze_panes` 等会激活目标表。脚本化长流程建议显式传 `sheet`。
- **无跨进程会话锁；`backups/` 无自动清理**；未捕获 SIGINT/SIGTERM 做优雅关闭（强杀后可能残留隐藏 WPS 进程）。
- **路线（0.3+）**：可配置超时/备份保留策略与自动清理；条件格式与数据透视；图表更多类型/样式；WPS Writer / Presentation 垂直版；多工作簿并发与会话锁；npm / winget 打包与 MCP Registry 元数据。

---

## 文档

- [docs/tools.md](docs/tools.md) — 20 个工具参数、默认值、返回结构、错误码、回看闭环与调用示例
- [docs/architecture.md](docs/architecture.md) — 组件、时序图、请求生命周期、PDF 回看管线、错误模型、进程清理
- [docs/integrations.md](docs/integrations.md) — 接入 Claude Desktop / Codex / Cursor / DSH 等 MCP 客户端
- [docs/safety.md](docs/safety.md) — 威胁模型、保证与保证不了的事、数据流、应急处理
- [docs/comparison.md](docs/comparison.md) — 与 dsh-plugin-wps-office / lc2panda/wps-skills 的本机实测对比与定位
- [SECURITY.md](SECURITY.md) — 安全报告与设计约束
- [CHANGELOG.md](CHANGELOG.md) — 版本记录

## License

[MIT](LICENSE)
