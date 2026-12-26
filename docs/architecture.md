# DeskCap 架构

## 组件

```
┌─────────────────────────────┐
│  MCP 客户端 / Coding Agent  │   Claude Desktop · Codex · Cursor · DSH · Cline …
└──────────────┬──────────────┘
               │ JSON-RPC 2.0（stdio, 换行分隔）
┌──────────────▼──────────────┐
│  bin/deskcap.mjs            │   CLI：serve / doctor / call / demo
└──────────────┬──────────────┘
┌──────────────▼──────────────┐
│  src/server.mjs             │   initialize · ping · tools/list · tools/call
│  src/tools.mjs              │   20 个工具：Schema 校验、A1/颜色/公式/布局/边框检查
│  src/policy.mjs             │   路径/存在性/覆盖/保护区、数据目录、audit.jsonl
│  src/pdf.mjs                │   wps_review_pdf：调用 render-pdf.ps1 并收集页图
└──────────────┬──────────────┘
               │ WpsBridge：JSON 行（@@DESKCAP@@ 前缀）经子进程 stdin/stdout
┌──────────────▼──────────────┐
│  ps/bridge.ps1              │   Windows PowerShell 5.1，-STA，一次一个 WPS
│  ps/render-pdf.ps1          │   Windows.Data.Pdf WinRT 逐页渲染（不经 WPS）
│  src/bridge.mjs             │   长驻 worker、按序应答、超时/关闭/重启
└──────────────┬──────────────┘
               │ COM（KET.Application）
┌──────────────▼──────────────┐
│  WPS 表格进程               │   独立隐藏实例（默认优先）或附着已打开的 WPS
└─────────────────────────────┘
```

### Node 层（`src/`）

- **stdin/stdout 只跑协议**：`runStdioServer` 用 `readline` 逐行读取 JSON-RPC 消息；响应单行写回 stdout；日志/错误只走 stderr。每个请求独立异步处理并按 `id` 写回响应，不保证 JSON-RPC 响应顺序；但 PowerShell worker 按到达顺序逐个执行工具动作，因此同一个 MCP 会话中的工具调用实际按发送顺序串行生效。
- **`createRuntime`**：解析 `DESKCAP_DATA_DIR` → `ensureDirSync` → 创建 `audit` logger 与 `WpsBridge`。`executeTool` 的职责顺序：
  1. 查工具定义（未知 → RpcError `-32602`）。
  2. `tool.validate(rawArgs)`：JSON Schema 子集校验 + 业务校验（A1 记号、矩形数组、公式/单元格/颜色/Sheet 名等）；失败审计并抛 `-32602`。
  3. 路径解析/策略：`wps_export_pdf`、带 `path` 的 `wps_save_workbook` 用 `resolveUserPath` + `checkOverwrite`；`wps_open_workbook`、`wps_review_pdf` 用 `resolveExistingPath`（必须存在且为普通文件，仍拒绝保护区）；`PolicyError` 转成 `isError:true` 工具结果并写审计，**不启动 COM**。
  4. 分发：`wps_review_pdf` 走 `reviewPdf()`（`src/pdf.mjs` → `ps/render-pdf.ps1`），不经过 WPS 桥；其余工具 `bridge.request(tool.action, args)` 发往 PowerShell COM 桥。
  5. 成功/失败都写 `audit.jsonl`；普通成功结果封装成 `{ isError:false, content:[{type:"text",text:JSON}], structuredContent: result }`；`wps_review_pdf` 成功时 `content` 为 `[text JSON 摘要, {type:"image",data:<base64 PNG>,mimeType:"image/png"}, ...]`，`structuredContent` 为不含 base64 的摘要，审计只记 `page_count/rendered_pages` 等摘要。
- **`policy.mjs`**：
  - `getDataDir(env)`：`DESKCAP_DATA_DIR` 非空白优先 → `%LOCALAPPDATA%\DeskCap` → `~/.deskcap`。
  - `assertNotSystemPath(target, env)`：`path.resolve` 后小写比较，拒绝驱动器根、`SystemRoot`、`ProgramFiles`、`ProgramFiles(x86)`、`ProgramW6432`、`ProgramData` 及其子路径（前缀比较带路径分隔符；`C:\Program FilesSibling` 不会被误伤）。
  - `resolveUserPath(value, {env,cwd,allowedExt})`：拒绝非字符串/空串/NUL；`~` 展开；相对路径基于 `DESKCAP_WORKSPACE || cwd`；`path.resolve` 规整；有 `allowedExt` 时校验小写扩展名；最后 `assertNotSystemPath`。错误码 `INVALID_PATH` / `PROTECTED_PATH`。
  - `resolveExistingPath(value, {env,cwd,allowedExt})`：同上去规范化后 `statSync`，必须存在且 `isFile()`；不存在 `FILE_NOT_FOUND`，目录 `PATH_IS_DIRECTORY`；用于 `wps_open_workbook` 与 `wps_review_pdf`。
  - `checkOverwrite(target, overwrite)`：目录（无论 overwrite）→ `PATH_IS_DIRECTORY`；文件存在且非 overwrite → `FILE_EXISTS`。
  - `summarizeArgs(tool, args)`：审计用参数摘要。`wps_write_range` 的 `values` 只保留 `{rows, cols, formulas, sha256: sha256(JSON)[0..16]}`，避免把业务数据写进日志；图表/格式/筛选/布局保留可读的选项元数据（`layout` 只记归一化后的排版参数）。
  - `createAuditLogger(dataDir)`：`audit.jsonl` 追加 `{ts, ...record}`；写失败只在控制台警告一次，**绝不因为审计写失败而中断业务**（数据目录本身不可写时由 `ensureDirSync` 提前失败）。
- **`tools.mjs`**：20 个工具的名称、描述、严格 JSON Schema（`additionalProperties:false`、枚举、范围、长度）、`validate` 函数。`A1_RE` 不匹配换行/控制字符；单格模式禁止冒号区域；`normalizeHexColor` 接受 `#RRGGBB`/`RRGGBB`；工作表名禁止 `\ / ? * [ ] :` 且 ≤31 字符；`validatePdfLayout` 校验排版字段、取值范围及 `sheet` 约束；`normalizeBorders` 校验边框预设/线型/颜色。
- **`bridge.mjs`**：
  - `WpsBridge.start()` 仅在 Windows 上启动（否则 `UNSUPPORTED_PLATFORM`）；查找 `%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe`，找不到退回 `powershell.exe`；参数 `-NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -File ps/bridge.ps1`。
  - 子进程环境继承 `process.env`，但 `DESKCAP_DATA_DIR` 使用 Node 已解析的 `dataDir` 覆盖，确保两边一致。
  - 每个请求分配递增 `id`（`r1`, `r2`…），默认 90s 超时（`BRIDGE_TIMEOUT`）；子进程意外退出时所有 pending 以 `BRIDGE_EXITED` 拒绝；桥接需要重启时下次请求自动 `start()`。
  - `close()`：发送 `{action:"shutdown"}` 并关闭 stdin 等待退出（最长 8 秒）；超时后 `child.kill()` 兜底（再等 2 秒）。
  - 非前缀 stdout 行被收集为 `strayStdout`，不参与协议。

### PowerShell 层（`ps/bridge.ps1`）

设计要点：

- **ASCII-only**：Windows PowerShell 5.1 对无 BOM 的 UTF-8 源码解析不可靠，因此脚本只用 ASCII，中文通过 JSON 数据（UTF-8）在 Node 与 PowerShell 之间传递。
- **长驻 STA worker**：`Console.InputEncoding/OutputEncoding` 设为无 BOM UTF-8；循环 `[Console]::In.ReadLine()`，解析 JSON 请求 `{id, action, params}`，调用 `Invoke-Action`，用 `Send-Response` 输出 `@@DESKCAP@@{...}`（`ConvertTo-Json -Depth 30 -Compress`）。错误编码进 `@@CODE@@message` 字符串（`Fail`），由顶层捕获并返回 `{ok:false,error:{code,message}}`。
- **会话对象**：`$script:App` 与 `$script:Owned` 缓存在 worker 内；隐藏实例 `Visible=false`、`DisplayAlerts=false`；关闭时仅当 `$script:Owned` 才 `Quit()`（绝不影响附着的用户实例）。
- **连接选择**（`Get-App`）：
  - `DESKCAP_REQUIRE_CLEAN=1` 且已有 `KET.Application` ROT 对象 → `WPS_ALREADY_RUNNING`；
  - `DESKCAP_FORCE_NEW=1` 跳过附着，直接创建；
  - 否则尝试 `Marshal.GetActiveObject('KET.Application')`：存在则附着（若 `DESKCAP_REQUIRE_OWNED=1` → `ATTACH_FORBIDDEN`）；不存在则 `New-Object -ComObject KET.Application`。
- **备份**（`Backup-Workbook`）：`<dataDir>/backups/<yyyyMMdd-HHmmss-fff>-<工作簿名>-<tag>.<ext>`；工作簿名保留 Unicode 字母/数字（中文文件名可读），其余字符替换 `_`；`SaveCopyAs` 后验证文件存在否则 `BACKUP_FAILED`。
- **区域读取**：`Get-RangeOrFail` 用 `return ,$ws.Range($spec)` 防止 PowerShell 把多单元格 COM Range 展开成 cell 数组（曾导致 `Range.Address` 重载异常）。
- **公式写入**：先把整个二维数组交给 `target.Value2`（失败则逐格赋 `Value2`），再对每个 `=` 开头的字符串显式设 `.Formula`；写后从 COM 读回 `verified`（格式工具）。
- **0.2 action**：`Invoke-Action` 分发已扩展到 20 个固定 action（新增 open_workbook / close_workbook / insert_delete / merge_cells / freeze_panes / sort_range / autofit / manage_sheets / list_charts / edit_chart）；没有任何任意脚本执行入口。打开工作簿时临时强制 `AutomationSecurity` 禁用宏并在 `finally` 恢复。
- **PDF 排版**：`Invoke-ExportPdf` 在备份后应用 `layout`（纸张/方向/边距/缩放或 fit/打印区/重复标题行列/居中/网格线/行标题/手工行分页），导出为 PDF 并读回 `page_setup`；失败返回 `PDF_LAYOUT_FAILED`。手工分页通过 `Rows(n).PageBreak = xlPageBreakManual` 设置，`row_page_breaks: []` 清除该表所有手工分页符。
- **PDF 回看**：`src/pdf.mjs` 启动独立的 `powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File ps/render-pdf.ps1 -PdfPath … -OutDir … -StartPage … -MaxPages … -Width …`（参数通过 CLI 传入，stdin 为 `ignore`，`windowsHide:true`）；脚本用 `Windows.Data.Pdf.PdfDocument` + `Windows.Storage.StorageFile` 逐页渲染为 `page-001.png…` 并输出单行 JSON。Node 解析 stdout 最后一个 `{` 开头 JSON 行，校验 PNG 签名，读取文件并 base64 编码成 MCP image blocks。输出目录在 `<dataDir>/previews/<yyyyMMdd-HHmmss-fff>-<rand>/`。错误：脚本缺失 `PDF_RENDER_UNAVAILABLE`、非 Windows `UNSUPPORTED_PLATFORM`、渲染进程超时 `PDF_RENDER_TIMEOUT`（默认 90s）、启动/解析/结果异常 `PDF_RENDER_FAILED`。

### 请求生命周期（写操作）

```mermaid
sequenceDiagram
    participant A as Agent/MCP client
    participant N as Node runtime
    participant P as PowerShell STA bridge
    participant W as WPS (KET.Application)
    A->>N: tools/call wps_write_range (dry_run omitted → true)
    N->>N: 参数校验 + 策略检查
    N->>P: {action:"write_range", params}
    P->>W: 读取旧值 + 计算 diff（不写入）
    W-->>P: old values
    P-->>N: dryRun:true, changed_count, sample_changes
    N->>N: audit.jsonl 追加（dry_run:true）
    N-->>A: isError:false + structuredContent
    A->>N: tools/call 同参数 + dry_run:false
    N->>P: {action:"write_range", dry_run:false}
    P->>W: SaveCopyAs → backups/…xlsx
    P->>W: Value2 / Formula 写入
    P-->>N: applied:true, backup path
    N->>N: audit.jsonl 追加（applied:true, backup）
    N-->>A: 成功结果
```

### 错误模型

| 层 | 机制 | 示例 |
| --- | --- | --- |
| JSON 解析 | `-32700`，`id:null` | 非法 JSON 行 |
| JSON-RPC 信封/批量 | `-32600` | 数组批量请求、缺少 `jsonrpc:"2.0"` |
| 方法 | `-32601` | `resources/list` |
| 工具名/参数校验 | `-32602`（不进入 COM） | 未知工具、`values` 不是矩形、`range:"A1\n"` |
| Node 路径策略 | 工具结果 `isError:true`，`structuredContent.error.code` | `PROTECTED_PATH`、`FILE_EXISTS`、`INVALID_PATH` |
| PowerShell/COM | 工具结果 `isError:true` | `WPS_ALREADY_RUNNING`、`SHEET_NOT_FOUND`、`BACKUP_FAILED` |
| 桥进程 | 工具结果 `isError:true` | `BRIDGE_TIMEOUT`、`BRIDGE_EXITED`、`BRIDGE_SPAWN_FAILED` |

### 进程与生命周期

- **MCP 客户端启动服务** → Node 进程只监听 stdin；第一个真正需要 WPS 的调用才启动 PowerShell worker → `Get-App` 时才决定附着还是启动隐藏 WPS。不会在 `initialize` / `tools/list` 阶段触碰 WPS。
- **服务关闭**（stdin 输入结束 / MCP 客户端关闭管道）：`runStdioServer` 等待所有在途请求落盘后调 `runtime.close()` → 桥发 `shutdown` → 若有自建 WPS 实例则 `Workbooks.Close()` + `Quit()`（不保存）→ PowerShell 退出 → Node 退出。未单独捕获 SIGINT/SIGTERM；若进程被强杀，自建的隐藏 WPS 可能残留，重新运行 `deskcap doctor` 或手动结束隐藏的 WPS/ET 进程即可。
- **会话之间不共享状态**：每个 MCP 服务进程有自己的 PowerShell worker 和 WPS 实例；备份/审计目录可以相同，通过文件名时间戳区分。
- **演示 / 测试隔离**：`scripts/demo.mjs`、`test/e2e/wps.e2e.test.mjs` 与 `test/e2e/wps-02.e2e.test.mjs` 各自设置 `DESKCAP_WORKSPACE`、`DESKCAP_DATA_DIR` 为临时/专用目录，并设置 `DESKCAP_FORCE_NEW=1`、`DESKCAP_REQUIRE_CLEAN=1`；demo 的输出目录有 `.deskcap-demo` 标记文件，`prepareOutDir` 只清理带标记的目录（默认 `examples/demo`，也接受显式 `deskcap demo <dir>`，拒绝非空无标记目录）。

### 扩展新的办公垂直能力

0.2 仍只实现 WPS 表格（20 个工具）。按现有结构扩展 WPS 文字/演示的建议路径：

1. `ps/` 新增独立脚本（如 `writer.ps1`）或按 action 分派，复用统一的请求/响应信封与 `Fail` 编码约定；
2. Node 侧新增 `WriterBridge`（可抽象出通用 `PowerShellBridge` 基类）；
3. `tools.mjs` 用不同前缀（如 `wps_writer_*`）注册工具，保持严格 Schema 与 `dry_run:true` 默认；
4. `policy.mjs` 的路径/覆盖/审计摘要按工具扩展，审计继续避免记录正文内容；
5. 新垂直能力都应遵循同一“预览 → 显式应用 → 备份 → 审计”生命周期，并补齐独立的 e2e 测试。
