# 接入 MCP 客户端

DeskCap 是标准的 **stdio MCP 服务器**：客户端启动 `node <绝对路径>/bin/deskcap.mjs serve`，通过 stdin/stdout 交换换行分隔的 JSON-RPC 2.0 消息。任何支持“本地 stdio MCP 服务器”的客户端都可以接入。

## 通用配置

以下占位符替换成你的真实路径：

- `C:/path/to/deskcap`：本仓库所在目录（Windows 下用绝对路径；JSON 里用 `/` 或 `\\` 都可以）。
- `C:/work/reports`：希望 Agent 默认读写的输出目录（`DESKCAP_WORKSPACE`）。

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

要点：

- 如果客户端找不到 `node`（双击启动的 GUI 应用常见），把 `command` 改成 Node 可执行文件的绝对路径（用 `where node` 查看）。
- 路径含空格时 `args` 里的字符串原样写即可，由客户端负责进程参数转义。
- 可选环境变量：`DESKCAP_DATA_DIR`（审计、备份与 PDF 预览图目录，默认 `%LOCALAPPDATA%\DeskCap`）、`DESKCAP_FORCE_NEW=1`（总是独立隐藏 WPS，绝不附着已有 WPS）、`DESKCAP_REQUIRE_OWNED=1`（已有 WPS 时拒绝附着）、`DESKCAP_REQUIRE_CLEAN=1`（已有 WPS 自动化对象时直接报错，demo/e2e 使用）、`DESKCAP_DEBUG=1`。完整列表见 [README](../README.md#环境变量)。
- 客户端需要支持 MCP 的 `image` content block（PNG base64）才能把 `wps_review_pdf` 的页面图展示给多模态模型；即便模型只读文本结果，`structuredContent.pages[].path` 也指向落盘的 PNG 文件。

---

## Claude Desktop

配置文件位置：

- Windows：`%APPDATA%\Claude\claude_desktop_config.json`
- macOS：`~/Library/Application Support/Claude/claude_desktop_config.json`（注意：DeskCap 本身只能在 Windows 上运行，macOS 客户端无法调用本机 WPS）

把上面的 `mcpServers` 合并进现有 JSON，保存后**完全退出并重启 Claude Desktop**。在输入框的工具/连接器菜单里应能看到 `deskcap-wps` 及其 20 个工具。

```json
{
  "mcpServers": {
    "deskcap-wps": {
      "command": "node",
      "args": ["C:/path/to/deskcap/bin/deskcap.mjs", "serve"],
      "env": {
        "DESKCAP_WORKSPACE": "C:/work/reports",
        "DESKCAP_DATA_DIR": "C:/Users/you/AppData/Local/DeskCap"
      }
    }
  }
}
```

## Codex CLI

在 `~/.codex/config.toml` 增加（Windows 路径用单引号或双引号字符串；不同 Codex 版本字段名可能略有差异，以本机 `codex mcp --help` 为准）：

```toml
[mcp_servers.deskcap-wps]
command = "node"
args = ["C:/path/to/deskcap/bin/deskcap.mjs", "serve"]
env = { DESKCAP_WORKSPACE = "C:/work/reports" }
```

也可以用命令行注册：

```powershell
codex mcp add deskcap-wps --env DESKCAP_WORKSPACE=C:/work/reports -- node C:/path/to/deskcap/bin/deskcap.mjs serve
```

## Cursor

- 项目级：在项目根目录创建 `.cursor/mcp.json`。
- 全局：`%USERPROFILE%\.cursor\mcp.json`（Windows）。

内容使用与“通用配置”相同的 `mcpServers` 结构。保存后在 Cursor Settings → MCP 中确认 `deskcap-wps` 处于启用状态（绿色）。

## DSH / 其他客户端

DeepSeek Harness（DSH）以及其他支持 stdio MCP 的 Agent（Cline、Windsurf、Goose、OpenCode 等）：在客户端的 MCP 服务器设置里新建 stdio 服务器，按“通用配置”填写 command / args / env 即可。

- 客户端若要求手写 JSON，直接复制“通用配置”。
- 若使用命令行添加（例如 `dsh mcp add ...` 或 `claude mcp add ...`），确保最后一个参数是 `node` 和脚本绝对路径，中间不要插入 `--` 之外的未知选项。
- 用 `node C:/path/to/deskcap/bin/deskcap.mjs --help` 可以先确认脚本本身可运行。

---

## 让 Agent 正确使用 DeskCap

MCP 的 `initialize` 响应已经带了 `instructions`，主流客户端会把它注入系统提示。也可以在你的 Agent 规则/自定义指令里再加一段更严格的约束：

```text
你在操作真实的 WPS 表格，请遵守 DeskCap 工作流：
1. 不确定当前状态时先调用 wps_status。
2. 任何会修改文档/写文件的工具（新建、打开、写入、格式化、筛选、图表、改图、保存、导出、关闭保存、
   插入删除、合并、冻结、排序、自动列宽、工作表管理）都先用默认 dry_run:true 预览。
3. 检查预览（changed_count、sample_changes、affected_rows、目标路径、layout 等）确实符合用户意图后，
   才用相同参数加 dry_run:false 重试一次；不要跳过预览直接写。
4. 工具返回 isError:true 时读取 error.code 与 message 并调整参数；不要用同一参数反复重试。
5. 不要把用户的敏感单元格内容复述到聊天里，除非用户明确要求；审计日志只保存摘要。
6. 保存/导出前确认目标路径落在用户允许的目录（DESKCAP_WORKSPACE 之下）。
7. 需要改版面/导出 PDF 时：先用 wps_read_range 估算数据范围 → wps_export_pdf 带 layout 预览 →
   dry_run:false 导出 → 用 wps_review_pdf 看图检查列是否截断、分页是否断行、图表/合计是否完整；
   发现问题调整 layout 后用 overwrite:true 重导（会先备份旧文件）再回看。
8. 用 wps_close_workbook 结束工作：默认 save:false 丢弃未保存更改；要落盘用 save:true 或先显式
   wps_save_workbook（两者都会在关闭/保存前自动备份）。
```

### 对话示例

```text
用户：把 D:\work\reports\sales.xlsx 里的 A1:D10 按列宽做好看一点，再导出一份 PDF 到同目录。

Agent（工具调用）：
1. wps_status {}                                  → 确认当前会话状态
2. wps_open_workbook {"path":"D:/work/reports/sales.xlsx"} → 默认只出预览（exists:true、覆盖/打开计划）；
   dry_run:false 才真正打开（打开期间禁用宏；已打开则 already_open:true）
3. wps_format_range {"sheet":"Sheet1","range":"A1:D1","bold":true,"bg_color":"0F766E","font_color":"FFFFFF"}
   → 默认 dry_run:true，检查返回的 verified / 预览
4. wps_format_range {同参数, "dry_run":false}      → 真实修改（自动备份）
5. wps_autofit {"sheet":"Sheet1","target":"columns"} → 预览 → dry_run:false
6. wps_export_pdf {"sheet":"Sheet1","output_path":"D:/work/reports/sales.pdf","layout":{"paper_size":"A4","orientation":"landscape","fit_to_width":1,"print_title_rows":"1:1"}}
   → 预览（检查 exists、layout）
7. wps_export_pdf {同参数, "dry_run":false}        → 备份旧文件（若存在且 overwrite:true）→ 应用页面设置 → 导出
8. wps_review_pdf {"pdf_path":"D:/work/reports/sales.pdf","max_pages":2} → 返回 PNG 页图，检查版式
9. wps_close_workbook {"save":true}                → 需要落盘时保存并关闭（先备份）
```

> 0.1 版本不能通过 DeskCap 打开磁盘上已有的工作簿；0.2 起请使用 `wps_open_workbook`。`workbook`/`sheet` 参数用于在**当前 WPS 会话已打开的工作簿**里选择目标。如果 `wps_status` 显示 `workbook_count: 0`，可先 `wps_open_workbook` 打开已有文件，或 `wps_new_workbook` 新建。

### 常见问题排查

| 现象 | 原因与处理 |
| --- | --- |
| 客户端里看不到 `deskcap-wps` 工具 | 检查脚本绝对路径、`node` 是否在 PATH；在终端手动运行 `node bin/deskcap.mjs doctor` 看是否报错；重启客户端 |
| 返回 `WPS_ALREADY_RUNNING` | 只有在 `DESKCAP_REQUIRE_CLEAN=1`（demo/e2e）时出现：已有 WPS 自动化对象在运行。保存并关闭 WPS，或去掉该环境变量 |
| 返回 `ATTACH_FORBIDDEN` | 设置了 `DESKCAP_REQUIRE_OWNED=1` 且已有 WPS 在运行；关闭 WPS 或去掉该变量（或设 `DESKCAP_FORCE_NEW=1`） |
| 返回 `NO_WORKBOOK` | 当前 WPS 会话没有打开的工作簿；先打开文件或 `wps_new_workbook` |
| 返回 `SHEET_NOT_FOUND` / `WORKBOOK_NOT_FOUND` | 名字拼写/大小写不匹配（工作簿名或完整路径、工作表名）；先 `wps_status` 确认 |
| 返回 `FILE_EXISTS` / `PATH_IS_DIRECTORY` | 目标已存在或是目录；改路径或显式传 `overwrite:true`（建议先确认旧文件不再需要） |
| 返回 `FILE_NOT_FOUND` | `wps_open_workbook` / `wps_review_pdf` 的源文件不存在：检查路径、DESKCAP_WORKSPACE 与文件名 |
| 返回 `SHEET_EXISTS` / `PROTECTED_SHEET` / `SHEET_NAME_INVALID` | 工作表重名、试图删除最后一张表或隐藏最后一张可见表、名字含 `\ / ? * [ ] :` 或超过 31 字符 |
| 返回 `BACKUP_FAILED` | 写前备份失败（通常是路径/权限/数据目录问题）：操作已中止，修复 `DESKCAP_DATA_DIR` 权限或磁盘空间后重试 |
| 返回 `PDF_LAYOUT_FAILED` | 页面设置/导出/读回失败；检查 `layout` 字段、打印区、`row_page_breaks` 是否落在合法行、目标目录是否可写 |
| 返回 `PDF_RENDER_FAILED` / `PDF_RENDER_TIMEOUT` | PDF 损坏、受密码保护、页范围超出或渲染超时（默认 90s）；先用 WPS 打开确认 PDF 可读，减小 `max_pages/width` 或重试 |
| 返回 `PROTECTED_PATH` | 目标落在系统盘根或 Windows/Program Files/ProgramData 等保护区；换到工作目录 |
| 返回 `BRIDGE_TIMEOUT` | 单次操作超过 90 秒；拆分区域/文件，或等待 WPS 弹窗/恢复后重试 |
| 进程异常退出后 WPS 残留 | 被强杀的隐藏 WPS 可能还在；关闭对应隐藏的 WPS/ET 进程，或重新 `deskcap doctor` 触发新实例 |
| 导出的 PDF 有很多页或列被截断 | 整本工作簿导出沿用打印分页；指定 `sheet` 只导出单表，并用 `layout.fit_to_width`/`fit_to_height`、`print_area`、`orientation` 控制，导出后 `wps_review_pdf` 看图确认 |
| `wps_review_pdf` 返回的 `has_more:true` | 还有页面没返回；用 `next_start_page` 作为下一次的 `start_page` 继续看 |
