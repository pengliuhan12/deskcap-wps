# 安全模型与边界

DeskCap 的目标不是给 Agent “一个能跑任意 PowerShell 的工具”，而是把**受约束的 WPS 表格操作**通过 MCP 暴露出来。下面说明它保证什么、不保证什么，以及如何安全部署。

## 威胁模型

**保护对象**：本机上的 WPS 工作簿、其他用户文件、系统目录、审计记录。

**假设**：

- Agent / MCP 客户端是可能出错的（参数写错、误解意图、重复调用、尝试写入任意路径），但不是恶意的本地攻击者。
- 运行 DeskCap 的用户账户就是 WPS 打开文档所用的账户；DeskCap 不尝试做跨用户隔离。
- MCP 客户端通过 stdio 与服务通信，传输层由客户端和操作系统负责（非网络服务，不监听端口）。

**主要风险与缓解**：

| 风险 | 缓解 |
| --- | --- |
| Agent 未预览直接改坏表格 | 16 个修改类工具的 `dry_run` 默认 `true`（含打开/关闭、结构编辑、工作表管理与改图）；真实应用必须显式 `dry_run:false`；其余 4 个只读工具为 `wps_status`、`wps_read_range`、`wps_list_charts`、`wps_review_pdf`（`wps_review_pdf` 仅写渲染预览文件） |
| 写错后没有回退手段 | 每次真实写/改/保存/导出（含带 `save:true` 的关闭）前 `SaveCopyAs` 到 `backups/`；备份失败则中止该次操作（`BACKUP_FAILED`） |
| 删除/移动行、列或排序破坏公式引用 | 操作前预览提示；删除可能让 WPS 产生 `#REF!`，属于原生行为，恢复只能靠备份；`dry_run:true` 会先展示受影响范围 |
| 误删/误隐藏工作表 | 禁止删除最后一张表、禁止隐藏最后一张可见表；其他删除与改名/移动在应用前备份工作簿；`dry_run:true` 返回操作计划 |
| 打开带宏/外部链接的工作簿 | `wps_open_workbook` 在打开期间把 `AutomationSecurity` 强制设为 `ForceDisable`（`finally` 恢复）；**仍不防** WPS 解析恶意文件/对象本身的风险，不要打开不可信来源的工作簿 |
| 打印排版参数错误导致 PDF 截断/空白 | `layout` 在 Node 层做严格类型/范围校验；导出前备份，导出后读回 `page_setup`；用 `wps_review_pdf` 看真实渲染页再决定是否交付 |
| PDF 预览泄漏内容到磁盘/模型上下文 | `wps_review_pdf` 会在 `<DESKCAP_DATA_DIR>/previews/` 写出 PNG（含文档渲染内容），并把页图 base64 作为 MCP image block 发给客户端/模型；不要把预览目录或聊天记录暴露给未授权方，按敏感数据管理并及时清理 |
| 误覆盖已有报告/导出文件 | 目标已存在且未 `overwrite:true` 时返回 `FILE_EXISTS`；目录返回 `PATH_IS_DIRECTORY` |
| 相对路径越界或写系统目录 | 相对路径统一基于 `DESKCAP_WORKSPACE`；拒绝驱动器根、`SystemRoot`、Program Files、ProgramData 等（见 `src/policy.mjs`） |
| 扩展名欺骗（把 exe 写成 .pdf 等） | 保存只允许 `.xlsx`、导出只允许 `.pdf`；文件由 WPS 的 `SaveAs(51)` / `ExportAsFixedFormat(0)` 生成，不是文本改名 |
| 参数注入/命令注入 | 不拼接 shell 命令：Node 只启动固定参数的 PowerShell 脚本，请求通过 stdin 的 JSON 传输；WPS COM 调用由固定脚本的 action 分发表驱动，没有 eval/动态执行入口 |
| 误改用户正在编辑的 WPS 文档 | 默认优先附着已有 WPS（为了让 Agent 操作用户正打开的文件）；若希望完全隔离，设置 `DESKCAP_FORCE_NEW=1`（总是私有隐藏实例）或 `DESKCAP_REQUIRE_OWNED=1`；demo/e2e 使用 `DESKCAP_REQUIRE_CLEAN=1` 更严格地拒绝与已有 WPS 共存 |
| 敏感内容进入审计日志 | 审计摘要对 `wps_write_range.values` 只保存行列数、公式数量和 SHA-256 摘要，不保存单元格文本；`wps_read_range` 的返回内容不写审计；`wps_review_pdf` 只记页数、起始页、渲染页数、预览目录，不记图片内容或页面文字。**但**图表标题、筛选条件、数字格式、工作表名、布局参数、文件名/路径等元数据会记录 |
| 路径泄露到日志/错误 | 错误消息与审计包含工作簿/输出绝对路径；这是排查所需，但请按内部日志管理 |

## 明确不保证 / 非目标

- **不是操作系统沙箱**：PowerShell 桥、WPS 进程和 DeskCap 都以当前用户权限运行；如果 Agent 能直接执行 shell，它并不需要经过 DeskCap。DeskCap 只约束**通过这个 MCP 服务器**的操作。
- **不是恶意客户端的防护**：能连到该 MCP stdio 的客户端被信任；不要通过不可信桥接把 stdio 暴露给远程未认证调用者。
- **不执行任意宏/VBA**：DeskCap 不调用 `Application.Run`，也不修改 VBA 工程。`wps_open_workbook` 打开期间强制禁用宏，但 WPS 对工作簿内容的解析（公式、外部链接、DDE、嵌入对象、损坏文件）不在 DeskCap 沙箱内。
- **不验证工作簿内容**：打开的文件可能含损坏公式、外部链接、DDE 或恶意构造的对象；WPS 本身解析这些文件的风险不由 DeskCap 承担。
- **不防止用户/Agent 自己先打开危险文件**：`wps_status` 只列已打开工作簿的名称/路径/工作表/已用区域，不会主动打开磁盘文件。
- **不是备份系统**：`backups/` 是工作簿级 best-effort 快照（`SaveCopyAs`），当前无保留期/清理/异地副本；如果磁盘满或备份目录被清空，需要用户自行负责。
- **审计不可抵赖性有限**：`audit.jsonl` 只是本地文件，拥有该目录写权限的进程可以修改/删除；并非防篡改日志。
- **PDF 导出、排版与回看**：导出/排版沿用 WPS 的打印引擎，不保证图表/公式在所有 WPS 版本中渲染一致；`wps_export_pdf` 是整本工作簿或单表导出，不提供逐页任意选区导出。`wps_review_pdf` 用 Windows 自带 `Windows.Data.Pdf` 渲染，只负责把 PDF 变成 PNG，不判断内容语义是否正确；渲染图不能替代对源表数据的核对。
- **并发**：多个 DeskCap 服务进程各自操作各自（或附着的同一个）WPS；若两个进程附着同一个用户 WPS，同时修改可能互相覆盖。当前版本（0.2）不提供跨进程会话锁。
- **拒绝服务**：Agent 连续发起大量/大区域请求可导致 WPS 卡顿或 90 秒超时；4,000 格上限与 90 秒超时是仅有的硬限制，备份不会自动清理，可能占满磁盘。

## 数据流与落盘位置

1. **MCP 协议数据**：Agent → Node stdin；不写入日志（除审计摘要）。
2. **请求到桥**：Node → PowerShell stdin（同一台机器上的管道，不经过网络）；包含工具参数（如 `values` 原文、路径）。
3. **备份**：`<DESKCAP_DATA_DIR>/backups/<timestamp>-<workbook>-<tag>.<ext>`（工作簿当前状态；含业务数据）。
4. **PDF 预览图**：`<DESKCAP_DATA_DIR>/previews/<timestamp>-<rand>/page-NNN.png`（真实页面渲染，含文档内容）；`wps_review_pdf` 返回的 `preview_dir`/`pages[].path` 指向它们，并把 PNG base64 以内联 image content 返回给 MCP 客户端。
5. **审计**：`<DESKCAP_DATA_DIR>/audit.jsonl`（不含单元格内容或图片内容；含时间、工具名、摘要、耗时、结果、备份路径、错误；`review_pdf` 记录页数/渲染页数）。
6. **输出文件**：`wps_save_workbook.path`（.xlsx）与 `wps_export_pdf.output_path`（.pdf）；`wps_open_workbook.path`（只读打开源文件）；路径由 Agent 给定并经策略检查，相对路径基于 `DESKCAP_WORKSPACE`。
7. **stdout**：Node 进程只输出 JSON-RPC 响应（一行一条）；PowerShell 的所有诊断输出走 stderr，由 Node 捕获并在错误中截取尾部。

默认数据目录：`%LOCALAPPDATA%\DeskCap`（若无 `LOCALAPPDATA` 则 `~/.deskcap`）。可通过 `DESKCAP_DATA_DIR` 覆盖到权限受控的目录；将审计与备份放在只有授权用户可读写的 NTFS 目录中。

## 安全部署清单

- [ ] 在专用 Windows 用户或受控桌面会话中运行；不要在共享管理员桌面上处理不受信工作簿。
- [ ] 把 `DESKCAP_WORKSPACE` 指向专用工作目录（如 `C:\work\agent-reports`），而不是 `C:\Windows` 或整个用户主目录。
- [ ] 把 `DESKCAP_DATA_DIR` 放在有权限控制和备份的目录；定期归档/清理旧备份与 `previews/` 下的渲染图（两者都含业务数据）。
- [ ] 若处理敏感文档，Agent 侧同样启用会话日志/最小权限；不要把敏感内容粘到聊天中。
- [ ] 只在可信 MCP 客户端中注册；不要把 stdio 桥接到公网/不受信网络。
- [ ] 让 WPS 保持宏禁用；打开外来工作簿前先做病毒扫描。
- [ ] 关闭不用的 DeskCap 服务；异常退出后检查并清理残留的隐藏 WPS/ET 进程。
- [ ] 在把 `overwrite:true` 写入 Agent 系统提示前，确认已有文件确实可被覆盖。

## 备份与恢复

- 备份路径在每次成功应用的结果 `backup` 字段（`wps_save_workbook` 为 `backup`，导出的备份字段见工具文档）中返回，同时记入 `audit.jsonl`；文件名包含时间戳、工作簿名与动作标签（如 `write` / `format` / `filter` / `chart` / `chart-edit` / `insert-delete` / `merge` / `sort` / `autofit` / `manage-sheets` / `freeze` / `save` / `export-pdf` / `close-save`）。
- 恢复步骤（手动）：
  1. 在 WPS 中关闭当前工作簿；
  2. 从 `backups/` 复制对应快照覆盖原文件（或另存为新文件）；
  3. 重新打开并核对内容；必要时继续用 DeskCap 预览对比。
- 原始未保存的新工作簿（从未 `wps_save_workbook`）没有磁盘原件；备份仍会生成（基于未命名工作簿名），但关闭服务后若未保存则原始工作簿丢失——请先保存。

## 应急处理

- 发现 Agent 正在误操作：在客户端停止会话/取消工具调用；关闭该 MCP 服务器（关闭 stdin 或结束 Node 进程）。若隐藏 WPS 残留，结束对应的 WPS/ET 进程（先确认不是用户正在编辑的窗口）。
- 怀疑审计/备份目录被未授权访问：隔离该目录，轮换其中的敏感工作簿副本，并检查本机账户与 MCP 客户端配置。
- 发现安全缺陷：请勿在公开 issue 中粘贴真实工作簿或利用细节；按 [SECURITY.md](../SECURITY.md) 私下报告。
