# Security Policy

DeskCap 在真实的 Windows 桌面上操作 WPS 表格，安全边界是项目设计的核心部分。我们欢迎负责任的安全报告。

## Supported Versions

| Version | Supported |
| --- | --- |
| 0.2.x | ✅ 当前版本，接收安全修复 |
| 0.1.x | ❌ 不再单独维护安全修复（请升级 0.2.x） |

0.1.x 之前没有已发布版本。

## Reporting a Vulnerability

**请不要在公开 issue 中披露漏洞细节、PoC 或真实工作簿。**

- 首选：通过代码托管平台的 **Security → Report a vulnerability**（GitHub 私密漏洞报告）提交，仅维护者可见。
- 如果该渠道不可用，请通过仓库维护者资料页公布的私下联系方式联系，并在标题注明 `[SECURITY] deskcap-wps`。

报告里请尽量包含：

1. 版本 / 提交号、Windows 版本、Node.js 版本、WPS 版本；
2. 受影响的组件（`src/policy.mjs`、`src/tools.mjs`、`src/server.mjs`、`src/bridge.mjs`、`src/pdf.mjs`、`ps/bridge.ps1`、`ps/render-pdf.ps1` 或客户端配置）；
3. 复现步骤与最小化的示例参数（**不要附真实敏感工作簿**，用合成数据复现）；
4. 影响评估：能绕过哪条约束（路径护栏、扩展名检查、`dry_run`、覆盖保护、审计脱敏、会话隔离等）；
5. 你建议的修复方向（可选）。

**响应目标**（尽力而为，开源维护者非全职）：3 个工作日内确认收到；7 个工作日内给出初步定级与计划；修复发布后在 CHANGELOG / GitHub Security Advisory 中致谢（除非你希望匿名）。

## 安全相关设计约束（In Scope）

以下绕过或缺陷属于安全报告范围：

- 在 `dry_run:true`（含默认值）时实际修改了工作簿、打开/关闭工作簿、导出文件，或 `wps_review_pdf` 在预览目录之外写盘/把任意非 PNG 内容当成图片返回；
- 真实写入、格式化、筛选、图表/改图、导出、保存或 `wps_close_workbook(save:true)` 前未生成备份，或备份失败后仍继续修改；
- `wps_write_range` / `wps_format_range` / `wps_filter_range` / `wps_chart` / `wps_edit_chart` 通过公式或参数导致执行任意命令/宏/网络访问（例如 DDE、外部链接、`Application.Run` 注入），或 `wps_open_workbook` 在打开期间未强制禁用宏；
- 路径护栏被绕过：写到保护区、驱动器根，`wps_save_workbook` 写出非 `.xlsx`、`wps_export_pdf` 写出非 `.pdf`、`wps_open_workbook` 打开保护区/非允许扩展名、`wps_review_pdf` 读取保护区或非 `.pdf` 文件；
- 目标文件已存在但未要求 `overwrite:true` 时被覆盖；
- `audit.jsonl` 落盘了 `wps_write_range.values` 的单元格文本内容（注意：`wps_read_range` 返回内容不写审计；元数据如路径/图表标题/筛选条件按设计会记录，见 `docs/safety.md`）；
- MCP 协议层：畸形 JSON 导致服务崩溃、越权调用未声明工具、错误信息泄露超出参数范围的本机敏感路径（超出常规错误上下文的部分）；
- 默认/隔离模式失效：`DESKCAP_REQUIRE_CLEAN=1` 或 `DESKCAP_REQUIRE_OWNED=1` 时仍然附着到已有 WPS，或 `DESKCAP_FORCE_NEW=1` 仍附着已有实例；
- 依赖/打包供应链问题（`npm pack` 产物包含本不该发布的文件等）。

## Out of Scope（非目标）

以下按设计不属于 DeskCap 的防护范围（详见 [docs/safety.md](docs/safety.md)）：

- 拥有本机用户权限的本地进程直接篡改 `audit.jsonl`、`backups/` 或 WPS 进程；
- 恶意 MCP 客户端或 Agent 被授予终端/Shell 权限后绕过 DeskCap 直接执行命令（DeskCap 不是操作系统沙箱）；
- 工作簿本身携带的恶意宏/漏洞文档在 WPS 中打开时触发的 WPS 漏洞（请报告给 WPS 厂商）；
- 用户主动在 WPS 中开启宏并运行不受信宏；
- 缺少 `DESKCAP_WORKSPACE` / `DESKCAP_DATA_DIR` 隔离的共享桌面场景中，其他同权限用户的访问；
- 已明确文档化的限制：每请求 90 秒超时、4,000 格上限、PDF 打印分页/排版差异、无跨进程会话锁、`backups/` 与 `previews/` 无自动清理、WPS 对不可信工作簿内容的解析风险、预览 PNG 会落盘并把页面图发给 MCP 客户端/模型。

## 处理流程

1. 维护者私密确认并复现；
2. 评估影响面与利用前提（是否需要本机交互、是否仅影响特定 WPS 版本）；
3. 在私有分支准备修复与回归测试（优先补一个能在修复前失败的测试）；
4. 发布补丁版本并在 CHANGELOG 中记录 CVE（如适用）与致谢；
5. 公开披露时间与报告者协商确定，默认在修复版本发布后进行。

## 加固建议

部署与加固清单见 [docs/safety.md](docs/safety.md) 的“安全部署清单”。最小建议：

- 用专用 Windows 用户/桌面会话运行，设置独立的 `DESKCAP_WORKSPACE` 与 `DESKCAP_DATA_DIR`；
- 只接入可信的 MCP 客户端，不把 stdio 暴露到网络；
- 保持 WPS 宏禁用，处理外来工作簿前先做病毒扫描；
- 不要盲目在 Agent 系统提示中允许 `overwrite:true`。
