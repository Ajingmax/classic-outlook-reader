# Classic Outlook Reader · 经典 Outlook 本地后台读取

> 安装后觉得好用，欢迎点击右上角 ⭐ Star！

在用户自己的 Windows 电脑上，通过 Classic Outlook COM/MAPI 后台读取邮件。包含环境检查、账号配置、增量游标、持久去重、批次续跑及可选定时扫描。只修改本地工作状态，不发送、移动、删除、归档或标为已读，不写 Case，不解析附件。

## 运行在哪里

必须是安装并配置 Classic Outlook 的同一台 Windows 电脑、同一用户会话，使用可以执行本地 PowerShell 的 AI agent。**不是网页版 Outlook，也不通过浏览器逐封点击。** 新版 Outlook、手机、纯网页聊天、没有本地执行接口的云端/Linux环境不能直接运行这套 COM 流程。遇到这些情况应明确报告缺少的条件，不自动转用网页。

正常运行不需打开邮件窗口或显示 PowerShell 控制台。Classic Outlook 的初次账号登录、安全提示、公司授权仍可能需要用户处理，不能保证绕过或压制。setup 检测经典 Outlook 的 COM 未注册时，会通过微软官方 Store 安装经典版；不会给云端 AI 增加访问别人电脑的权限。

## 1. 下载和更新

点击 **Code → Download ZIP** 并解压，或：

```powershell
git clone https://github.com/Ajingmax/classic-outlook-reader.git
cd classic-outlook-reader
```

作为 Codex skill，将整个目录放到 `~/.codex/skills/classic-outlook-reader`，重新加载 skill。其他本地 agent 读取 `SKILL.md`。升级替换代码，保留仓库外的运行配置与状态；不要重置去重账本。

前置条件：Windows 10/11、Windows PowerShell 5.1+。setup 会检查 Classic Outlook，未安装则尝试安装，之后需要用户完成账号登录并联网。无需 Graph 或在脚本中保存邮箱密码。

## 2. 一次配置

在解压目录打开 PowerShell，先检查本机经典 Outlook 账号，再填写自己的账号及首次读取起点：

```powershell
.\scripts\setup.ps1 -CheckOutlook
.\scripts\setup.ps1 -Account 'you@example.com' -InitialFrom '2026-12-01T00:00:00+11:00'
```

初始日期必须包含明确时区偏移或 Z；示例是悉尼夏令时，请改成自己的范围。配置保存在本机 LOCALAPPDATA 下，状态与报告在仓库外；不上传凭据或邮件。可用 StateDirectory、ReportDirectory 指定独立目录。默认路径和返回结果以 setup 输出为准。

### 没有 Classic Outlook 时自动安装

配置账号或执行 `setup.ps1 -CheckOutlook` 时，如检测到经典 Outlook COM 未注册，会调用 Windows Package Manager 安装微软官方独立 **Outlook for Windows (classic)**。准确 Store 产品 ID 为 `XP9MHD8PGH9N47`，不是新版 Outlook，也不安装整套 Office。

```powershell
winget.exe install --id XP9MHD8PGH9N47 --exact --source msstore --no-upgrade
```

脚本不自动接受许可条款，不购买许可证，不输入密码，不绕过管理员权限或公司策略。遇到 Store 协议、UAC、授权或首次邮箱登录时，用户按安装器提示完成，再重跑 setup。已有经典版但账号/权限有问题时，不会反复重装。

如果没有 winget 或公司禁用了 Store，错误会给出 [微软官方经典版独立安装页](https://support.microsoft.com/en-us/outlook/install-or-reinstall-classic-outlook-on-a-windows-pc)，由用户或 IT 完成安装后继续。不会切换到网页版 Outlook。裸运行 setup 仅做主机预检，不触发安装。

## 3. 后台增量读取

```powershell
.\scripts\run-local.ps1 -Mode Status
.\scripts\run-local.ps1 -Mode Scan
```

未完成的批次会原样返回，不能清空后重扫。将返回 Batch 交给 AI，按零基 Index 读取 List/Read。使用前先让 AI 读取 `SKILL.md` 和 [详细流程](references/workflow.md)。可直接告诉 AI：

> 在本机 Windows 上用 $classic-outlook-reader 的 PowerShell 脚本和 Classic Outlook COM/MAPI 后台读取配置邮箱。恢复已有批次，按我授权的范围读新邮件；不要打开网页版。完成实际输出并核验后才 Ack，不能读取的 Defer，Remaining 为零才 Commit。不得修改邮箱。缺少本地能力时报告原因，不替换方案。

每封邮件有稳定的 Message-ID 哈希 Key；缺失 Message-ID 时使用 StoreID/EntryID 回退，移动邮件可能改变回退标识。正式 Ack 后跨次跳过；Defer 保留后续重试。读取或输出失败保留批次，重复运行不应产生重复完成记录。时间窗口有重叠，以身份去重抵御延迟同步。

List/Read/决策具体参数见 `references/workflow.md`。实际已读内容与正文页范围应如实说明，不能凭预览就认定处理完毕。

## 4. 可选每天定时扫描

```powershell
.\scripts\register-task.ps1 -Time '20:00'
```

仅在用户要求定时执行后运行。任务使用当前 Windows 用户的交互登录会话，隐藏控制台，不保存密码；电脑关机或未登录时不保证准点运行。**时间按这台 Windows 的本地时区解释**，使用者应自行设置本地时区或相应时间，不能照抄悉尼20点到其他时区。

重要区别：此 Windows 任务只 Scan、准备本地待审队列，不会调用 AI，不会自动读尽正文、筛选、Ack 或生成总结。若要复刻每日 AI 工作流，需在支持本地定时执行的 agent 中配置 recurring task，使用 [流程中的提示词](references/workflow.md)。没有该能力的 agent 可手动继续，不能宣称全自动已完成。

## 5. 筛选与每日汇总可选配置

底层读取不内置任何人的工作分工。AI 需要使用安装者自己的姓名、职责、时区和授权范围。通用参考标准为：明确分派、本人回复/分析/协调/执行、本人负责事项有实质进展；排除仅抄送、群发、空致谢及他人独立职责。不因收到邮件就推定本人做过工作。

如果用户要求每日 Markdown，总结应记录逐封事实、实际来源Key、稳定会话编号、本人动作、他人反馈、计划与结果、下一步/负责人/期限及覆盖限制；同日更新保留既有内容与人工编辑。工具提供队列和处理接口，AI 内容生成由本地 agent 执行。当前仓库没有个人邮箱、业务案例、私人规则或历史账本。

## 6. 单次读取与测试

单次接口 `scripts/read-outlook.ps1` 保留 Scan/Read，不使用增量状态；不要与持续工作流的处理完成状态混淆。具体参数可查看脚本头部。

```powershell
.\scripts\test-reader.ps1
.\scripts\test-incremental.ps1
.\scripts\test-local-setup.ps1
```

其他新增 test 脚本也应运行。测试使用模拟对象，不读取真实邮箱或注册系统任务。实际 COM 访问必须在安装者电脑上验证，不能用离线测试冒充另一台电脑已跑通。

## 常见问题

| 问题 | 处理 |
| --- | --- |
| AI 打开网页版 Outlook | 更新完整 skill 并重新加载；明确要求本机脚本。无本地 Windows shell 时应停止。 |
| COM/账号找不到 | 正常打开 Classic Outlook 完成配置，核对 setup 发现的完整 SMTP 账号。 |
| 权限拒绝/离线 | 检查真实错误、联网及公司权限；不绕过安全控制。 |
| 没有新邮件 | 检查实际范围及本地同步；本地缓存不证明服务器全量。 |
| 任务只产生批次没有总结 | 这是预期；AI 审阅需本地 agent 的独立运行。 |
| 邮件受保护或找不到 | 保留指针 Defer，不伪装读取成功。 |

邮件输出与状态可能包含私人数据，保存在仓库外，勿提交 GitHub。只覆盖选定账号本地可访问投递库，排除垃圾、已删除、草稿、发件中、系统和虚拟搜索文件夹；不保证服务器全量、独立PST或共享邮箱覆盖。

## English overview

Local Windows only: run the bundled PowerShell scripts in the same user session as configured Classic Outlook. Never substitute Outlook Web, browser clicks, New Outlook, Graph or cloud connectors. Setup checks prerequisites and creates per-account local configuration. The incremental reader provides Scan/List/Read/Ack/Defer/Commit/Status with durable identity decisions and resumable batches. Keep runtime state outside the checkout and preserve it during upgrades.

Optional Task Scheduler registration runs hidden under the signed-in user and prepares the metadata queue at Windows-local time. It does not run an AI model or create summaries. A recurring local agent must separately read and review batches, verify requested outputs, acknowledge real decisions and commit only completed batches. Company prompts and initial login may still require user action. No credentials, personal mail or business system writes are included. Offline tests do not establish live Outlook access on somebody else's machine.

### PowerShell 执行策略

若组织允许本地脚本但下载文件被阻止，请使用组织批准的签名或解锁方式。隐藏定时任务使用进程级 RemoteSigned，不修改全局策略；受限组织仍可能阻止执行，应联系 IT，不切换网页或关闭安全控制。

The setup account check automatically attempts the official standalone Classic Outlook Store installation only when COM is unregistered. It never substitutes New Outlook, accepts license agreements, buys a license, or bypasses policy. WinGet/Store restrictions and initial sign-in may require user/IT action.
