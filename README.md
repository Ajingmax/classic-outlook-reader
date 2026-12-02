# Outlook 邮件读取工具

> 安装后如果觉得好用，欢迎点击仓库右上角的 **⭐ Star** 支持一下！

通过 Windows 本机 Classic Outlook 的 COM/MAPI 接口读取邮件，供 Codex 或其他本地 agent 使用。**只读取邮件列表和正文，不生成待办、汇总或 Case，不修改邮箱。**

## 本地经典版后台读取：必须满足的条件

**这个 skill 只能在用户自己的 Windows 电脑上，通过本地 PowerShell 调用 Classic Outlook COM/MAPI。AI 不应打开网页版 Outlook，也不能把浏览器点击操作当作本工具的读取方式。**

- 使用具备本地命令执行能力的 agent，并在安装 Classic Outlook 的同一台 Windows 电脑、同一 Windows 用户会话运行。
- 仅将 skill 上传到云端聊天或 Linux 沙箱，不会让 AI 自动获得你电脑上的 Outlook。缺少本地执行能力时应停止并说明原因，不能改用网页版。
- Classic Outlook 需要预先完成账号登录与配置。正常读取无需打开邮件窗口、逐封点击或弹出 PowerShell 窗口；首次登录、安全提示和公司权限提示仍可能出现，工具不会绕过。
- 当前发布版包含本地只读接口；不包含私人工作流的每日调度、持久处理账本和断点续跑。这些能力需要独立的本地工作流配置。
- 已安装旧版的用户应更新整个 skill 目录，包括 SKILL.md、agents 和 scripts，并让 agent 重新加载 skill。

给 AI 的完整指令示例：

> 使用 $classic-outlook-reader，在我的本机 Windows 中通过 PowerShell 运行 skill 自带的 read-outlook.ps1，读取我指定邮箱和时间范围的邮件。必须使用 Classic Outlook COM/MAPI 后台读取，不要打开网页版 Outlook，不要使用浏览器点击读取。按我授权的范围直接读取；如果没有本地 Windows 执行能力或 COM 不可用，请报告具体原因，不要自动切换方案。

## 一、准备环境

1. 使用 Windows 10/11，安装 Windows PowerShell 5.1 或更新版本。
2. 安装并打开 **Classic Outlook（经典版 Outlook）**，登录要读取的邮箱并保持联网。新版 Outlook 不支持此接口。
3. 在同一 Windows 用户下运行工具；需要遵守公司权限和 Outlook 安全提示。
4. 准备邮箱完整地址，例如 `you@example.com`。无需填写邮箱密码或申请 Microsoft Graph 权限。

## 二、下载与安装

点击本页 **Code → Download ZIP**，解压后进入含有 `SKILL.md` 和 `scripts` 的目录，在该目录打开 PowerShell。也可以使用：

```powershell
git clone https://github.com/Ajingmax/classic-outlook-reader.git
cd classic-outlook-reader
```

如果要作为 Codex skill 使用，将整个目录复制到 `~/.codex/skills/classic-outlook-reader`；其他 agent 可直接读取目录中的 `SKILL.md`。

当前版本没有安装程序，不会注册定时任务。

## 三、读取指定时间的邮件列表

将示例邮箱、日期及时区改成自己的值：

```powershell
$scan = .\scripts\read-outlook.ps1 -Mode Scan -Account 'you@example.com' -From '2026-12-01T00:00:00+11:00' -Until '2026-12-02T00:00:00+11:00' -MaxMessages 100 | ConvertFrom-Json
$scan.Rows | Format-Table Subject, Sender, AtUtc
$scan.Truncated
```

- `Account`：Classic Outlook 中已登录账号的完整邮箱地址。
- `From` / `Until`：包含起点、不包含终点。必须带 `Z` 或明确的时区偏移；示例 `+11:00` 是悉尼夏令时，其他地区或季节应填写对应偏移。
- `MaxMessages`：本轮最多返回数量，默认 500，允许 1–10000。
- `Truncated=true`：列表达到上限，必须缩小时间范围分段重读；不能据此声称已读取全部邮件，也不保证返回全库最新邮件。
- `AtUtc`：Unix 秒时间戳；`TimeField` 表示本条采用收件或发件时间。

扫描只返回元数据，不加载正文。同轮通过消息标识去重；重复运行仍可能返回同一封邮件，没有“已处理”账本。

## 四、读取一封邮件正文

继续使用上一步的 `$scan`，先选第一条，检查主题，再读取：

```powershell
$row = $scan.Rows | Select-Object -First 1
if ($null -eq $row) { throw '本次没有返回邮件，请先检查扫描结果。' }
$row.Subject
$page = .\scripts\read-outlook.ps1 -Mode Read -Account 'you@example.com' -EntryId $row.EntryId -StoreId $row.StoreId -Key $row.Key -Offset 0 -Limit 6000 | ConvertFrom-Json
$page.Body
$page.End
```

如果 `End=false`，使用返回的 `NextOffset` 继续：

```powershell
$page = .\scripts\read-outlook.ps1 -Mode Read -Account 'you@example.com' -EntryId $row.EntryId -StoreId $row.StoreId -Key $row.Key -Offset $page.NextOffset -Limit 6000 | ConvertFrom-Json
$page.Body
```

重复到 `End=true` 才表示正文读完。EntryId、StoreId、Key 必须来自同一条扫描记录，不要手填或混用。

## 五、让 agent 使用

可以直接告诉本地 agent：

> 读取这个目录的 SKILL.md，用 Classic Outlook 读取 you@example.com 在指定起止时间内的邮件。按我授权的范围直接读取邮件；必须运行本地脚本，不打开网页版。只返回请求的内容，不做汇总，也不修改邮箱。

请替换邮箱和时间。本工具不上传邮件到 GitHub；如果使用 agent，邮件内容的后续处理取决于所用 agent 的运行环境。

## 六、常见问题

| 情况 | 处理方式 |
| --- | --- |
| 找不到 Outlook COM 接口 | 确认安装的是 Classic Outlook，先正常打开并登录。 |
| 找不到账号 | 核对完整邮箱地址是否出现在 Classic Outlook 的账号配置中。 |
| Outlook 离线或拒绝访问 | 恢复联网，检查 Outlook 提示和公司权限后重试；不绕过权限。 |
| 正文被标记为受保护或私人 | 工具拒绝读取该正文，不能绕过。 |
| 邮件移动后读取失败 | 重新扫描，使用新的定位信息。 |
| 列表为空 | 检查账号、时间及本地同步范围；空列表不证明服务器没有邮件。 |
| PowerShell 阻止脚本运行 | 按组织允许的方式运行脚本或联系 IT；不要修改全局执行策略。 |

## 七、读取范围和测试

只扫描所选账号本地可访问的投递邮件库，排除垃圾、已删除、草稿、发件中、非邮件系统文件夹及虚拟搜索文件夹。不保证覆盖服务器全量、独立 PST 或共享邮箱；不读取附件、不访问邮件链接，不发送、删除、移动、归档或标为已读。

离线测试命令：

```powershell
.\scripts\test-reader.ps1
```

测试使用模拟对象，不连接真实邮箱。脚本向标准输出返回 JSON；如自行保存输出，应放在仓库外，避免把私人邮件提交到 GitHub。

---

# Classic Outlook Reader / Outlook 邮件读取

A read-only skill for local agents on Windows. Read Classic Outlook through COM/MAPI and return JSON. No Microsoft Graph or cloud email permissions are needed.

Windows 本地邮件读取 skill：仅通过 Classic Outlook COM/MAPI 读取元数据和分页纯文本正文，输出 JSON。没有邮件汇总、待办、Case 写入、定时任务或附件导出功能。

## Requirements / 前置条件

- Windows 10/11 and Windows PowerShell 5.1+.
- Classic Outlook installed, signed in, online, and containing the requested SMTP account. New Outlook is unsupported.
- Run under the same Windows user session. Outlook permissions and enterprise policy still apply.
- An agent able to run PowerShell, or run the script directly.

## Install / 安装

Clone this repository or choose **Code → Download ZIP**, then extract it. The repository contains a read-only Classic Outlook skill.

克隆或下载解压即可运行。当前内容仅为读取工具。无需运行安装程序，不会创建定时任务。

```powershell
git clone https://github.com/Ajingmax/classic-outlook-reader.git
cd classic-outlook-reader
```

For Codex, copy the extracted repository folder to `~/.codex/skills/classic-outlook-reader`. Other agents can read `SKILL.md` directly. Keep mail outputs outside the repository.

作为 Codex skill 使用时，将解压目录复制为 `~/.codex/skills/classic-outlook-reader`；其他 agent 可直接读取 `SKILL.md`。邮件输出应保存在仓库外。

## Scan metadata / 读取列表

Replace the sample account and dates. Include explicit UTC offsets. Scan reads metadata only. Failures stop the scan rather than claiming completeness. Check Truncated; if true, split the time interval and scan again. The interval includes From and excludes Until. Results are sorted by time after collecting up to MaxMessages; they are not necessarily the globally newest messages.

替换示例账号和日期，时间必须包含时区偏移。扫描只读取列表，不加载正文。读取失败会报错；检查 Truncated，若为 true 则缩小时间范围重读。时间范围包含 From、不包含 Until。达到上限时不保证返回全库最新邮件。

```powershell
.\scripts\read-outlook.ps1 -Mode Scan -Account 'you@example.com' `
  -From '2026-11-24T00:00:00+11:00' -Until '2026-11-25T00:00:00+11:00' `
  -MaxMessages 100
```

## Read one message / 读取正文

Copy the exact identifiers from a Scan row. Continue at NextOffset until End=true.

从列表复制原样的 EntryId、StoreId 和 Key；长正文用 NextOffset 继续读取，直到 End=true。

```powershell
.\scripts\read-outlook.ps1 -Mode Read -Account 'you@example.com' `
  -EntryId '<EntryId from Scan>' -StoreId '<StoreId from Scan>' `
  -Key '<Key from Scan>' -Offset 0 -Limit 6000
```

Only JSON is written to stdout. Redirecting output saves private metadata/body to your chosen local file. Do not commit such files. There is no processed ledger; repeated reads may return the same message.

脚本只向标准输出返回 JSON，不保存处理状态，不记录“已处理”。重定向会在指定位置保存私人邮件内容，请勿提交到 GitHub。

## Boundaries / 读取边界

The selected account's accessible delivery store is scanned, excluding deleted/junk/drafts/outbox, non-mail system folders and virtual search folders. Protected/private bodies are refused. Cached data may be incomplete; scans do not establish full server, PST or shared-mailbox coverage. Message-ID hashes deduplicate within each scan; StoreID/EntryID fallback keys may change if moved.

仅读取选定账号本地可访问的邮件库，排除已删除、垃圾、草稿、发件中、非邮件系统文件夹及虚拟搜索文件夹。受保护或私人正文不读取。本地缓存不等于服务器全量。没有发送、移动、删除、归档、标为已读、附件解析或汇总动作。

## Validation / 验证

```powershell
.\scripts\test-reader.ps1
```

Offline tests use synthetic objects and do not connect to Outlook. Real mailbox access depends on the local Outlook profile and permissions.

离线测试使用模拟数据，不连接 Outlook。实际访问取决于本机 Outlook 配置及权限。
