<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <strong>简体中文 (zh-CN)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ms-outlook-mcp/"><img src="https://img.shields.io/pypi/v/ms-outlook-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ms-outlook-mcp"><img src="https://static.pepy.tech/personalized-badge/ms-outlook-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/stargazers"><img src="https://img.shields.io/github/stars/AlonSoko/ms-outlook-mcp?style=flat" alt="GitHub stars"></a>
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/releases"><img src="https://img.shields.io/github/downloads/AlonSoko/ms-outlook-mcp/total?label=offline%20bundles" alt="Offline bundle downloads"></a>
</p>

<p align="center">
  <strong>在 Windows 和 macOS 上由 AI 智能体操作你自己的 Outlook —<br>提供 <!--tools-->69<!--/tools--> 个工具的 MCP 服务器，涵盖邮件、日历、联系人、任务和设置。</strong>
</p>

<p align="center">
  🧩 面向 Office 应用的三个姊妹项目之一： <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **这不是 Microsoft 的产品。** ms-outlook-mcp 是一个独立的开源项目，并非由 Microsoft 开发、认可、赞助或支持，与 Microsoft 没有任何关联。Microsoft、Outlook、Microsoft 365 和 Exchange 是 Microsoft 集团的商标，此处仅用于说明本项目所配合的软件。

这是一个 MCP（Model Context Protocol）服务器，让 AI 智能体能够使用你电脑上打开的 Outlook 程序：在 Windows 上通过 COM 对象模型操作经典版 Outlook，在 macOS 上通过 AppleScript 操作旧版 Outlook。它自己从不与 Exchange、Microsoft 365 或任何邮件服务器通信，不需要注册应用、API 密钥或管理员同意，能触及的范围与你已登录的 Outlook 完全一致：你的邮箱、共享邮箱、PST 文件和组织的通讯簿。

> **状态：** 邮件、日历、联系人、任务和邮箱设置在两个平台上都能用；遇到某个平台的 Outlook 做不到的事，工具会明确说明。

## 🎬 演示

Mac 上的 Claude Code 操作左侧的 Outlook 窗口（2 倍速）。只用一个提示词：总结未读邮件和附带的报告，起草回复，把会议放进日历，再用 Outlook 的邮件合并为电子表格中的每位来宾制作一封邀请。什么都没有发送：所有内容都留在草稿箱和日历里。

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ 主要特性

- **默认只写草稿** — 服务器只写草稿，除非你用 `OUTLOOK_MCP_ALLOW_SEND=1` 启动它，否则什么都不会发送。由你在 Outlook 中阅读并发送
- **像人一样阅读** — 阅读从不会把邮件标为已读。整个会话从所有文件夹中汇集起来，按从旧到新排列，每封邮件只保留它新增的文字
- **就地读取附件** — PDF、Word、Excel、PowerPoint、邮件、HTML 和文本附件无需保存即可读取；图片以图片形式返回
- **像你一样书写** — 正文下方是你的签名，使用 Outlook 自己的字体，希伯来文或阿拉伯文段落会自动设为从右到左。草稿可以一次只改几个词，引用的原文保持不变
- **邮件合并** — 为列表、CSV 文件或 Excel 工作簿的每一行生成一封个性化草稿，在生成任何草稿之前先预览
- **能排期的日历** — 查看人员和会议室的忙闲状态，在你设定的工作时间内找出人人都合适的会议时间（也支持周日到周四的工作周）
- **安全的批量操作** — 移动或删除大量邮件时会先列出将受影响的邮件，超过 10 封还需要确认数量。邮件、文件夹和整个事件都不会被永久删除。唯一的例外在 Windows 上：用 `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` 启动服务器时，已在“已删除邮件”里的事件
- **离线可用** — 每个版本都提供一个自带 Python 的包，适用于无法联网的机器

## 📋 环境要求

- Windows 10 或 11 上的**经典版 Outlook**（"Outlook (classic)"），或 macOS 上的**旧版 Outlook**（Outlook > 旧版 Outlook）。两个平台上的新版 Outlook 应用都无法通过脚本控制
- **在 Mac 上，只有启用了 EWS 的组织才能使用 Microsoft 365 邮箱：** 自 2026 年 10 月起，Microsoft 正在逐步关闭旧版 Outlook for Mac 所用的连接（EWS）。只有组织管理员仍保持开启时才能使用，2027 年 4 月将对所有组织停用（[Microsoft 的时间表](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)）。对于组织自建的 Exchange 服务器，它可以用到 2029 年 10 月 9 日（[Microsoft 的说明](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)）。个人 Outlook.com 邮箱在 2026 年 12 月仍可连接
- Outlook 已打开并登录：服务器会连接到它，但从不启动它
- [uv](https://docs.astral.sh/uv/getting-started/installation/)（或 Python 3.10 及以上版本）

在 macOS 上，第一次调用时系统会弹出自动化授权提示：请允许运行服务器的应用控制 Microsoft Outlook。参见 [Outlook 的安全提示](#️-outlook-的安全提示)。

## 🚀 快速开始

标准配置 — 适用于 Claude Desktop、Cursor、`.mcp.json` 以及大多数其他 MCP 客户端：

```json
{
  "mcpServers": {
    "outlook": {
      "command": "uvx",
      "args": ["ms-outlook-mcp"]
    }
  }
}
```

要让服务器能够发送邮件，请在 `args` 旁边加上 `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}`。

### Claude Code

**用户级**（所有项目可用）
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**项目级**（保存在 `.mcp.json` 中，可与团队共享）
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

也可以手动把上面的标准配置加到 `~/.cursor/mcp.json` 中。

### Claude Desktop

用上面的标准配置编辑 `claude_desktop_config.json`。该文件在 Windows 上位于 `%APPDATA%\Claude\`，在 macOS 上位于 `~/Library/Application Support/Claude/`。

### Codex

编辑 `~/.codex/config.toml`：

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### 作为工具安装

```bash
uv tool install ms-outlook-mcp
```

然后让客户端使用命令 `ms-outlook-mcp`。`ms-outlook-mcp --check` 会打印它找到的 Outlook、其中的账户和存储，或者无法连接 Outlook 的原因。

### 离线包

对于无法联网的机器，每个[版本](https://github.com/AlonSoko/ms-outlook-mcp/releases)都提供一个包，内含便携版 Python 和已安装好的全部依赖，适用于 Windows x64、ARM 版 Windows 和 Apple 芯片的 macOS：`ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`。解压后运行 `check.cmd`（Windows）或 `check.command`（Mac），再让客户端使用 `run-ms-outlook-mcp.cmd` 或 `run-ms-outlook-mcp.sh`。包内的 README.txt 列出了具体步骤。

### 从源码运行

```bash
git clone https://github.com/AlonSoko/ms-outlook-mcp.git
cd ms-outlook-mcp
uv sync
```

```json
{
  "mcpServers": {
    "outlook": {
      "command": "uv",
      "args": ["--directory", "/path/to/ms-outlook-mcp", "run", "ms-outlook-mcp"]
    }
  }
}
```

## 🛠️ 工具

| 领域 | 工具 |
|---|---|
| 账户和文件夹 | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| 阅读邮件 | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| 附件和文件 | `read_attachment`, `save_attachment`, `save_message` |
| 撰写邮件 | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts`（邮件合并） |
| 整理 | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, 类别 |
| 日历 | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| 排期 | `get_free_busy`, `find_time`, `list_rooms` |
| 联系人 | `find_people`, `get_person`, 联系人（列出、获取、创建、更新、删除） |
| 任务 | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| 设置 | 外出自动回复、规则、签名 |

每个工具的名称都以 `outlook_` 开头。完整列表，包括每个工具的作用及其平台限制，见下文的[全部工具](#-全部工具)。

## 💡 提示词示例

用平常的话描述你想要什么就行。

**分拣邮件**

> *“看一遍我的未读邮件：总结每封邮件，读一下附带的报告，需要回复的就起草回复。”*

**一个会话**

> *“找到关于办公室搬迁的那个会话，告诉我已经决定了什么，还有什么悬而未决。”*

**排期**

> *“下周找一个小时，让 Ana、Chen 和我都有空，再订一间能坐四个人的会议室，然后放进我的日历。”*

**邮件合并**

> *“按 guests.xlsx 中每位来宾的场次时间，为我们的研讨会各做一封邀请草稿。生成之前先给我看前三封。”*

**整理**

> *“把收件箱里所有超过一个月的新闻简报移到存档。先给我看列表。”*

**外出**

> *“为我开启下周日到周四的外出自动回复，并说明由 Chen 代为处理。”*

## 🔍 功能详解

### 📬 账户和存储

`outlook_get_status` 列出账户和存储：邮箱、共享邮箱和本地文件。存储是每个文件夹路径的第一部分，例如 `Team Support/Inbox`；不带存储的路径表示默认存储，所以写 `Inbox` 就行。`Sent Items`、`Drafts`、`Deleted Items` 和 `Junk Email` 在任何语言的邮箱里都能找到这些文件夹。在 Mac 上请指明账户：默认账户可能不是你以为的那个邮箱。

### ✍️ 草稿，就地修改

`outlook_create_draft`、`outlook_reply` 和 `outlook_forward` 接受纯文本（段落之间空一行）或 HTML。`signature` 会把你的签名放在正文下方（"default"，或 `outlook_list_signatures` 中的某个名称）。当你要求修改时，`outlook_update_draft` 修改的是同一封草稿：`edits` 用于改几个词（格式保持不变），`body` 用于重写你自己的文字。两种方式都会保留引用的原文和签名。在 Windows 上，草稿还可以设置延迟传递、已读回执和送达回执以及敏感度。`from_mailbox` 可以代表共享邮箱，或代表授权给你的人写邮件；在 Windows 上，回复共享邮箱里的邮件时，草稿的发件人默认是该邮箱，除非你另有要求。

### 🧵 会话

`outlook_get_conversation` 从所有文件夹（收件箱和已发送邮件都包括在内）汇集整个会话，按从旧到新排列，并把每封邮件精简为它新增的文字。智能体总结或回复一个会话时，正需要这样，不必把每段引用再读一遍。

### 📎 附件

`outlook_read_attachment` 就地读取附件：PDF、Word、Excel、PowerPoint、邮件（.eml；在 Windows 上还有 .msg 和附带的 Outlook 项目）、HTML、RTF 或文本文件的文字，较长时分段读取。图片（PNG、JPEG、GIF、WebP，最大 3.7 MB）以模型能看到的图片形式返回。扫描的 PDF 没有可读的文字，旧式的 .doc/.xls/.ppt 文件会被拒绝。

### 📨 邮件合并

`outlook_create_drafts` 为列表（行数据、CSV 文件或 Excel 工作簿）的每一行生成一封草稿，主题和正文中可使用 `{{column}}` 占位符，每一行还可以有自己的附件。在生成任何草稿之前会先检查每一行，`preview` 可以显示前三封而不实际生成。

### 🗓️ 日历和排期

某个时间范围内的事件（每次重复各自列出）、共享邮箱或同事的日历，以及与会者的答复。`outlook_find_time` 建议人人都有空的时间，可区分必需和可选的与会者，可选择会议室，可设定工作时间和工作日，暂定的时间可算作忙或闲。系列中的某一次可以单独修改或删除。在 Windows 上，可以创建、发送、更新和取消会议。

### 🧹 安全的批量操作

标为已读、标记、分类、移动和删除每次调用最多处理 100 封邮件，并逐封给出结果。移动和删除接受 `dry_run`，列出每个 id 对应的是什么而不做任何改动；一次超过 10 封时需要 `confirmed_count`，即用户看过列表后同意的数量。删除会移到“已删除邮件”，并拒绝处理已经在那里的邮件，因为那样就是永久删除。

## ⚙️ 设置

服务器的环境变量：

| 变量 | 作用 |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | 允许服务器发送邮件、会议邀请、更新、取消和答复。默认关闭：此时服务器只生成草稿和保存会议，由你在 Outlook 中发送。 |
| `OUTLOOK_TOOL_MODE=full` | 单独列出每个工具，而不是三个目录工具。 |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | 一次移动或删除最多可处理多少封邮件，超过后需要 `confirmed_count`。设为 0 则每次都询问。 |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows：允许 `outlook_delete_event` 加 `permanent` 把事件从“已删除邮件”中移除。默认关闭：不会永久删除任何内容。 |

### 工具列表：目录模式

客户端每次请求都会附上它所列出的每个工具的说明。默认情况下，服务器只列出三个工具，模型通过它们调用其余工具：

| 工具 | 作用 |
|---|---|
| `outlook_describe` | 不带名称时，返回在你的平台上可用的工具列表，每个一行。带名称时，返回这些工具的完整说明和参数。 |
| `outlook_run` | 运行一个工具：`{"tool": "outlook_list_messages", "params": {...}}`。 |
| `outlook_run_steps` | 在一次调用中按顺序运行多个工具。 |

工具本身完全相同。目录模式放弃的是在客户端中按工具控制的能力：按名称批准或禁止某个工具，只作用于上面这三个工具，而不是每个工具。依赖这种控制的客户端可设置 `OUTLOOK_TOOL_MODE=full`。

### 🔒 安全

服务器在你的电脑上以你的权限运行，通过 stdio 与一个本地客户端通信；它不打开任何端口，自身也不发出任何网络请求。一切都经由你打开的 Outlook 进行。

使用这些工具的 AI 可以读取你的邮件、日历和联系人，并以你的名义撰写草稿。邮件、附件或网页中的文字可能试图操纵 AI，所以对来自陌生人的邮件，请留意它做了什么；除非需要，否则保持发送功能关闭，并在要紧的地方逐一批准它的工具调用。

## 🛡️ Outlook 的安全提示

Outlook 会防范它不信任的程序通过脚本操作它。它弹出的提示会阻塞调用，直到有人作答，所以遇到提示的调用会一直等待，60 秒后以 "Outlook did not answer" 失败。请在 Outlook 中回应提示，然后重试。正在等待的更改（新事件、要发送的邮件）在你回应后仍可能完成，因此服务器不会直接再执行一次：短时间内重复调用会返回第一次的结果。

**Windows（经典版 Outlook）。** 当程序读取地址、通讯簿或发送邮件时，Outlook 会询问"A program is trying to access e-mail address information stored in Outlook"（或 "...to send e-mail on your behalf"）。只有当它认为这台电脑未受保护时才会这样：参见 File > Options > Trust Center > Trust Center Settings > Programmatic Access。本节中提示和设置的名称照英文版 Outlook 的显示书写；中文版 Outlook 中同样的项目以中文显示。

- **防病毒状态为 "Valid"**（使用当前的 Microsoft Defender 或受管理的防病毒软件时通常如此）：不会弹出提示。
- **否则**你每次可以选择 "Allow access for"，最长 10 分钟。
- **要不再弹出提示，请运行脚本：** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd)，并把 [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) 放在同一文件夹中（两个文件都在 Windows 离线包里）。它会说明要设置什么、征求您的同意，然后由 Windows 请求管理员权限。之后退出 Outlook 再重新打开。程序发送邮件之前，Outlook 仍会询问；`-Send` 会把这一项也批准。`-Status` 显示当前设置，`-Undo` 撤销设置。
- **或者通过组策略手动设置**（`gpedit.msc`）：在 User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings 下，把 "Outlook Security Mode" 设为 "Use Outlook Security Group Policy"，再在其中的 Programmatic Security 文件夹里把 "Configure Outlook object model prompt when reading address information"、"...when accessing an address book" 和 "...when executing Save As" 设为 "Automatically Approve"。它们只有作为用户策略、并且设置了安全模式时才有效。也可以把 Programmatic Access 设为 "Never warn me about suspicious activity"（只有以管理员身份运行 Outlook 时才能修改），这样发送时的提示也不再出现。
- **设置之前请注意：** 此后您运行的任何程序都可以通过 Outlook 读取您的邮件和通讯簿而不再询问；设置安全模式后，Outlook 的其他安全设置（例如阻止哪些附件）也会以策略为准。在工作电脑上，这由 IT 决定：请先询问他们。

**macOS（旧版 Outlook）。**

- 服务器第一次运行时，macOS 会询问运行它的应用（终端或 MCP 客户端）能否控制 "Microsoft Outlook"。请允许；之后可以在 系统设置 > 隐私与安全性 > 自动化 中更改。
- 第一次通过脚本发送时，Outlook 会询问 "A script is attempting to send a message..."。勾选 "Don't show this again" 后作答一次即可。

## 🍎 Windows 和 macOS

工具、参数和返回结果在两个平台上都相同。Mac 版旧版 Outlook 提供给脚本的功能比 Windows 上的经典版 Outlook 少，所以以下功能仅限 Windows。在 Mac 上，仅限 Windows 的工具不会列出，仅限 Windows 的参数会被拒绝并说明原因：

- 创建、修改或取消有与会者的会议（Mac 可以答复邀请、管理自己的约会和读取忙闲状态）
- 更改事件的重复方式或系列的结束时间（Mac 可以创建系列，也可以修改或删除整个系列或其中一次；对其中一次，不会保存类别、附件和“私密”标记；对受邀参加的会议，只能修改整个系列）
- 已删除的事件：列出、放回日历或彻底移除
- 按姓名或地址读取他人的日历（`owner`），以及状态 `working_elsewhere`
- 规则、会议室列表、Outlook 的最近收件人，以及某人的职务、电话、经理和下属
- 草稿的延迟传递、回执和敏感度，以及 `signature` 的 "default"（Mac 按名称使用签名）
- 把邮件保存为 .msg（Mac 保存为 .eml），以及读取附带的 .msg 文件
- 任务的完成百分比（`percent_complete`；Mac 只区分已完成和未完成）
- 识别在单独窗口中打开的是哪个日程或任务（Mac 只给出窗口标题）、读取阅读窗格中正在撰写的答复，以及打开系列中的某一次（Mac 会打开整个系列）

外出自动回复在 Mac 上可用；Windows 上的经典版 Outlook 没有给脚本提供可行的途径，所以在那里不会列出它的工具。在 Mac 上，类别和签名属于应用，而不属于某个账户。Outlook 中设置的工作周，只有当运行服务器的应用拥有“完全磁盘访问权限”时才能在 Mac 上读取；否则 `outlook_find_time` 按周一至周五 9:00 到 17:00 计算，并会说明这一点。

## 📚 全部工具

<details>
<summary>全部 <!--tools-->69<!--/tools--> 个工具及其平台限制</summary>

- `outlook_get_status`：哪个 Outlook、其中的账户和存储、今天的日期，以及 Outlook 中设置的工作周
- `outlook_get_selection`：用户在 Outlook 中选中或打开的内容（“这封邮件”）
- `outlook_open_item`：在 Outlook 中用单独的窗口打开邮件、草稿、事件、联系人或任务
- `outlook_list_folders`：文件夹路径和类型，可按需给出计数；在 Windows 上列表会保留两分钟（`refresh` 重新遍历），因为遍历一个共享邮箱需要几秒钟
- `outlook_list_messages`：某个文件夹中的邮件，从新到旧，分页返回；每封都带有发件人地址、前几位收件人、正文开头、标志，以及是否已答复或转发
- `outlook_get_message`：一封邮件的完整内容（地址、正文、附件、会议详情）；读取不会把它标为已读
- `outlook_get_conversation`：一封邮件所在的整个会话，来自所有文件夹，从旧到新，每封邮件只保留它新增的文字
- `outlook_search_messages`：按文字、主题、发件人、收件人、日期、未读、附件、类别、标志、重要性搜索，分页返回；范围可以是一个文件夹、其子文件夹或整个存储
- `outlook_list_unanswered`：等待回复的会话（等别人回复，或等你回复），以及已等待的天数；回复在任何文件夹中都算数，外出自动回复不算；不含新闻简报和仅抄送给你的邮件
- `outlook_save_attachment`：把一个附件保存到这台电脑上的某个文件夹
- `outlook_save_message`：把整封邮件保存为文件：.msg（Windows）、.eml（Mac），或带有发件人/收件人/主题行的 HTML、文本或 PDF
- `outlook_read_attachment`：就地读取一个附件，不保存任何内容
- `outlook_create_drafts`：邮件合并，为列表、CSV 文件或 Excel 工作簿的每一行生成一封草稿
- `outlook_create_draft`、`outlook_reply`、`outlook_forward`：只生成草稿（Windows 还支持：延迟传递 `send_at`、已读回执和送达回执、敏感度）。已读回执只是请求：是否返回取决于收件人的 Outlook。结果会列出草稿上每位收件人的地址，以及发件人是谁
- `outlook_update_draft`：修改未发送的草稿：主题、收件人（整个列表，或只添加、移除一个人）、重要性、附件和正文，可以一次改几个词，也可以整体替换
- `outlook_send_draft`：发送草稿，仅在设置了 `OUTLOOK_MCP_ALLOW_SEND=1` 时可用
- `outlook_discard_draft`：删除未发送的草稿（移到“已删除邮件”）
- `outlook_list_events`、`outlook_get_event`：日历在某个时间范围内的事件，以及单个事件的完整内容，包括与会者的答复和在线会议的加入链接（Teams、Zoom、Google Meet、Webex、GoTo）
- `outlook_list_calendars`、`outlook_search_events`：打开的邮箱中的所有日历，以及按文字、主题、地点或类别在所有日历中搜索到的事件（各附所在日历）
- `outlook_create_event`、`outlook_update_event`、`outlook_delete_event`：约会（单次或重复），在 Windows 上还包括带与会者和会议室的会议；会议只保存，不发送。每次重复都有自己的 id（`<series_id>@<time>`）。在 Windows 上，更改时用 `recurrence` 可以改变系列何时结束或在哪些日子举行（“延长到六月”“每两周一次”“每月最后一个星期四”），或让单次事件变为重复；移动、更改或删除过的日期保持不变，无法保持时会先询问。对于受邀参加的会议，只会更改你自己副本的类别、提醒、显示为和私密标记，不会通知任何人。在 Windows 上，每个参与者都会说明背后是什么：通讯簿中的人员、会议室或组（组附带成员数），或者外部地址；`address_book_only` 会拒绝通讯簿中没有的参与者。事件也可以带文件：创建时用 `attachments`，修改时用 `add_attachments` 和 `remove_attachments`，读取和保存时在 `outlook_read_attachment` 和 `outlook_save_attachment` 中指定 `event`。受邀的会议可用 `outlook_delete_event` 加 `send_response` 从日历中移除：false 不向组织者发送任何内容（Exchange 仍可能向组织者显示你已拒绝），true 拒绝并告知组织者。
- `outlook_list_deleted_events`、`outlook_restore_event`（Windows）：“已删除邮件”里的事件（每个都带所在文件夹），以及把其中一个放回日历。设置 `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` 后，`outlook_delete_event` 加 `permanent` 会把事件从“已删除邮件”中移除，但只限已在那里的事件
- `outlook_send_meeting`、`outlook_cancel_meeting`（Windows）：发送邀请或更新，或取消会议；需要 `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`：接受、暂定或拒绝；通知组织者需要 `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`：人员和会议室何时忙碌，以及何时都有空
- `outlook_find_time`：人人都合适的会议时间；如未另行指定，则在 Outlook 中设置的工作周内选择
- `outlook_list_rooms`（Windows）：通讯簿中的会议室列表，包括每个会议室的座位数和位置；`seats` 只返回能容纳这么多人的会议室，并单独列出座位数未知的会议室
- `outlook_find_people`、`outlook_get_person`：Outlook 的最近收件人（Windows）、组织的通讯簿和你的联系人，匹配姓名或地址的任意部分（大型通讯簿用 `match`）；每个结果都注明在哪里找到；某人的详细信息（Windows）、某个组的成员（两个平台）
- `outlook_resolve_recipient`：像“收件人”框那样，把用户输入的内容确定为一个地址：先查最近收件人，再查联系人，最后查通讯簿，并说明是哪一处给出的
- `outlook_list_contacts`、`outlook_get_contact`、`outlook_create_contact`、`outlook_update_contact`、`outlook_delete_contact`：你自己的联系人
- `outlook_mark_read`、`outlook_flag_messages`、`outlook_set_categories`、`outlook_move_messages`、`outlook_delete_messages`：每次调用最多 100 封邮件，逐封给出结果。移动和删除时还会说明每封邮件原来所在的文件夹，以便放回去
- `outlook_list_categories`、`outlook_create_category`、`outlook_update_category`、`outlook_delete_category`：在 Mac 上重命名或删除也会作用到邮件；在 Windows 上邮件保留旧名称
- `outlook_create_folder`、`outlook_rename_folder`、`outlook_delete_folder`：你自己创建的邮件文件夹；Outlook 自己的文件夹会被拒绝
- `outlook_get_auto_reply`、`outlook_set_auto_reply`（Mac）：外出自动回复的开关、时间安排，以及对组织内外的回复
- `outlook_list_rules`、`outlook_create_rule`、`outlook_update_rule`、`outlook_enable_rule`、`outlook_delete_rule`（Windows）：收件规则
- `outlook_list_signatures`、`outlook_get_signature`、`outlook_create_signature`
- `outlook_list_tasks`、`outlook_get_task`、`outlook_create_task`、`outlook_update_task`（也可标为完成）、`outlook_delete_task`

</details>

## 🧩 姊妹项目

Outlook MCP 是三个姊妹项目之一，它们让 AI 智能体使用你电脑上打开的 Office 应用。三者的做法相同：操作你桌面上打开的真实应用（Windows 上通过 COM，macOS 上通过 Apple Events），两个平台都能用，并以目录模式列出工具。把它们一起用，就能覆盖整个 Office 套件：

| 项目 | 应用 | 安装 | 维护者 |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** （本项目） | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

例如，一个智能体可以从 Word 报告中读出数字，在 PowerPoint 里做成幻灯片，再在 Outlook 里留下一封附上这份幻灯片的草稿。

## 🤝 参与贡献

欢迎提交问题和拉取请求。测试无需 Outlook 即可运行：

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` 会显示服务器在你的 Outlook 中看到了什么。在真实 Outlook 上按平台逐一实测的结果见 [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md)。

每个拉取请求都会在 Windows（使用 mcp 2.x 和 1.x）和 macOS 上运行测试，并获得一次 AI 代码审查。修改打包方式的拉取请求还会构建离线包，并在各自的平台上启动它们。

发布时，在 `pyproject.toml` 和 `src/ms_outlook_mcp/__init__.py` 中设置版本号，合并后推送一个标签：`git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`。标签的说明会成为发布说明。测试会再次运行，然后包发布到 PyPI，GitHub 上的版本会附上三个离线包。`uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` 可在本地构建一个包。

## 📄 许可证

MIT：参见 [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE)。

## 🙏 致谢

结构和约定（目录模式、离线包、实测记录）沿用了 [@ykuwai](https://github.com/ykuwai) 的 [ppt-mcp](https://github.com/ykuwai/ppt-mcp) 和 [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp)。
