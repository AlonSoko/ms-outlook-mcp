<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <strong>粵語 (yue)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>喺 Windows 同 macOS 上面，由 AI agent 幫你操作你自己嘅 Outlook —<br>一個有 <!--tools-->69<!--/tools--> 個工具嘅 MCP 伺服器，電郵、日曆、聯絡人、工作同設定全部包晒。</strong>
</p>

<p align="center">
  🧩 Office 應用程式三個姊妹項目之一： <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **呢個唔係 Microsoft 嘅產品。** ms-outlook-mcp 係一個獨立嘅開源項目，唔係由 Microsoft 開發、認可、贊助或者支援，同 Microsoft 亦冇任何關係。Microsoft、Outlook、Microsoft 365 同 Exchange 係 Microsoft 集團嘅商標，喺度出現只係用嚟講明呢個項目配合邊啲軟件。

呢個係一個 MCP（Model Context Protocol）伺服器，等 AI agent 可以用你部電腦上面開緊嘅 Outlook：喺 Windows 透過 COM 物件模型操作傳統版 Outlook，喺 macOS 透過 AppleScript 操作舊版 Outlook。佢自己從來唔會直接同 Exchange、Microsoft 365 或者任何郵件伺服器溝通，唔使註冊 app、唔使 API key、唔使管理員同意，你已登入嘅 Outlook 掂到乜，佢就掂到乜：你嘅郵箱、共用郵箱、PST 檔案同機構嘅通訊錄。

> **狀態：** 電郵、日曆、聯絡人、工作同郵箱設定兩個平台都用得；如果某個平台嘅 Outlook 做唔到某樣嘢，工具會直接話你知。

## 🎬 示範

Mac 上面嘅 Claude Code 操作緊左邊個 Outlook 視窗（兩倍速）。得一句 prompt：總結未讀郵件同附件入面嘅報告、起草回覆、將會議擺上日曆，再用 Outlook 嘅合併郵件，幫試算表入面每位嘉賓整一封邀請。乜都冇寄出：所有嘢都留喺草稿匣同日曆度。

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ 主要功能

- **預設淨係寫草稿** — 伺服器只會寫草稿，除非你用 `OUTLOOK_MCP_ALLOW_SEND=1` 啟動佢，否則一封都唔會寄出。睇同寄都係你自己喺 Outlook 做
- **好似人咁睇郵件** — 睇完都唔會將郵件標做已讀。成個對話串會由所有資料夾收埋一齊，由舊到新排，每封郵件只留返佢新加嘅內容
- **附件原地讀** — PDF、Word、Excel、PowerPoint、郵件、HTML 同純文字附件唔使儲存都讀到；圖片就以圖片形式傳返嚟
- **寫出嚟似你本人** — 內文下面係你嘅簽名，用 Outlook 自己嘅字型，希伯來文或者阿拉伯文段落會自動設成由右至左。改草稿可以一次改幾隻字，引用嘅原文照樣保留
- **合併郵件** — 清單、CSV 檔案或者 Excel 活頁簿入面每一行，各自整一封個人化草稿，整之前仲可以先預覽
- **識排期嘅日曆** — 查人同會議室幾時得閒、幾時忙，喺你設定嘅辦公時間入面搵出個個都啱嘅會議時間（星期日至星期四嘅工作週都得）
- **批量修改夠安全** — 搬或者刪大量郵件之前，會先列出邊啲會受影響，超過 10 封仲要確認數量。郵件、資料夾同成個事件都永遠唔會被永久刪除。唯一例外喺 Windows：用 `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` 啟動伺服器嘅時候，已經喺「刪除的郵件」入面嘅事件
- **離線都用得** — 每個版本都有一個自帶 Python 嘅安裝包，俾上唔到網嘅機用

## 📋 系統要求

- Windows 10 或 11 加**傳統版 Outlook**（"Outlook (classic)"），或者 macOS 加**舊版 Outlook**（Outlook > 舊版 Outlook）。兩個平台嘅新版 Outlook app 都唔可以用 script 控制
- **喺 Mac 上面，Microsoft 365 郵箱只有開住 EWS 先用到：** 由 2026 年 10 月開始，Microsoft 逐步關閉舊版 Outlook for Mac 用嘅連線（EWS）。只有機構管理員仲開住佢先用到，到 2027 年 4 月就全部停用（[Microsoft 嘅時間表](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)）。機構自己嘅 Exchange 伺服器就可以用到 2029 年 10 月 9 日（[Microsoft 嘅說明](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)）。個人嘅 Outlook.com 郵箱喺 2026 年 12 月仲連到
- Outlook 要開住同登入咗：伺服器會連去佢度，但從來唔會幫你開
- [uv](https://docs.astral.sh/uv/getting-started/installation/)（或者 Python 3.10 或以上）

喺 macOS，第一次呼叫嗰陣系統會彈出自動化權限提示：記得容許伺服器所行嘅 app 控制 Microsoft Outlook。詳情睇 [Outlook 嘅安全提示](#️-outlook-嘅安全提示)。

## 🚀 開始使用

標準設定 — Claude Desktop、Cursor、`.mcp.json` 同大部分其他 MCP 用戶端都用得：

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

想伺服器可以寄郵件，就喺 `args` 隔籬加 `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}`。

### Claude Code

**用戶層面**（所有項目都用得）
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**項目層面**（存喺 `.mcp.json`，可以同團隊共用）
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

又或者自己將上面嘅標準設定加入 `~/.cursor/mcp.json`。

### Claude Desktop

用上面嘅標準設定改 `claude_desktop_config.json`。個檔案喺 Windows 係 `%APPDATA%\Claude\`，喺 macOS 係 `~/Library/Application Support/Claude/`。

### Codex

改 `~/.codex/config.toml`：

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### 以工具形式安裝

```bash
uv tool install ms-outlook-mcp
```

然後叫用戶端用 `ms-outlook-mcp` 呢個指令。`ms-outlook-mcp --check` 會印出佢搵到邊個 Outlook、入面有咩帳戶同儲存區，或者點解連唔到 Outlook。

### 離線安裝包

俾上唔到網嘅機用：每個[版本](https://github.com/AlonSoko/ms-outlook-mcp/releases)都有一個安裝包，入面有便攜版 Python 同裝好晒嘅所有嘢，有 Windows x64、ARM 版 Windows 同 Apple 晶片 macOS 三款：`ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`。解壓之後行 `check.cmd`（Windows）或者 `check.command`（Mac），再叫用戶端用 `run-ms-outlook-mcp.cmd` 或者 `run-ms-outlook-mcp.sh`。詳細步驟喺包入面嘅 README.txt。

### 由原始碼安裝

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

| 範疇 | 工具 |
|---|---|
| 帳戶同資料夾 | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| 讀郵件 | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| 附件同檔案 | `read_attachment`, `save_attachment`, `save_message` |
| 寫郵件 | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts`（合併郵件） |
| 整理 | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, 類別 |
| 日曆 | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| 排期 | `get_free_busy`, `find_time`, `list_rooms` |
| 人 | `find_people`, `get_person`, 聯絡人（列出、讀取、新增、更新、刪除） |
| 工作 | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| 設定 | 外出自動回覆、規則、簽名 |

每個工具個名都係 `outlook_` 開頭。完整清單，連每個工具做咩同埋平台限制，喺下面嘅[所有工具](#-所有工具)。

## 💡 Prompt 例子

用平時講嘢咁講你想做咩就得。

**執信**

> *「幫我睇一次啲未讀郵件：每封總結一下，讀埋附件嗰份報告，要覆嘅就起草回覆。」*

**一個對話串**

> *「搵返講搬寫字樓嗰個對話串，話我知決定咗啲咩，仲有咩未搞掂。」*

**排期**

> *「下個禮拜搵個鐘我、Ana 同 Chen 都得閒，再訂一間坐得四個人嘅會議室，擺上我個日曆。」*

**合併郵件**

> *「幫 guests.xlsx 入面每位嘉賓整一封我哋工作坊嘅邀請草稿，用返佢哋嗰場嘅時間。整之前俾我睇頭三封先。」*

**執屋**

> *「將收件匣入面所有超過一個月嘅電子報搬去封存。先俾我睇張清單。」*

**放假**

> *「幫我開外出自動回覆，由下個禮拜日到禮拜四，講明 Chen 幫我頂住。」*

## 🔍 功能詳解

### 📬 帳戶同儲存區

`outlook_get_status` 會列出帳戶同儲存區：郵箱、共用郵箱同本機檔案。儲存區係每條資料夾路徑嘅第一部分，例如 `Team Support/Inbox`；冇寫儲存區嘅路徑就係預設儲存區，所以寫 `Inbox` 就得。`Sent Items`、`Drafts`、`Deleted Items` 同 `Junk Email` 喺任何語言嘅郵箱都搵到呢啲資料夾。喺 Mac 記得講明用邊個帳戶：預設嗰個可能唔係你以為嗰個郵箱。

### ✍️ 草稿，原地修改

`outlook_create_draft`、`outlook_reply` 同 `outlook_forward` 收純文字（段落之間留一行空行）或者 HTML。`signature` 會將你嘅簽名擺喺內文下面（"default"，或者 `outlook_list_signatures` 入面嘅一個名）。你要求改嘢嗰陣，`outlook_update_draft` 改返同一封草稿：改幾隻字用 `edits`（格式會保留），重寫你自己嗰段文字就用 `body`。兩種做法都會保留引用嘅原文同簽名。喺 Windows，草稿仲可以設定延遲傳送、讀取回條同送達回條，以及敏感度。`from_mailbox` 可以代共用信箱，或者代俾咗權限你嘅人寫信；喺 Windows，回覆共用信箱入面嘅郵件嗰陣，草稿嘅寄件人預設係嗰個信箱，除非你另有要求。

### 🧵 對話串

`outlook_get_conversation` 會由所有資料夾（收件匣同寄件備份都包埋）將成個對話串收埋一齊，由舊到新排，每封郵件剪淨佢新加嘅內容。AI agent 要總結或者回覆一個對話串，要嘅就係呢樣，唔使將每段引用再睇一次。

### 📎 附件

`outlook_read_attachment` 原地讀附件：PDF、Word、Excel、PowerPoint、郵件（.eml；喺 Windows 仲有 .msg 同夾附嘅 Outlook 項目）、HTML、RTF 或者純文字檔案嘅文字，太長就分段讀。圖片（PNG、JPEG、GIF、WebP，最大 3.7 MB）會以模型睇得到嘅圖片傳返嚟。掃描出嚟嘅 PDF 冇文字可以讀，舊式 .doc/.xls/.ppt 檔案就會拒絕處理。

### 📨 合併郵件

`outlook_create_drafts` 會幫清單（直接畀嘅資料行、CSV 檔案或者 Excel 活頁簿）每一行整一封草稿，主旨同內文可以用 `{{column}}` 佔位符，每行仲可以有自己嘅附件。整任何草稿之前會先檢查晒每一行，`preview` 可以俾你睇頭三封，但唔會真係整出嚟。

### 🗓️ 日曆同排期

某段時間入面嘅事件（每次重複會逐次列出）、共用郵箱或者同事嘅日曆、與會者嘅回覆。`outlook_find_time` 會建議個個都得閒嘅時間，可以分必要同選擇性與會者、揀會議室、設定辦公時間同工作日，暫定嘅時間可以當忙或者當得閒。一個系列入面嘅其中一次可以單獨改或者刪。喺 Windows，會議可以新增、寄出、更新同取消。

### 🧹 安全咁批量修改

標做已讀、加旗標、分類、搬同刪除，每次呼叫最多處理 100 封郵件，逐封回覆結果。搬同刪除接受 `dry_run`，列出每個 id 係乜嘢但唔會改任何嘢；一次多過 10 封就要 `confirmed_count`，即係用戶睇完清單之後同意嘅數目。刪除會搬去「刪除的郵件」，已經喺嗰度嘅就唔會再處理，因為咁樣就等於永久刪除。

## ⚙️ 設定

伺服器嘅環境變數：

| 變數 | 作用 |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | 容許伺服器寄郵件、會議邀請、更新、取消同回覆。預設係關：咁伺服器只會整草稿同儲存會議，由你自己喺 Outlook 寄出。 |
| `OUTLOOK_TOOL_MODE=full` | 逐個工具獨立列出，而唔係用三個目錄工具。 |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | 一次搬或者刪除最多可以處理幾多封郵件，超過就要 `confirmed_count`。設做 0 就次次都問。 |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows：容許 `outlook_delete_event` 加 `permanent` 將事件由「刪除的郵件」移除。預設關閉：唔會永久刪除任何嘢。 |

### 工具清單：目錄模式

用戶端每次發出請求，都會連埋佢列出嘅每個工具嘅說明一齊送出。伺服器預設只列三個工具，模型經佢哋去用其餘嘅工具：

| 工具 | 作用 |
|---|---|
| `outlook_describe` | 唔畀名就傳返喺你個平台用得嘅工具清單，每個一行。畀名就傳返嗰啲工具嘅完整說明同參數。 |
| `outlook_run` | 執行一個工具：`{"tool": "outlook_list_messages", "params": {...}}`。 |
| `outlook_run_steps` | 一次呼叫入面按次序執行幾個工具。 |

啲工具本身完全一樣。目錄模式犧牲咗嘅，係喺用戶端逐個工具控制嘅能力：按名批准或者封鎖某個工具，只會作用喺上面三個工具，而唔係每個工具。靠呢種控制嘅用戶端可以設定 `OUTLOOK_TOOL_MODE=full`。

### 🔒 安全

伺服器喺你部電腦度、用你嘅權限行，經 stdio 同一個本機用戶端溝通；佢唔會開任何埠，自己亦唔會發出任何網絡請求。所有嘢都係經你開住嘅 Outlook 去做。

用緊呢啲工具嘅 AI 可以讀你嘅郵件、日曆同聯絡人，亦可以用你個名寫草稿。郵件、附件或者網頁入面嘅文字可能會試圖操控 AI，所以如果係唔識嘅人寄嚟嘅郵件，要留意吓 AI 做咗啲咩；除非真係需要，否則唔好開寄件功能，重要嘅地方就逐個批准佢嘅工具呼叫。

## 🛡️ Outlook 嘅安全提示

Outlook 會提防佢唔信任嘅程式用 script 操作佢。佢彈出嚟嘅提示會卡住個呼叫，直到有人回應為止，所以撞到提示嘅呼叫會一直等，60 秒之後就會以 "Outlook did not answer" 失敗。喺 Outlook 回應咗個提示之後再試過就得。等緊嘅改動（新事件、要寄嘅郵件）喺你回應之後仍然可能會完成，所以伺服器唔會就咁再執行多次：短時間內再呼叫一次，會攞返第一次嘅結果。

**Windows（傳統版 Outlook）。** 當程式讀地址、讀通訊錄或者寄郵件嗰陣，Outlook 會問 "A program is trying to access e-mail address information stored in Outlook"（或者 "...to send e-mail on your behalf"）。佢只會喺認為部電腦冇受保護嘅時候先問：睇 File > Options > Trust Center > Trust Center Settings > Programmatic Access。呢一節入面提示同設定嘅名稱，都係照英文版 Outlook 顯示嘅寫法；中文版 Outlook 會用中文顯示同樣嘅項目。

- **防毒狀態係 "Valid"**（用緊最新嘅 Microsoft Defender 或者公司管理嘅防毒軟件，通常都係咁）：唔會彈提示。
- **如果唔係**，每次都可以揀 "Allow access for"，最長 10 分鐘。
- **想唔再彈提示，就行呢個腳本：** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd)，同 [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) 放喺同一個資料夾（兩個檔案都喺 Windows 離線包入面）。佢會講明會設定啲乜，問過你，再由 Windows 要求管理員權限。跟住閂咗 Outlook 再開返。程式寄郵件之前，Outlook 仲會問；加 `-Send` 就連呢樣都批准。`-Status` 顯示而家嘅設定，`-Undo` 還原。
- **或者自己用群組原則設定**（`gpedit.msc`）：喺 User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings 入面，將 "Outlook Security Mode" 設做 "Use Outlook Security Group Policy"，再喺 Programmatic Security 資料夾將 "Configure Outlook object model prompt when reading address information"、"...when accessing an address book" 同 "...when executing Save As" 設做 "Automatically Approve"。要設做使用者原則，兼且設定咗安全模式先有效。亦可以將 Programmatic Access 設做 "Never warn me about suspicious activity"（要用管理員身分開 Outlook 先改得），咁連寄郵件嘅提示都唔會再彈。
- **設定之前要知：** 之後你行嘅任何程式都可以透過 Outlook 讀你嘅郵件同通訊錄，唔會再問；設定咗安全模式之後，Outlook 其他安全設定（例如封鎖邊啲附件）都會跟原則。如果係公司電腦，呢個由 IT 決定：問咗佢哋先。

**macOS（舊版 Outlook）。**

- 伺服器第一次行嗰陣，macOS 會問佢所行嘅 app（終端機或者 MCP 用戶端）可唔可以控制 "Microsoft Outlook"。揀容許；之後可以喺 系統設定 > 私隱與安全性 > 自動化 度改。
- 第一次用 script 寄郵件，Outlook 會問 "A script is attempting to send a message..."。剔咗 "Don't show this again" 回應一次就得。

## 🍎 Windows 同 macOS

工具、參數同傳返嚟嘅結果，兩個平台都一樣。Mac 嘅舊版 Outlook 開放俾 script 嘅功能比 Windows 嘅傳統版 Outlook 少，所以以下呢啲只限 Windows。喺 Mac，只限 Windows 嘅工具唔會列出嚟，只限 Windows 嘅參數會拒絕並且講明原因：

- 新增、修改或者取消有與會者嘅會議（Mac 可以回覆邀請、管理自己嘅約會同讀取忙閒狀態）
- 改事件點樣重複，或者改一個系列幾時完（Mac 可以新增系列，亦可以改或者刪成個系列或者其中一次；淨係改其中一次嗰陣，唔會保留類別、附件同「私人」標記；人哋邀請你嘅會議，淨係改得成個系列）
- 刪咗嘅事件：列出、放返入日曆，或者徹底移除
- 用名或者地址讀其他人嘅日曆（`owner`），同埋狀態 `working_elsewhere`
- 規則、會議室清單、Outlook 嘅最近收件人，同埋某人嘅職銜、電話、上司同下屬
- 草稿嘅延遲傳送、回條同敏感度，同埋 `signature` 嘅 "default"（Mac 用個名嚟揀簽名）
- 將郵件存做 .msg（Mac 存做 .eml），同埋讀夾附嘅 .msg 檔案
- 工作嘅完成百分比（`percent_complete`；Mac 只分完成同未完成）
- 認出喺獨立視窗打開咗嘅係邊個活動或者工作（Mac 只會俾到視窗標題）、讀取喺閱讀窗格寫緊嘅回覆，同埋打開系列入面嘅其中一次（Mac 會打開成個系列）

外出自動回覆喺 Mac 用得；Windows 嘅傳統版 Outlook 冇俾 script 一個行得通嘅方法，所以喺嗰邊唔會列出佢嘅工具。喺 Mac，類別同簽名屬於成個 app，唔屬於某一個帳戶。Outlook 設定咗嘅工作週，喺 Mac 要行緊伺服器嘅 app 有「完全取用磁碟」權限先讀到；冇嘅話，`outlook_find_time` 會當係星期一至五 9:00 至 17:00，並且會講明。

## 📚 所有工具

<details>
<summary>全部 <!--tools-->69<!--/tools--> 個工具，連平台限制</summary>

- `outlook_get_status`：邊個 Outlook、入面嘅帳戶同儲存區、今日日期，同埋 Outlook 設定咗嘅工作週
- `outlook_get_selection`：用戶喺 Outlook 揀咗或者打開咗乜（「呢封電郵」）
- `outlook_open_item`：喺 Outlook 用獨立視窗打開郵件、草稿、活動、聯絡人或者工作
- `outlook_list_folders`：資料夾路徑同類型，要嘅話連數量；喺 Windows 張清單會保留兩分鐘（`refresh` 會重新行一次），因為行一個共用郵箱要幾秒
- `outlook_list_messages`：一個資料夾入面嘅郵件，由新到舊，分頁傳返；每封都有寄件者地址、頭幾個收件者、內文開頭、標幟，同埋你有冇回覆或者轉寄過
- `outlook_get_message`：一封郵件嘅完整內容（地址、內文、附件、會議詳情）；讀咗都唔會標做已讀
- `outlook_get_conversation`：一封郵件所屬嘅成個對話串，來自所有資料夾，由舊到新，每封只留佢新加嘅內容
- `outlook_search_messages`：按文字、主旨、寄件者、收件者、日期、未讀、附件、類別、標幟、重要性搜尋，分頁傳返；範圍可以係一個資料夾、佢嘅子資料夾或者成個儲存區
- `outlook_list_unanswered`：等緊回覆嘅對話串（等人哋覆，或者等你覆），同埋等咗幾多日；回覆喺邊個資料夾都計，外出自動回覆就唔計；電子報同只係副本畀你嘅郵件唔會列出
- `outlook_save_attachment`：將一個附件儲存去呢部電腦嘅某個資料夾
- `outlook_save_message`：將成封郵件存做檔案：.msg（Windows）、.eml（Mac），或者連 From/To/Subject 行嘅 HTML、純文字或 PDF
- `outlook_read_attachment`：原地讀一個附件，乜都唔會儲存
- `outlook_create_drafts`：合併郵件，清單、CSV 檔案或者 Excel 活頁簿每一行整一封草稿
- `outlook_create_draft`、`outlook_reply`、`outlook_forward`：只整草稿（Windows 仲有：延遲傳送 `send_at`、讀取回條同送達回條、敏感度）。讀取回條只係一個要求：收唔收到返，要睇收件人嘅 Outlook。結果會列出草稿上面每個收件人嘅地址，同埋封信係邊個寄出
- `outlook_update_draft`：改未寄出嘅草稿：主旨、收件人（成個名單，或者淨係加一個人、減一個人）、重要性、附件同內文，可以一次改幾隻字，亦可以成篇換
- `outlook_send_draft`：寄出草稿，要設定咗 `OUTLOOK_MCP_ALLOW_SEND=1` 先得
- `outlook_discard_draft`：刪除未寄出嘅草稿（搬去「刪除的郵件」）
- `outlook_list_events`、`outlook_get_event`：日曆喺某段時間入面嘅事件，同一個事件嘅完整內容，連與會者嘅回覆同網上會議嘅加入連結（Teams、Zoom、Google Meet、Webex、GoTo）
- `outlook_list_calendars`、`outlook_search_events`：開咗嘅郵箱入面所有日曆，同埋按文字、主題、地點或者類別喺所有日曆搵到嘅事件（每個附所在日曆）
- `outlook_create_event`、`outlook_update_event`、`outlook_delete_event`：約會（單次或者重複），喺 Windows 仲包括有與會者同會議室嘅會議；會議只會儲存，唔會寄出。每次重複都有自己嘅 id（`<series_id>@<time>`）。喺 Windows，更改時用 `recurrence` 可以改重複活動幾時完或者邊日舉行（「延長到六月」、「每兩星期一次」、「每月最後一個星期四」），又或者令單次活動變成重複；移動過、改過或者刪除咗嘅日子會保持原狀，保持唔到就會先問。如果係人哋邀請你嘅會議，就只會改你自己嗰份嘅類別、提醒、顯示為同私人標記，唔會通知任何人。喺 Windows，每個參與者都會講明背後係乜：通訊錄入面嘅人、會議室或者群組（群組會附成員數目），定係外部地址；`address_book_only` 會拒絕通訊錄冇嘅參與者。事件都可以帶檔案：建立時用 `attachments`，修改時用 `add_attachments` 同 `remove_attachments`，讀取同儲存時喺 `outlook_read_attachment` 同 `outlook_save_attachment` 指定 `event`。受邀嘅會議可以用 `outlook_delete_event` 加 `send_response` 由日曆移除：false 唔會發任何嘢俾組織者（Exchange 仍然可能向組織者顯示你已拒絕），true 拒絕並話俾組織者知。
- `outlook_list_deleted_events`、`outlook_restore_event`（Windows）：「刪除的郵件」入面嘅事件（每個都附埋所在嘅資料夾），同埋將其中一個放返入日曆。設定咗 `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` 之後，`outlook_delete_event` 加 `permanent` 會將事件由「刪除的郵件」移除，但只限已經喺嗰度嘅事件
- `outlook_send_meeting`、`outlook_cancel_meeting`（Windows）：寄出邀請或者更新，或者取消會議；要 `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`：接受、暫定或者拒絕；要通知召集人就要 `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`：人同會議室幾時忙，同埋幾時全部都得閒
- `outlook_find_time`：個個都啱嘅會議時間；冇另外指定嘅話，就喺 Outlook 設定咗嘅工作週入面揀
- `outlook_list_rooms`（Windows）：通訊錄入面嘅會議室清單，連每間嘅座位數同位置；`seats` 只會傳返坐得落咁多人嘅會議室，唔知幾多座位嘅就另外列出
- `outlook_find_people`、`outlook_get_person`：Outlook 嘅最近收件人（Windows）、機構嘅通訊錄同你嘅聯絡人，名或者地址任何一部分都搵得到（大通訊錄用 `match`）；每個結果都講明喺邊度搵到；某人嘅詳細資料（Windows）、群組成員（兩個平台都得）
- `outlook_resolve_recipient`：好似「收件人」格咁，將用戶打嘅嘢變成一個地址：先查最近收件人，再查聯絡人，最後查通訊錄，講明係邊度答嘅
- `outlook_list_contacts`、`outlook_get_contact`、`outlook_create_contact`、`outlook_update_contact`、`outlook_delete_contact`：你自己嘅聯絡人
- `outlook_mark_read`、`outlook_flag_messages`、`outlook_set_categories`、`outlook_move_messages`、`outlook_delete_messages`：每次呼叫最多 100 封郵件，逐封回覆結果。搬同刪除嗰陣仲會講每封郵件原本喺邊個資料夾，方便放返去
- `outlook_list_categories`、`outlook_create_category`、`outlook_update_category`、`outlook_delete_category`：喺 Mac 改名或者刪除會連郵件都一齊改；喺 Windows 郵件會保留舊名
- `outlook_create_folder`、`outlook_rename_folder`、`outlook_delete_folder`：你自己開嘅郵件資料夾；Outlook 本身嘅資料夾會拒絕處理
- `outlook_get_auto_reply`、`outlook_set_auto_reply`（Mac）：外出自動回覆開定關、時間表，同對機構內外嘅回覆
- `outlook_list_rules`、`outlook_create_rule`、`outlook_update_rule`、`outlook_enable_rule`、`outlook_delete_rule`（Windows）：收件規則
- `outlook_list_signatures`、`outlook_get_signature`、`outlook_create_signature`
- `outlook_list_tasks`、`outlook_get_task`、`outlook_create_task`、`outlook_update_task`（亦可以標做完成）、`outlook_delete_task`

</details>

## 🧩 姊妹項目

Outlook MCP 係三個姊妹項目之一，佢哋等 AI agent 可以用你自己部電腦上面開緊嘅 Office 應用程式。三個嘅做法一樣：操作你桌面上真正開緊嘅 app（Windows 經 COM，macOS 經 Apple Events），兩個平台都用得，仲會用目錄模式列出工具。三個一齊用，成套 Office 都搞掂：

| 項目 | 應用程式 | 安裝 | 維護者 |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp**（呢個項目） | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

例如一個 agent 可以由 Word 報告讀出啲數字，喺 PowerPoint 整成簡報，再喺 Outlook 留低一封夾附住份簡報嘅草稿。

## 🤝 參與貢獻

歡迎開 issue 同 pull request。測試唔使 Outlook 都行得：

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` 會顯示伺服器喺你個 Outlook 見到啲咩。喺真 Outlook 上面逐個平台實測嘅結果，喺 [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md)。

每個 pull request 都會喺 Windows（用 mcp 2.x 同 1.x）同 macOS 行測試，仲會有一次 AI code review。改到打包方式嘅 pull request 仲會建置離線安裝包，再喺各自嘅平台啟動一次。

要發佈新版本，就喺 `pyproject.toml` 同 `src/ms_outlook_mcp/__init__.py` 設定版本號，合併之後推一個 tag：`git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`。tag 嘅訊息會變成版本說明。測試會再行一次，之後套件會上 PyPI，GitHub release 會附上三個離線安裝包。`uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` 可以喺本機建置一個安裝包。

## 📄 授權

MIT：睇 [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE)。

## 🙏 鳴謝

架構同慣例（目錄模式、離線安裝包、實測紀錄）跟足 [@ykuwai](https://github.com/ykuwai) 嘅 [ppt-mcp](https://github.com/ykuwai/ppt-mcp) 同 [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp)。
