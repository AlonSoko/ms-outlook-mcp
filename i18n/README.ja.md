<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <strong>日本語 (ja)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Windows と macOS のあなたの Outlook を AI エージェントが操作——<br>メール、予定表、連絡先、タスク、設定を扱う、<!--tools-->69<!--/tools--> ツールの MCP サーバー</strong>
</p>

<p align="center">
  🧩 Office アプリのための 3 つの姉妹プロジェクトのひとつ： <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **Microsoft の製品ではありません。** ms-outlook-mcp は独立したオープンソースのプロジェクトです。Microsoft が作成、推奨、後援、サポートするものではなく、Microsoft とは一切関係がありません。Microsoft、Outlook、Microsoft 365、Exchange は Microsoft グループの商標で、このプロジェクトが連携するソフトウェアを示すためだけに記載しています。

AI エージェントが、あなたのコンピューターで開いている Outlook を使えるようにする MCP（Model Context Protocol）サーバーです。Windows ではクラシック Outlook を COM オブジェクト モデルで、macOS ではレガシー Outlook を AppleScript で操作します。サーバー自身が Exchange や Microsoft 365、メールサーバーと通信することはなく、アプリの登録も API キーも管理者の同意も要りません。届く範囲は、サインイン済みの Outlook が届く範囲そのものです。自分のメールボックス、共有メールボックス、PST ファイル、組織のアドレス帳です。

> **状況:** メール、予定表、連絡先、タスク、メールボックスの設定は両方のプラットフォームで動きます。一方のプラットフォームの Outlook でできないことは、ツールがそう答えます。

## 🎬 デモ

Mac の Claude Code が、左の Outlook ウィンドウを操作する様子（2倍速）。プロンプトは 1 つだけです。未読メールと添付のレポートを要約し、返信の下書きを作り、会議を予定表に入れ、スプレッドシートの招待客 1 人ずつに Outlook の差し込み機能で招待状を作ります。何も送信されず、すべて下書きと予定表に残ります。

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ 主な特長

- **既定は下書き** — サーバーは下書きを書くだけで、`OUTLOOK_MCP_ALLOW_SEND=1` で起動しない限り何も送信しません。読んで送るのは Outlook からあなたが行います
- **人と同じように読む** — 読んでも既読になりません。スレッドはすべてのフォルダーから古い順にまとめて返り、各メッセージはそのメッセージで追加された文章だけになります
- **添付ファイルをその場で読む** — PDF、Word、Excel、PowerPoint、メール、HTML、テキストの添付ファイルを保存せずに読みます。画像は画像として返ります
- **あなたらしく書く** — 本文の下にあなたの署名、Outlook 自身のフォント、ヘブライ語やアラビア語の段落は自動で右から左に。下書きは数語ずつ変更でき、引用された元のメールはそのままです
- **差し込みメール** — リスト、CSV ファイル、Excel ブックの 1 行ごとに個別の下書きを 1 通作ります。下書きを作る前にプレビューできます
- **予定を組める予定表** — 人と会議室の空き時間情報と、全員に都合のよい会議の時間を、指定した勤務時間の中で探します（日曜〜木曜の週にも対応）
- **安全な一括変更** — 多数のメッセージを移動・削除するときは、まず対象を示し、10 件を超えると件数の確認が必要です。メッセージ、フォルダー、予定全体が完全に削除されることはありません。唯一の例外は Windows で、`OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` を付けてサーバーを起動したときの、削除済みアイテムにある予定です
- **オフラインで動く** — リリースごとに、インターネットに接続できないマシン向けに Python を同梱したバンドルがあります

## 📋 必要なもの

- Windows 10 / 11 と **クラシック Outlook**（「Outlook (classic)」）、または macOS と **レガシー Outlook**（Outlook > レガシー Outlook）。どちらのプラットフォームでも、新しい Outlook アプリはスクリプトで操作できません
- **Mac では、Microsoft 365 のメールボックスは EWS が有効な組織でのみ使えます：** 2026 年 10 月から、Microsoft はレガシー Outlook for Mac が使う接続（EWS）を順次停止しています。組織の管理者が有効にしている場合にだけ使え、2027 年 4 月にはすべての組織で終了します（[Microsoft のスケジュール](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)）。組織が自前で運用する Exchange サーバーでは、2029 年 10 月 9 日まで使えます（[Microsoft のページ](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)）。個人の Outlook.com のメールボックスは、2026 年 12 月の時点ではまだ接続できました
- Outlook が起動してサインインしていること。サーバーは起動中の Outlook に接続するだけで、起動はしません
- [uv](https://docs.astral.sh/uv/getting-started/installation/)（または Python 3.10 以降）

macOS では、最初の呼び出しでシステムのオートメーションの確認が出ます。サーバーを動かしているアプリに Microsoft Outlook の制御を許可してください。[Outlook のセキュリティ確認](#️-outlook-のセキュリティ確認) を参照してください。

## 🚀 はじめかた

標準の設定です。Claude Desktop、Cursor、`.mcp.json` など多くの MCP クライアントで使えます。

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

サーバーにメールを送信させるには、`args` の隣に `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` を追加します。

### Claude Code

**ユーザー単位**（すべてのプロジェクトで使用）
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**プロジェクト単位**（`.mcp.json` に保存してチームで共有）
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

または、上の標準の設定を `~/.cursor/mcp.json` に追加します。

### Claude Desktop

上の標準の設定を `claude_desktop_config.json` に書きます。場所は Windows が `%APPDATA%\Claude\`、macOS が `~/Library/Application Support/Claude/` です。

### Codex

`~/.codex/config.toml` に書きます。

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### ツールとしてインストール

```bash
uv tool install ms-outlook-mcp
```

そのうえで、クライアントにコマンド `ms-outlook-mcp` を指定します。`ms-outlook-mcp --check` は、見つかった Outlook とそのアカウントとストア、または Outlook に届かない理由を表示します。

### オフラインバンドル

インターネットに接続できないマシン向けに、各 [リリース](https://github.com/AlonSoko/ms-outlook-mcp/releases) にはポータブルな Python と必要なものをすべて入れたバンドルがあります。Windows x64、ARM の Windows、Apple シリコンの macOS 用で、ファイル名は `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz` です。展開して `check.cmd`（Windows）または `check.command`（Mac）を実行し、クライアントに `run-ms-outlook-mcp.cmd` または `run-ms-outlook-mcp.sh` を指定します。手順は同梱の README.txt にあります。

### ソースから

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

## 🛠️ ツール

| 分野 | ツール |
|---|---|
| アカウントとフォルダー | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| メールを読む | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| 添付ファイルとファイル | `read_attachment`, `save_attachment`, `save_message` |
| メールを書く | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts`（差し込みメール） |
| 整理 | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, 分類項目 |
| 予定表 | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| スケジュール調整 | `get_free_busy`, `find_time`, `list_rooms` |
| 人 | `find_people`, `get_person`, 連絡先（一覧、取得、作成、更新、削除） |
| タスク | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| 設定 | 自動応答（不在時）、仕分けルール、署名 |

ツール名はすべて `outlook_` で始まります。各ツールの働きとプラットフォームごとの制限を含む全一覧は、下の [全ツール一覧](#-全ツール一覧) にあります。

## 💡 プロンプトの例

やりたいことを普通の言葉で伝えるだけです。

**メールの仕分け**

> *「未読メールに目を通して、それぞれ要約して、添付のレポートも読んで、返信が必要なものには下書きを作って」*

**スレッド**

> *「オフィス移転のスレッドを探して、決まったことと、まだ決まっていないことを教えて」*

**スケジュール調整**

> *「来週、Ana と Chen と私の全員が空いている 1 時間を、4 人が入れる会議室付きで探して、予定表に入れて」*

**差し込みメール**

> *「guests.xlsx の招待客ひとりひとりに、その人のセッションの時間でワークショップの招待状の下書きを作って。作る前に最初の 3 通を見せて」*

**片付け**

> *「受信トレイにある 1 か月より前のニュースレターをすべてアーカイブに移して。先に一覧を見せて」*

**不在**

> *「来週の日曜から木曜まで自動応答をオンにして、Chen が代わりに対応すると書いて」*

## 🔍 機能の詳細

### 📬 アカウントとストア

`outlook_get_status` は、アカウントとストア（メールボックス、共有メールボックス、ローカルのファイル）を答えます。ストアはすべてのフォルダーパスの先頭の部分で、たとえば `Team Support/Inbox` です。ストアのないパスは既定のストアを指すので、`Inbox` だけでも使えます。`Sent Items`、`Drafts`、`Deleted Items`、`Junk Email` は、どの言語のメールボックスでもそのフォルダーを指します。Mac ではアカウントを指定してください。既定のアカウントが思っているのとは別のメールボックスのことがあります。

### ✍️ 下書きをその場で直す

`outlook_create_draft`、`outlook_reply`、`outlook_forward` は、プレーンテキスト（段落の間は空行）か HTML を受け取ります。`signature` で本文の下にあなたの署名を入れます（"default"、または `outlook_list_signatures` で得た名前）。変更を頼むと、`outlook_update_draft` が同じ下書きを変更します。数語なら `edits`（書式はそのまま）、自分の文章を書き直すなら `body` です。どちらの場合も、引用された元のメールと署名は残ります。Windows では、下書きに配信タイミング、開封確認と配信確認、秘密度も設定できます。`from_mailbox` を使うと、共有メールボックスや、許可をくれた人の代わりに書けます。Windows では、共有メールボックスにあるメールへの返信の下書きは、指定がなければそのメールボックスが差出人になります。

### 🧵 スレッド

`outlook_get_conversation` は、受信トレイも送信済みアイテムも含め、すべてのフォルダーからスレッド全体を古い順にまとめ、各メッセージをそのメッセージで追加された文章だけにします。エージェントがスレッドを要約したり返信したりするのに、引用を何度も読み直さずに済みます。

### 📎 添付ファイル

`outlook_read_attachment` は添付ファイルをその場で読みます。PDF、Word、Excel、PowerPoint、メール（.eml。Windows では .msg と添付された Outlook アイテムも）、HTML、RTF、テキストのファイルの文章を、長いときは分けて返します。画像（PNG、JPEG、GIF、WebP、3.7 MB まで）は、モデルが見られる画像として返ります。スキャンした PDF には読める文章がなく、古い .doc/.xls/.ppt ファイルは拒否します。

### 📨 差し込みメール

`outlook_create_drafts` は、リスト（行、CSV ファイル、Excel ブック）の 1 行ごとに下書きを 1 通作ります。件名と本文には `{{column}}` のプレースホルダーを使え、行ごとに添付ファイルも付けられます。下書きを作る前にすべての行を確認し、`preview` を付けると最初の 3 通を作らずに見せます。

### 🗓️ 予定表とスケジュール調整

期間内の予定（定期的な予定は各回を個別に）、共有メールボックスや同僚の予定表、出席者の返答を読めます。`outlook_find_time` は、全員が空いている時間を提案します。必須と任意の出席者、会議室の候補、勤務時間と勤務日を指定でき、仮の予定を予定ありとみなすか空きとみなすかも選べます。定期的な予定の 1 回だけを変更、削除することもできます。Windows では会議の作成、送信、更新、キャンセルができます。

### 🧹 一括変更を安全に

既読にする、フラグを付ける、分類する、移動する、削除するは、1 回の呼び出しで最大 100 件のメッセージを扱い、メッセージごとに結果を返します。移動と削除は `dry_run` で、何も変えずに各 ID が何かを一覧にできます。一度に 10 件を超えるときは `confirmed_count`（ユーザーが一覧を見て同意した件数）が必要です。削除は削除済みアイテムへの移動で、すでに削除済みアイテムにあるものは、完全な削除になるため拒否します。

## ⚙️ 詳細設定

サーバーの環境変数:

| 変数 | 内容 |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | メール、会議の招待、更新、キャンセル、返答の送信をサーバーに許可します。既定はオフで、そのときサーバーは下書きを作って会議を保存し、送信は Outlook からあなたが行います。 |
| `OUTLOOK_TOOL_MODE=full` | 3 つのカタログ用ツールの代わりに、全ツールをそれぞれ一覧に出します。 |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | 1 回の移動や削除で、`confirmed_count` なしに扱えるメッセージの件数。0 にすると毎回確認します。 |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: `outlook_delete_event` に `permanent` を付けて、削除済みアイテムにある予定を消せるようにします。既定はオフで、完全に削除されるものはありません。 |

### ツール一覧: カタログモード

クライアントは、一覧にあるツールの説明をリクエストのたびに送ります。既定ではサーバーは 3 ツールだけを一覧に出し、モデルはそれを通して残りのツールを使います。

| ツール | 内容 |
|---|---|
| `outlook_describe` | 名前なしで呼ぶと、お使いのプラットフォームで動くツールを 1 行ずつ一覧にします。名前を渡すと、その説明と引数を返します。 |
| `outlook_run` | ツールを 1 つ実行します: `{"tool": "outlook_list_messages", "params": {...}}` |
| `outlook_run_steps` | 複数のツールを 1 回の呼び出しで順に実行します。 |

ツール自体は同じです。カタログモードで失われるのは、クライアント側のツール単位の制御です。名前によるツールの承認やブロックは、各ツールではなく上の 3 ツールに対して効きます。それが必要なクライアントでは `OUTLOOK_TOOL_MODE=full` にしてください。

### 🔒 セキュリティ

サーバーはあなたのコンピューター上であなたの権限で動き、stdio で 1 つのローカルクライアントと通信します。ポートは開かず、サーバー自身がネットワークにアクセスすることもありません。すべては開いている Outlook を通して行われます。

これらのツールを使う AI は、あなたのメール、予定表、連絡先を読め、あなたの名前で下書きを書けます。メッセージや添付ファイル、Web ページに含まれる文章が AI を誘導しようとすることもあります。知らない人からのメールを扱うときは AI の動作を確かめ、必要がない限り送信はオフのままにし、必要に応じてツールの呼び出しを承認してください。

## 🛡️ Outlook のセキュリティ確認

Outlook は、信頼していないプログラムからのスクリプト操作を警戒します。Outlook が確認のダイアログを出すと、誰かが答えるまで呼び出しは止まります。そのため、確認に当たった呼び出しは待ち、60 秒たつと「Outlook did not answer」で失敗します。Outlook で確認に答えてから、もう一度試してください。待っていた変更（新しい予定、送信するメールなど）は、答えたあとに実行されることがあります。そのため、サーバーはそのまま再実行はしません。間を置かずにもう一度呼び出すと、最初の呼び出しの結果が返ります。

**Windows（クラシック Outlook）。** プログラムがアドレスやアドレス帳を読むとき、または送信するとき、Outlook は「A program is trying to access e-mail address information stored in Outlook」（または「...to send e-mail on your behalf」）と確認します。これはコンピューターが保護されていないと Outlook が判断したときだけです。File > Options > Trust Center > Trust Center Settings > Programmatic Access を参照してください。この節の確認や設定の名前は英語版 Outlook の表示のままです。日本語版では同じ項目が日本語で表示されます。

- **ウイルス対策の状態が「Valid」**（最新の Microsoft Defender や管理されたウイルス対策ソフトでは通常こうなります）: 確認は出ません。
- **そうでないとき** は、そのたびに「Allow access for」で最大 10 分を選んで答えられます。
- **確認を出さないようにするには、スクリプトを実行します。** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd) を、同じフォルダーに [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) を置いて実行してください（どちらも Windows 用オフライン バンドルに入っています）。設定する内容を示して確認したあと、Windows が管理者の許可を求めます。その後、Outlook を終了して開き直します。プログラムが送信する前の確認は残ります。`-Send` を付けるとそれも承認します。`-Status` は現在の設定を表示し、`-Undo` は元に戻します。
- **グループ ポリシー（`gpedit.msc`）で手動で設定することもできます。** User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings で 「Outlook Security Mode」 を 「Use Outlook Security Group Policy」 にし、その中の Programmatic Security フォルダーで 「Configure Outlook object model prompt when reading address information」、「...when accessing an address book」、「...when executing Save As」 を 「Automatically Approve」 にします。ユーザー ポリシーとして設定し、セキュリティ モードも設定したときだけ有効です。Programmatic Access を 「Never warn me about suspicious activity」 にする方法もあり（Outlook を管理者として実行したときだけ変更できます）、この場合は送信時の確認も出なくなります。
- **設定する前に：** 実行するどのプログラムも、確認なしに Outlook を通じてメールとアドレス帳を読めるようになります。また、セキュリティ モードを設定すると、ブロックする添付ファイルなど Outlook のほかのセキュリティ設定もポリシーに従います。会社のコンピューターでは、それは IT 部門が決めることです。先に相談してください。

**macOS（レガシー Outlook）。**

- サーバーを初めて動かすと、macOS が、サーバーを動かしているアプリ（ターミナルまたは MCP クライアント）に「Microsoft Outlook」の制御を許可するか確認します。許可してください。あとからシステム設定 > プライバシーとセキュリティ > オートメーション で変更できます。
- スクリプトで初めて送信すると、Outlook が「A script is attempting to send a message...」と確認します。「Don't show this again」にチェックを入れて一度答えてください。

## 🍎 Windows と macOS

ツール、引数、応答は両方のプラットフォームで同じです。Mac のレガシー Outlook は Windows のクラシック Outlook よりスクリプトでできることが少ないため、次のものは Windows だけです。Mac では、Windows 専用のツールは一覧に出ず、Windows 専用の引数は理由を示して断ります。

- 出席者のいる会議の作成、変更、キャンセル（Mac は招待への返答、自分の予定の管理、空き時間情報の読み取りができます）
- 予定の繰り返し方や、定期的な予定の終了日の変更（Mac では定期的な予定を作成でき、全体または 1 回だけを変更、削除できます。1 回だけには、分類項目、添付ファイル、非公開の設定は保存されません。招待された会議では、変更できるのは定期的な会議全体だけです）
- 削除した予定の一覧、予定表に戻す操作、完全な削除
- 名前やアドレスで指定した他の人の予定表（`owner`）と、公開方法 `working_elsewhere`
- 仕分けルール、会議室の一覧、Outlook の最近の宛先、人の役職、電話番号、上司、部下
- 下書きの配信タイミング、確認メッセージ、秘密度と、`signature` の "default"（Mac では署名を名前で指定します）
- メッセージの .msg での保存（Mac は .eml で保存します）と、添付された .msg ファイルの読み取り
- タスクの達成率（`percent_complete`。Mac は完了か未完了かだけです）
- 別ウィンドウで開いている予定やタスクの特定（Mac ではウィンドウのタイトルだけがわかります）、閲覧ウィンドウで書きかけの返信の取得、定期的な予定の 1 回だけを開くこと（Mac では定期的な予定全体が開きます）

自動応答（不在時）は Mac で動きます。Windows のクラシック Outlook ではスクリプトから使える手段がないため、そのツールは一覧に出ません。Mac では、分類項目と署名はアカウントごとではなくアプリ全体のものです。Outlook で設定した稼働日と稼働時間は、サーバーを動かしているアプリにフルディスクアクセスがある場合だけ Mac で読み取れます。ない場合、`outlook_find_time` は月曜から金曜の 9:00～17:00 を使い、そのことを伝えます。

## 📚 全ツール一覧

<details>
<summary>全 <!--tools-->69<!--/tools--> ツールとプラットフォームごとの制限</summary>

- `outlook_get_status`: どの Outlook か、そのアカウントとストア、今日の日付、Outlook で設定された稼働日と稼働時間
- `outlook_get_selection`: ユーザーが Outlook で選択しているもの、開いているもの（「このメール」）
- `outlook_open_item`: メッセージ、下書き、予定、連絡先、タスクを Outlook の独立したウィンドウで開きます
- `outlook_list_folders`: フォルダーのパスと種類、求めに応じて件数。共有メールボックスをたどるには数秒かかるため、Windows では一覧を 2 分間保持します（`refresh` でたどり直します）
- `outlook_list_messages`: フォルダーのメッセージを新しい順に、ページ単位で。差出人のアドレス、最初の数人の宛先、本文の冒頭、フラグ、返信・転送したかどうかも表示
- `outlook_get_message`: 1 通のメッセージの全体（アドレス、本文、添付ファイル、会議の詳細）。読んでも既読になりません
- `outlook_get_conversation`: メッセージのスレッド全体をすべてのフォルダーから古い順に。各メッセージはそのメッセージで追加された文章だけ
- `outlook_search_messages`: 文章、件名、差出人、宛先、日付、未読、添付ファイル、分類項目、フラグ、重要度で検索し、ページ単位で表示。フォルダー、そのサブフォルダー、またはストア全体が対象
- `outlook_list_unanswered`: 返信待ちのスレッド（相手からの返信待ち、または自分が未返信のもの）と待っている日数。返信はどのフォルダーにあっても数え、不在時の自動応答は数えない。ニュースレターや CC で受け取っただけのメールは除外
- `outlook_save_attachment`: 添付ファイル 1 つをこのコンピューターのフォルダーに保存
- `outlook_save_message`: メッセージ全体をファイルに保存。.msg（Windows）、.eml（Mac）、または差出人・宛先・件名の行付きの HTML、テキスト、PDF
- `outlook_read_attachment`: 添付ファイル 1 つをその場で読みます。何も保存しません
- `outlook_create_drafts`: 差し込みメール。リスト、CSV ファイル、Excel ブックの 1 行ごとに下書きを 1 通
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: 下書きのみ（Windows ではさらに、配信タイミング `send_at`、開封確認と配信確認、秘密度）。開封確認は要求するだけで、返ってくるかどうかは相手の Outlook しだいです。結果には、下書きの宛先全員のアドレスと差出人が示されます
- `outlook_update_draft`: 未送信の下書きを変更します。件名、宛先（一覧全体、または 1 人だけの追加や削除）、重要度、添付ファイル、本文（数語ずつ、または全体）
- `outlook_send_draft`: 下書きを送信します。`OUTLOOK_MCP_ALLOW_SEND=1` のときだけ
- `outlook_discard_draft`: 未送信の下書きを削除します（削除済みアイテムへ）
- `outlook_list_events`, `outlook_get_event`: 予定表の期間内の予定と、1 件の予定の全体。出席者の返答と、オンライン会議の参加リンク（Teams、Zoom、Google Meet、Webex、GoTo）付き
- `outlook_list_calendars`、`outlook_search_events`: 開いているメールボックスのすべての予定表と、語句・件名・場所・分類で全予定表から探した予定（それぞれどの予定表にあるかつき）
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`: 予定（1 回だけのものと定期的なもの）。Windows では出席者や会議室のある会議も。会議は保存するだけで送信しません。定期的な予定の各回に個別の ID があります（`<series_id>@<time>`）。Windows では、変更時の `recurrence` で定期的な予定の終了日や曜日を変えられ（「6 月まで延長」「2 週間ごと」「毎月最終木曜日」）、1 回だけの予定を定期的な予定にもできます。移動・変更・削除した回はそのまま残り、残せないときは先に確認します。招待された会議では、自分のコピーの分類、アラーム、公開方法、非公開の設定だけを変更でき、誰にも通知されません。Windows では各出席者について、アドレス帳の人、会議室、グループ（グループはメンバー数つき）か外部アドレスかを示します。`address_book_only` を指定すると、アドレス帳にない出席者を断ります。予定にもファイルを添付できます。作成時は `attachments`、変更時は `add_attachments` と `remove_attachments`、読み取りと保存は `outlook_read_attachment` と `outlook_save_attachment` に `event` を指定します。招待された会議は `outlook_delete_event` と `send_response` で予定表から外せます。false は開催者に何も送らずに外し（Exchange が開催者に辞退を表示することはあります）、true は辞退して開催者に伝えます。
- `outlook_list_deleted_events`、`outlook_restore_event`（Windows）: 削除済みアイテムにある予定（それぞれ、入っているフォルダー付き）と、その予定を予定表に戻す操作。`OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` のときは、`outlook_delete_event` に `permanent` を付けると予定を削除済みアイテムから消します。対象は削除済みアイテムにある予定だけです
- `outlook_send_meeting`, `outlook_cancel_meeting`（Windows）: 招待や更新の送信、またはキャンセル。`OUTLOOK_MCP_ALLOW_SEND=1` が必要です
- `outlook_respond_to_meeting`: 承諾、仮承諾、辞退。開催者に知らせるには `OUTLOOK_MCP_ALLOW_SEND=1` が必要です
- `outlook_get_free_busy`: 人と会議室の予定ありの時間と、全員が空いている時間
- `outlook_find_time`: 全員に都合のよい会議の時間。指定がなければ Outlook で設定された稼働日と稼働時間の中から選びます
- `outlook_list_rooms`（Windows）: アドレス帳の会議室の一覧。各会議室の席数と場所付き。`seats` を渡すと、その人数が入れる会議室だけを返し、席数がわからない会議室は別に示します
- `outlook_find_people`, `outlook_get_person`: Outlook の最近の宛先（Windows）、組織のアドレス帳、あなたの連絡先。名前やアドレスのどの部分でも一致します（大きなアドレス帳では `match`）。各結果には見つかった場所が付きます。人の詳細（Windows）、グループのメンバー（両方）
- `outlook_resolve_recipient`: ユーザーが入力したものを、宛先欄と同じように 1 つのアドレスにします。最近の宛先、連絡先、アドレス帳の順に調べ、どこで見つかったかを返します
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact`: あなた自身の連絡先
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages`: 1 回の呼び出しで最大 100 件、メッセージごとに結果を返します。移動と削除では、元に戻せるように、それぞれがあったフォルダーも返します
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category`: Mac では名前の変更や削除がメッセージにも及びます。Windows ではメッセージに古い名前が残ります
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`: 自分で作ったメールフォルダー。Outlook 自身のフォルダーは拒否します
- `outlook_get_auto_reply`, `outlook_set_auto_reply`（Mac）: 自動応答のオン・オフ、期間、組織内と組織外への返信
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule`（Windows）: 受信メールの仕分けルール
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task`（完了にもできます）, `outlook_delete_task`

</details>

## 🧩 姉妹プロジェクト

Outlook MCP は、あなたのコンピューターで開いている Office アプリを AI エージェントが使えるようにする 3 つの姉妹プロジェクトのひとつです。どれも同じ作りです。デスクトップで開いている本物のアプリを操作し（Windows では COM、macOS では Apple Events）、両方のプラットフォームで動き、ツールをカタログモードで一覧します。組み合わせれば Office 全体を使えます。

| プロジェクト | アプリ | インストール | メンテナー |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** （このプロジェクト） | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

たとえば 1 つのエージェントが、Word の報告書から数字を読み取り、PowerPoint でスライドにまとめ、そのスライドを添付した下書きを Outlook に残せます。

## 🤝 コントリビュート

Issue とプルリクエストを歓迎します。テストは Outlook なしで動きます。

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` で、サーバーがあなたの Outlook に何を見ているかがわかります。実機の Outlook でプラットフォームごとに測定したことは [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md) にあります。

プルリクエストのたびに、Windows（mcp 2.x と 1.x）と macOS でテストが走り、AI によるコードレビューが行われます。パッケージングを変えるプルリクエストでは、オフラインバンドルもビルドし、それぞれのプラットフォームで起動します。

リリースするには、`pyproject.toml` と `src/ms_outlook_mcp/__init__.py` のバージョンを設定してマージし、タグをプッシュします: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`。タグのメッセージがリリースノートになります。テストがもう一度走ったあと、パッケージが PyPI に公開され、GitHub のリリースに 3 つのオフラインバンドルが付きます。`uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` でバンドルをローカルにビルドできます。

## 📄 ライセンス

MIT: [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE) を参照してください。

## 🙏 クレジット

構成と慣習（カタログモード、オフラインバンドル、測定の記録）は、[@ykuwai](https://github.com/ykuwai) による [ppt-mcp](https://github.com/ykuwai/ppt-mcp) と [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) にならっています。
