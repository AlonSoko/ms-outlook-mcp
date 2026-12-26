<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <strong>Русский (ru)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Ваш собственный Outlook под управлением ИИ-агента в Windows и macOS —<br>MCP-сервер для почты, календаря, контактов, задач и настроек (инструментов: <!--tools-->69<!--/tools-->).</strong>
</p>

<p align="center">
  🧩 Один из трёх родственных проектов для приложений Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **Это не продукт Microsoft.** ms-outlook-mcp — независимый проект с открытым исходным кодом. Microsoft не создаёт, не одобряет, не спонсирует и не поддерживает его и никак с ним не связана. Microsoft, Outlook, Microsoft 365 и Exchange — товарные знаки группы компаний Microsoft; здесь они упоминаются только для того, чтобы назвать программы, с которыми работает этот проект.

MCP-сервер (Model Context Protocol), который даёт ИИ-агентам доступ к программе Outlook, открытой на вашем компьютере: к классическому Outlook в Windows через его объектную модель COM и к устаревшему Outlook в macOS через AppleScript. Сам он никогда не обращается к Exchange, Microsoft 365 или какому-либо почтовому серверу, не требует регистрации приложения, API-ключа или согласия администратора и видит ровно то, что видит ваш Outlook, в котором выполнен вход: ваш почтовый ящик, общие ящики, PST-файлы и адресную книгу организации.

> **Статус:** Почта, календарь, контакты, задачи и настройки ящика работают на обеих платформах; если Outlook на одной из платформ чего-то не умеет, инструмент так и сообщает.

## 🎬 Демонстрация

Claude Code на Mac управляет окном Outlook слева (ускорено в 2 раза). Один запрос: кратко изложить непрочитанную почту и вложенный отчёт, подготовить черновики ответов, внести встречи в календарь, а затем с помощью слияния Outlook сделать приглашение для каждого гостя из электронной таблицы. Ничего не отправляется: всё оказывается в «Черновиках» и в календаре.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ Основные возможности

- **Черновики по умолчанию** — сервер пишет черновики и ничего не отправляет, если вы не запустили его с `OUTLOOK_MCP_ALLOW_SEND=1`. Читаете и отправляете вы сами из Outlook
- **Читает как человек** — чтение никогда не помечает сообщение как прочитанное. Переписка целиком собирается из всех папок, от старых сообщений к новым, и в каждом сообщении остаётся только добавленный им текст
- **Вложения читаются на месте** — вложения PDF, Word, Excel, PowerPoint, письма, HTML и текстовые файлы читаются без сохранения; изображения возвращаются как изображения
- **Пишет как вы** — ваша подпись под текстом, шрифты самого Outlook, а абзацы на иврите или арабском сами выстраиваются справа налево. Черновик правится по нескольку слов за раз, с сохранением цитируемого оригинала
- **Слияние** — по одному персональному черновику на каждую строку списка, CSV-файла или книги Excel, с предварительным просмотром до создания черновиков
- **Календарь, который планирует** — занятость людей и переговорных и время встречи, удобное всем, в пределах заданных вами рабочих часов (в том числе при рабочей неделе с воскресенья по четверг)
- **Безопасные массовые изменения** — при перемещении или удалении многих сообщений сначала показывается, что будет затронуто, а если их больше 10, нужно подтвердить количество. Сообщения, папки и события целиком никогда не удаляются безвозвратно. Единственное исключение, в Windows: события, которые уже лежат в «Удаленных», если сервер запущен с `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **Работает без интернета** — в каждом релизе есть пакет со своим Python для компьютеров без доступа к интернету

## 📋 Требования

- Windows 10 или 11 с **классическим Outlook** ("Outlook (classic)") или macOS с **устаревшим Outlook** (Outlook > Legacy Outlook). Новое приложение Outlook ни на одной из платформ не поддерживает управление скриптами
- **На Mac — не с почтовым ящиком Microsoft 365:** с октября 2026 года устаревший Outlook для Mac больше не подключается к Exchange Online. С собственным сервером Exchange организации он работает до 9 октября 2029 года ([страница Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac))
- Outlook открыт и в нём выполнен вход: сервер подключается к нему и никогда не запускает его сам
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (или Python 3.10 и новее)

В macOS при первом вызове система показывает запрос на автоматизацию: разрешите приложению, под которым работает сервер, управлять Microsoft Outlook. См. [Запросы безопасности Outlook](#️-запросы-безопасности-outlook).

## 🚀 Начало работы

Стандартная конфигурация — подходит для Claude Desktop, Cursor, `.mcp.json` и большинства других MCP-клиентов:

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

Чтобы сервер мог отправлять почту, добавьте `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` рядом с `args`.

### Claude Code

**Для пользователя** (доступно во всех проектах)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**Для проекта** (хранится в `.mcp.json`, общий для всей команды)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

Или добавьте вручную в `~/.cursor/mcp.json` стандартную конфигурацию выше.

### Claude Desktop

Добавьте стандартную конфигурацию выше в `claude_desktop_config.json`. Он находится в `%APPDATA%\Claude\` в Windows и в `~/Library/Application Support/Claude/` в macOS.

### Codex

Отредактируйте `~/.codex/config.toml`:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### Установка как инструмента

```bash
uv tool install ms-outlook-mcp
```

Затем укажите клиенту команду `ms-outlook-mcp`. `ms-outlook-mcp --check` показывает, какой Outlook найден, его учётные записи и хранилища, или объясняет, почему до Outlook не удаётся достучаться.

### Офлайн-пакеты

Для компьютеров без доступа к интернету в каждом [релизе](https://github.com/AlonSoko/ms-outlook-mcp/releases) есть пакет с переносимым Python и всем необходимым — для Windows x64, Windows on ARM и macOS на Apple silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Распакуйте его, запустите `check.cmd` (Windows) или `check.command` (Mac) и укажите клиенту `run-ms-outlook-mcp.cmd` или `run-ms-outlook-mcp.sh`. Пошаговая инструкция — в его README.txt.

### Из исходного кода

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

## 🛠️ Инструменты

| Область | Инструменты |
|---|---|
| Учётные записи и папки | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| Чтение почты | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| Вложения и файлы | `read_attachment`, `save_attachment`, `save_message` |
| Написание писем | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts` (слияние) |
| Упорядочивание | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, категории |
| Календарь | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| Планирование | `get_free_busy`, `find_time`, `list_rooms` |
| Люди | `find_people`, `get_person`, контакты (список, просмотр, создание, изменение, удаление) |
| Задачи | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| Настройки | автоответ (нет на месте), правила, подписи |

Имя каждого инструмента начинается с `outlook_`. Полный список с описанием каждого инструмента и ограничениями по платформам — ниже, в разделе [Все инструменты](#-все-инструменты).

## 💡 Примеры запросов

Просто опишите обычными словами, что вам нужно.

**Разбор почты**

> *«Просмотри мою непрочитанную почту: кратко изложи каждое сообщение, прочитай вложенный отчёт и подготовь черновики ответов там, где они нужны».*

**Переписка**

> *«Найди переписку о переезде офиса и расскажи, что решили и что ещё не решено».*

**Планирование**

> *«Найди на следующей неделе час, когда свободны Ана, Чэнь и я, с переговорной на четверых, и внеси встречу в мой календарь».*

**Слияние**

> *«Сделай для каждого гостя из guests.xlsx черновик приглашения на наш семинар на время его сессии. Покажи первые три, прежде чем создавать их».*

**Наведение порядка**

> *«Перенеси все рассылки старше месяца из папки „Входящие“ в „Архив“. Сначала покажи мне список».*

**Отпуск**

> *«Включи мой автоответ с воскресенья по четверг следующей недели и напиши, что меня замещает Чэнь».*

## 🔍 Возможности подробнее

### 📬 Учётные записи и хранилища

`outlook_get_status` называет учётные записи и хранилища: почтовые ящики, общие ящики и локальные файлы. Хранилище — первая часть любого пути к папке, например `Team Support/Inbox`; путь без него означает хранилище по умолчанию, поэтому `Inbox` работает. `Sent Items`, `Drafts`, `Deleted Items` и `Junk Email` находят эти папки в почтовом ящике на любом языке. На Mac указывайте учётную запись: по умолчанию может оказаться не тот ящик, который вы ожидаете.

### ✍️ Черновики, которые правятся на месте

`outlook_create_draft`, `outlook_reply` и `outlook_forward` принимают обычный текст (абзацы разделяются пустыми строками) или HTML. `signature` добавляет вашу подпись под текстом ("default" или имя из `outlook_list_signatures`). Когда вы просите внести правки, `outlook_update_draft` меняет тот же черновик: `edits` — для нескольких слов (форматирование сохраняется), `body` — чтобы переписать ваш текст. В обоих случаях цитируемый оригинал и подпись остаются. В Windows у черновиков также можно задать отложенную доставку, уведомления о прочтении и доставке и уровень конфиденциальности. `from_mailbox` пишет от имени общего почтового ящика или человека, который дал вам на это разрешение; в черновике ответа на сообщение из общего ящика отправителем указан этот ящик, если вы не попросите иначе.

### 🧵 Переписки

`outlook_get_conversation` собирает переписку целиком из всех папок — и из «Входящих», и из «Отправленных», — от старых сообщений к новым и оставляет в каждом сообщении только добавленный им текст. Это именно то, что нужно агенту, чтобы кратко изложить переписку или ответить на неё, не перечитывая каждую цитату заново.

### 📎 Вложения

`outlook_read_attachment` читает вложение там, где оно находится: текст файла PDF, Word, Excel, PowerPoint, письма (.eml; в Windows также .msg и вложенные элементы Outlook), HTML, RTF или текстового файла — по частям, если он длинный. Изображение (PNG, JPEG, GIF, WebP до 3,7 МБ) возвращается как изображение, которое модель может увидеть. В отсканированных PDF нет текста для чтения, а старые файлы .doc/.xls/.ppt не принимаются.

### 📨 Слияние

`outlook_create_drafts` создаёт по одному черновику на каждую строку списка (строки, CSV-файл или книга Excel) с заполнителями `{{column}}` в теме и тексте и с вложениями для каждой строки. Все строки проверяются до создания первого черновика, а `preview` показывает первые три, не создавая их.

### 🗓️ Календарь и планирование

События за период (каждое повторение отдельно), календарь общего ящика или коллеги, ответы участников. `outlook_find_time` предлагает время, когда свободны все, — с обязательными и необязательными участниками, выбором переговорных, рабочими часами и днями, а время «под вопросом» можно считать занятым или свободным. В Windows встречи создаются, отправляются, обновляются и отменяются, а одно повторение серии можно изменить отдельно.

### 🧹 Массовые изменения без риска

Пометка прочитанным, флажки, категории, перемещение и удаление принимают до 100 сообщений за вызов и отвечают по каждому сообщению отдельно. Перемещение и удаление принимают `dry_run`, чтобы перечислить, что стоит за каждым id, ничего не меняя, а для более чем 10 сообщений сразу требуется `confirmed_count` — число, с которым пользователь согласился, увидев список. Удаление переносит в «Удаленные» и отказывается удалять то, что уже там, поскольку это было бы безвозвратно.

## ⚙️ Настройки

Переменные окружения сервера:

| Переменная | Что делает |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | Разрешает серверу отправлять почту, приглашения на встречи, обновления, отмены и ответы. По умолчанию выключено: тогда сервер создаёт черновики и сохраняет встречи, а отправляете их вы из Outlook. |
| `OUTLOOK_TOOL_MODE=full` | Публикует каждый инструмент по отдельности вместо трёх инструментов каталога. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | Сколько сообщений можно переместить или удалить за раз, прежде чем потребуется `confirmed_count`. 0 — спрашивать каждый раз. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: позволяет `outlook_delete_event` с `permanent` убрать событие из папки «Удаленные». По умолчанию выключено: ничего не удаляется безвозвратно. |

### Список инструментов: режим каталога

Клиент отправляет описание каждого публикуемого инструмента с каждым запросом. По умолчанию сервер публикует три инструмента, и модель обращается к остальным через них:

| Инструмент | Что делает |
|---|---|
| `outlook_describe` | Без имён — список всех инструментов, по одной строке на каждый. С именами — их полное описание и аргументы. |
| `outlook_run` | Запускает один инструмент: `{"tool": "outlook_list_messages", "params": {...}}`. |
| `outlook_run_steps` | Запускает несколько по порядку за один вызов. |

Сами инструменты от этого не меняются. Режим каталога лишает клиента управления на уровне отдельных инструментов: разрешение или запрет инструмента по имени относится к трём инструментам выше, а не к каждому из остальных. Если клиент на это полагается, задайте `OUTLOOK_TOOL_MODE=full`.

### 🔒 Безопасность

Сервер работает на вашем компьютере с вашими правами и общается с одним локальным клиентом через stdio; он не открывает портов и сам не выполняет сетевых запросов. Всё проходит через открытый у вас Outlook.

ИИ, использующий эти инструменты, может читать вашу почту, календарь и контакты и писать черновики от вашего имени. Текст внутри письма, вложения или веб-страницы может пытаться управлять ИИ, поэтому следите за тем, что он делает с письмами от незнакомых людей, не включайте отправку без необходимости и подтверждайте вызовы инструментов там, где это важно.

## 🛡️ Запросы безопасности Outlook

Outlook защищает управление собой через скрипты от программ, которым не доверяет. Показанный им запрос блокирует вызов, пока кто-нибудь на него не ответит, поэтому вызов, наткнувшийся на такой запрос, ждёт и через 60 с завершается ошибкой "Outlook did not answer". Ответьте на запрос в Outlook и повторите попытку. Ожидавшее изменение (новое событие, письмо на отправку) может выполниться и после вашего ответа, поэтому сервер не выполняет его просто ещё раз: если вскоре повторить вызов, вернётся результат первого.

**Windows (классический Outlook).** Outlook спрашивает "A program is trying to access e-mail address information stored in Outlook" (или "...to send e-mail on your behalf"), когда программа читает адреса, адресную книгу или отправляет почту. Он делает это, только если не считает компьютер защищённым: см. File > Options > Trust Center > Trust Center Settings > Programmatic Access. Названия запросов и параметров в этом разделе приведены по английскому Outlook; Outlook на русском языке показывает те же элементы на русском.

- **Статус антивируса "Valid"** (обычный случай с актуальным Microsoft Defender или управляемым антивирусом): запросов нет.
- **В противном случае** можно каждый раз отвечать "Allow access for" на срок до 10 минут.
- **Чтобы убрать запросы, запустите скрипт:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), рядом с которым лежит [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) (оба есть в офлайн-пакете для Windows). Он сообщает, что именно задаст, спрашивает согласия, после чего Windows запрашивает администратора. Затем закройте Outlook и откройте его снова. Перед отправкой почты программой Outlook по-прежнему спрашивает; `-Send` разрешает и это. `-Status` показывает, что задано, `-Undo` отменяет.
- **Или вручную, через групповую политику** (`gpedit.msc`): в разделе User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings задайте для "Outlook Security Mode" значение "Use Outlook Security Group Policy", а в папке Programmatic Security задайте для "Configure Outlook object model prompt when reading address information", "...when accessing an address book" и "...when executing Save As" значение "Automatically Approve". Они действуют только как политики пользователя и только при заданном режиме безопасности. Для Programmatic Access можно также выбрать "Never warn me about suspicious activity" (изменить это можно, только если Outlook запущен от имени администратора): это убирает и запрос при отправке.
- **Прежде чем это делать:** любая запущенная вами программа сможет без запроса читать вашу почту и адресную книгу через Outlook, а при заданном режиме безопасности Outlook берёт из политики и остальные настройки безопасности, например блокировку вложений. На рабочем компьютере это решение ИТ-отдела: сначала спросите у них.

**macOS (устаревший Outlook).**

- При первом запуске сервера macOS спрашивает, может ли приложение, под которым он работает (терминал или MCP-клиент), управлять "Microsoft Outlook". Разрешите; позже это можно изменить в разделе «Системные настройки» > «Конфиденциальность и безопасность» > «Автоматизация».
- При первой отправке через скрипт Outlook спрашивает "A script is attempting to send a message...". Ответьте один раз, отметив "Don't show this again".

## 🍎 Windows и macOS

Инструменты, их аргументы и ответы одинаковы на обеих платформах. Устаревший Outlook для Mac даёт скриптам меньше возможностей, чем классический Outlook в Windows, поэтому следующее работает только в Windows, а на Mac инструмент об этом сообщает:

- Создание, изменение и отмена встреч с участниками (Mac отвечает на приглашения, ведёт собственные встречи и читает занятость)
- Создание повторяющегося события, а также изменение или удаление отдельного повторения серии (Mac показывает и читает каждое, а изменяет всю серию целиком)
- Удалённые события: их список, возврат события в календарь или удаление навсегда
- Календарь другого человека по имени или адресу (`owner`) и статус `working_elsewhere`
- Правила, список переговорных, недавние получатели Outlook, а также должность, телефоны, руководитель и подчинённые сотрудника
- Отложенная доставка, уведомления и уровень конфиденциальности в черновиках, а также значение "default" для `signature` (на Mac подпись указывают по имени)
- Письма от имени общего почтового ящика или другого человека (`from_mailbox`)
- Сохранение сообщения как .msg (Mac сохраняет .eml) и чтение вложенного файла .msg
- Процент выполнения задачи (`percent_complete`; Mac различает только «выполнена» и «не выполнена»)
- Какая встреча или задача открыта в отдельном окне (Mac даёт заголовок окна), какой ответ пишется в области чтения, и открытие отдельного повторения серии (Mac открывает всю серию)

Автоответ работает на Mac; классический Outlook в Windows не даёт скриптам рабочего способа до него добраться, поэтому там инструменты об этом сообщают. На Mac категории и подписи принадлежат приложению, а не отдельной учётной записи. Рабочую неделю, заданную в Outlook, там можно прочитать, только если у приложения, под которым работает сервер, есть полный доступ к диску; без него `outlook_find_time` берёт понедельник–пятницу с 9:00 до 17:00 и сообщает об этом.

## 📚 Все инструменты

<details>
<summary>Все инструменты (<!--tools-->69<!--/tools-->) с ограничениями по платформам</summary>

- `outlook_get_status`: какой Outlook, его учётные записи и хранилища, сегодняшняя дата и рабочая неделя, заданная в Outlook
- `outlook_get_selection`: что пользователь выделил или открыл в Outlook («это письмо»)
- `outlook_open_item`: открывает письмо, черновик, событие, контакт или задачу в отдельном окне Outlook
- `outlook_list_folders`: пути и типы папок, по запросу — количество элементов; в Windows список хранится две минуты (`refresh` обходит папки заново), так как обход общего ящика занимает секунды
- `outlook_list_messages`: сообщения папки, от новых к старым, постранично; у каждого адрес отправителя, первые получатели, начало текста, флажок и отметка, что вы ответили или переслали
- `outlook_get_message`: одно сообщение целиком (адреса, текст, вложения, сведения о встрече); чтение не помечает его прочитанным
- `outlook_get_conversation`: вся переписка, к которой относится сообщение, из всех папок, от старых к новым, в каждом сообщении — только добавленный им текст
- `outlook_search_messages`: по тексту, теме, отправителю, получателю, датам, непрочитанным, вложениям, категории, флажку, важности; постранично; в папке, её вложенных папках или во всём хранилище
- `outlook_list_unanswered`: переписка, где ждут ответа — от других или от вас, — и сколько дней; ответ засчитывается из любой папки, автоответ об отсутствии — нет; рассылки и письма, где вы только в копии, не показываются
- `outlook_save_attachment`: одно вложение в папку на этом компьютере
- `outlook_save_message`: всё сообщение в файл: .msg (Windows), .eml (Mac) либо HTML, текст или PDF со строками From/To/Subject
- `outlook_read_attachment`: одно вложение, прочитанное на месте, без сохранения
- `outlook_create_drafts`: слияние, по одному черновику на строку списка, CSV-файла или книги Excel
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: только черновики (в Windows также: отложенная доставка `send_at`, уведомления о прочтении и доставке, уровень конфиденциальности). Уведомление о прочтении только запрашивается: придёт ли оно, решает Outlook получателя. В ответе показаны адреса всех получателей черновика и от кого он
- `outlook_update_draft`: изменяет неотправленный черновик: тему, получателей (весь список или одного человека: добавить или убрать), важность, вложения и текст — по нескольку слов или целиком
- `outlook_send_draft`: отправляет черновик, только при `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: удаляет неотправленный черновик (в «Удаленные»)
- `outlook_list_events`, `outlook_get_event`: события календаря за период и одно событие целиком, с ответами участников
- `outlook_list_calendars`, `outlook_search_events`: все календари открытых почтовых ящиков и поиск событий по словам, теме, месту или категории во всех них, каждое с его календарём
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`: встречи в календаре, а в Windows — собрания с участниками, переговорными и повторением; собрание сохраняется, но не отправляется. У каждого повторения свой id (`<series_id>@<time>`). В собрании, на которое вас пригласили, меняются только категории, напоминание, статус занятости и пометка «частное» вашей собственной копии, и никто не получает уведомления. В Windows для каждого участника указано, что за ним стоит: человек, переговорная или группа из адресной книги (группа — с числом участников) или внешний адрес; `address_book_only` отклоняет участников, которых нет в адресной книге. К событиям тоже можно прикреплять файлы: `attachments` при создании, `add_attachments` и `remove_attachments` при изменении, а `event` в `outlook_read_attachment` и `outlook_save_attachment`. Встречу, на которую вас пригласили, `outlook_delete_event` убирает из календаря с `send_response`: false — ничего не отправляя организатору (Exchange всё же может показать ему отказ), true — отклоняя и сообщая ему.
- `outlook_list_deleted_events`, `outlook_restore_event` (Windows): события в папке «Удаленные», каждое с папкой, в которой оно лежит, и возврат одного из них в календарь. С `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` `outlook_delete_event` с `permanent` убирает событие из «Удаленных», и только то, что уже там лежит
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows): отправить приглашения или обновление либо отменить; требуют `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: принять, под вопросом или отклонить; чтобы уведомить организатора, нужен `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: когда заняты люди и переговорные и когда свободны все
- `outlook_find_time`: время встречи, удобное всем, в пределах рабочей недели, заданной в Outlook, если не указана другая
- `outlook_list_rooms` (Windows): список переговорных из адресной книги
- `outlook_find_people`, `outlook_get_person`: недавние получатели Outlook (Windows), адресная книга организации и ваши контакты, с поиском по любой части имени или адреса (`match` для больших адресных книг); у каждого результата указано, где он найден; сведения о человеке (Windows), участники группы (обе платформы)
- `outlook_resolve_recipient`: введённое пользователем, сведённое к одному адресу, как в поле «Кому»: сначала недавние получатели, затем контакты, затем адресная книга, с указанием, какой источник ответил
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact`: ваши собственные контакты
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages`: до 100 сообщений за вызов, с ответом по каждому сообщению. При перемещении и удалении сообщается и папка, откуда взято каждое, чтобы его можно было вернуть
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category`: на Mac переименование или удаление затрагивает и сообщения; в Windows у сообщений остаётся старое имя
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`: почтовые папки, созданные вами; собственные папки Outlook трогать нельзя
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac): автоответ — включение и выключение, расписание, ответы внутри организации и вне её
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule` (Windows): правила для входящей почты
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task` (также отмечает выполнение), `outlook_delete_task`

</details>

## 🧩 Родственные проекты

Outlook MCP — один из трёх родственных проектов, которые дают ИИ-агентам доступ к приложениям Office, открытым на вашем собственном компьютере. Устроены они одинаково: каждый управляет настоящим приложением, открытым на вашем рабочем столе (через COM в Windows и Apple Events в macOS), работает на обеих платформах и публикует свои инструменты в режиме каталога. Используйте их вместе, чтобы охватить весь пакет Office:

| Проект | Приложение | Установка | Сопровождающий |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (этот проект) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Например, один агент может взять цифры из отчёта в Word, сделать по ним слайды в PowerPoint и оставить в Outlook черновик с приложенной презентацией.

## 🤝 Участие в разработке

Issues и pull requests приветствуются. Тесты запускаются без Outlook:

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` показывает, что сервер видит в вашем Outlook. Что было измерено на настоящем Outlook, по каждой платформе, описано в [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

Для каждого pull request тесты запускаются в Windows (с mcp 2.x и 1.x) и macOS, и он проходит ревью кода с помощью ИИ. Pull request, меняющий упаковку, кроме того, собирает офлайн-пакеты и запускает каждый на своей платформе.

Чтобы выпустить релиз, укажите версию в `pyproject.toml` и `src/ms_outlook_mcp/__init__.py`, выполните слияние и отправьте тег: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. Сообщение тега становится примечаниями к выпуску. Тесты запускаются снова, затем пакет публикуется в PyPI, а релиз на GitHub получает три офлайн-пакета. `uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` собирает пакет локально.

## 📄 Лицензия

MIT: см. [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 Благодарности

Структура и соглашения (режим каталога, офлайн-пакет, заметки об измерениях) следуют [ppt-mcp](https://github.com/ykuwai/ppt-mcp) и [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) от [@ykuwai](https://github.com/ykuwai).
