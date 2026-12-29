<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <strong>עברית (he)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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

<p align="center" dir="rtl">
  <strong>ה־Outlook שלכם, בשליטה של סוכן AI ב־Windows וב־macOS —<br>שרת MCP עם <!--tools-->69<!--/tools--> כלים לדואר, ליומן, לאנשים, למשימות ולהגדרות.</strong>
</p>

<p align="center" dir="rtl">
  🧩 אחד משלושה פרויקטים אחים לאפליקציות של Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **לא מוצר של Microsoft.** הפרויקט ms-outlook-mcp הוא פרויקט עצמאי בקוד פתוח. הוא לא נוצר, לא מאושר, לא ממומן ולא נתמך על ידי Microsoft, ואין לו שום קשר ל־Microsoft. ‏Microsoft,‏ Outlook,‏ Microsoft 365 ו־Exchange הם סימנים מסחריים של קבוצת החברות של Microsoft, והם מופיעים כאן רק כדי לציין את התוכנה שהפרויקט עובד איתה.

<div dir="rtl">

שרת MCP (Model Context Protocol) שנותן לסוכני AI את תוכנת Outlook שפתוחה במחשב שלכם: Outlook הקלאסי ב־Windows דרך מודל האובייקטים של COM, ו־Outlook מדור קודם (legacy) ב־macOS דרך AppleScript. הוא אף פעם לא מדבר בעצמו עם Exchange, עם Microsoft 365 או עם שרת דואר כלשהו, לא צריך רישום אפליקציה, מפתח API או הסכמה של מנהל, ומגיע בדיוק למה שה־Outlook המחובר שלכם מגיע אליו: תיבת הדואר שלכם, תיבות דואר משותפות, קובצי PST ופנקס הכתובות של הארגון.

> **מצב:** דואר, יומן, אנשים, משימות והגדרות של תיבת הדואר עובדים בשתי הפלטפורמות; כש־Outlook של אחת הפלטפורמות לא יכול לעשות משהו, הכלי אומר זאת.

## 🎬 הדגמה

‏Claude Code על Mac, שמפעיל את חלון Outlook שמשמאל (פי 2 מהמהירות הרגילה). בקשה אחת: לסכם את הדואר שלא נקרא ואת הדוח המצורף, לנסח את התשובות, להכניס את הפגישות ליומן, ואז להכין הזמנה לכל אורח שבגיליון אלקטרוני בעזרת מיזוג הדואר של Outlook. שום דבר לא נשלח: הכול נשאר בטיוטות וביומן.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ תכונות עיקריות

- **טיוטות כברירת מחדל** — השרת כותב טיוטות ולא שולח שום דבר, אלא אם הפעלתם אותו עם `OUTLOOK_MCP_ALLOW_SEND=1`. אתם קוראים ושולחים מתוך Outlook
- **קורא כמו בן אדם** — קריאה אף פעם לא מסמנת הודעה כנקראה. שרשור שלם חוזר מהישנה לחדשה מכל התיקיות, וכל הודעה רק עם הטקסט שהיא הוסיפה
- **קבצים מצורפים נקראים במקום** — קבצים מצורפים מסוג PDF,‏ Word,‏ Excel,‏ PowerPoint, דואר, HTML וטקסט נקראים בלי לשמור אותם; תמונות חוזרות כתמונות
- **כותב כמוכם** — החתימה שלכם מתחת לטקסט, הגופנים של Outlook עצמו, ופסקאות בעברית או בערבית מקבלות כיוון מימין לשמאל לבד. טיוטה משתנה כמה מילים בכל פעם, והמקור המצוטט נשמר
- **מיזוג דואר** — טיוטה אישית אחת לכל שורה ברשימה, בקובץ CSV או בחוברת Excel, עם תצוגה מקדימה לפני שנוצרת טיוטה כלשהי
- **יומן שיודע לתאם** — זמינות (free/busy) של אנשים ושל חדרים, ומועדי פגישה שמתאימים לכולם, בתוך שעות עבודה שאתם קובעים (גם שבוע של ראשון עד חמישי)
- **שינויים גורפים בבטחה** — העברה או מחיקה של הרבה הודעות מראה קודם מה ייצא, ומעל 10 צריך לאשר את המספר. הודעות, תיקיות ואירועים שלמים אף פעם לא נמחקים לצמיתות. החריג היחיד, ב־Windows: אירועים שכבר נמצאים בפריטים שנמחקו, כשמפעילים את השרת עם ‏`OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **עובד בלי אינטרנט** — לכל גרסה יש חבילה עם Python משלה, למחשבים בלי גישה לאינטרנט

## 📋 דרישות

- ‏Windows 10 או 11 עם **Outlook הקלאסי** ("Outlook (classic)"), או macOS עם **Outlook מדור קודם** (Outlook > Legacy Outlook). את אפליקציית Outlook החדשה אי אפשר להפעיל מסקריפט באף אחת מהפלטפורמות
- **ב־Mac, תיבת דואר של Microsoft 365 עובדת רק היכן ש־EWS פועל:** מאז אוקטובר 2026 ‏Microsoft מכבה את החיבור ש־Outlook מדור קודם ל־Mac משתמש בו (EWS). הוא עובד רק היכן שמנהל המערכת של הארגון השאיר אותו פועל, ונגמר לכולם באפריל 2027 ([לוח הזמנים של Microsoft](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). עם שרת Exchange של הארגון עצמו הוא עובד עד 9 באוקטובר 2029 ([הדף של Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). תיבת Outlook.com אישית עדיין התחברה בדצמבר 2026
- ‏Outlook פתוח ומחובר: השרת מתחבר אליו ואף פעם לא מפעיל אותו
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (או Python 3.10 ואילך)

ב־macOS הקריאה הראשונה מעלה את חלון ההרשאה לאוטומציה של המערכת: אשרו ליישום שהשרת רץ תחתיו לשלוט ב־Microsoft Outlook. ראו [הודעות האבטחה של Outlook](#️-הודעות-האבטחה-של-outlook).

## 🚀 התחלה

ההגדרה הרגילה — עובדת ב־Claude Desktop, ב־Cursor, ב־‎`.mcp.json`‎ וברוב לקוחות ה־MCP האחרים:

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

כדי לתת לשרת לשלוח דואר, הוסיפו ‎`"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}`‎ ליד `args`.

### Claude Code

**ברמת המשתמש** (זמין בכל הפרויקטים)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**ברמת הפרויקט** (נשמר ב־‎`.mcp.json`‎ ומשותף עם הצוות)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

או הוסיפו ידנית ל־‎`~/.cursor/mcp.json`‎ את ההגדרה הרגילה שלמעלה.

### Claude Desktop

ערכו את `claude_desktop_config.json` עם ההגדרה הרגילה שלמעלה. הוא נמצא ב־‎`%APPDATA%\Claude\`‎ ב־Windows וב־‎`~/Library/Application Support/Claude/`‎ ב־macOS.

### Codex

ערכו את ‎`~/.codex/config.toml`‎:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### התקנה ככלי

```bash
uv tool install ms-outlook-mcp
```

אחר כך הפנו את הלקוח לפקודה `ms-outlook-mcp`. ‏`ms-outlook-mcp --check` מדפיס איזה Outlook הוא מצא, את החשבונות ואת המאגרים (stores) שלו, או למה הוא לא מצליח להגיע ל־Outlook.

### חבילות לא מקוונות

למחשבים בלי גישה לאינטרנט, לכל [גרסה](https://github.com/AlonSoko/ms-outlook-mcp/releases) יש חבילה עם Python נייד וכל מה שצריך כבר מותקן, ל־Windows x64, ל־Windows על ARM ול־macOS על Apple silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. חלצו אותה, הריצו את `check.cmd` (Windows) או את `check.command` (Mac), והפנו את הלקוח ל־`run-ms-outlook-mcp.cmd` או ל־`run-ms-outlook-mcp.sh`. השלבים מפורטים בקובץ README.txt שלה.

### מקוד המקור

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

## 🛠️ כלים

| תחום | כלים |
|---|---|
| חשבונות ותיקיות | `get_status`, ‏`list_folders`, ‏`create_folder`, ‏`rename_folder`, ‏`delete_folder` |
| קריאת דואר | `list_messages`, ‏`search_messages`, ‏`get_message`, ‏`get_conversation`, ‏`get_selection`, ‏`open_item` |
| קבצים מצורפים וקבצים | `read_attachment`, ‏`save_attachment`, ‏`save_message` |
| כתיבת דואר | `create_draft`, ‏`reply`, ‏`forward`, ‏`update_draft`, ‏`send_draft`, ‏`discard_draft`, ‏`create_drafts` (מיזוג דואר) |
| ארגון | `mark_read`, ‏`flag_messages`, ‏`set_categories`, ‏`move_messages`, ‏`delete_messages`, קטגוריות |
| יומן | `list_events`, ‏`get_event`, ‏`create_event`, ‏`update_event`, ‏`delete_event`, ‏`send_meeting`, ‏`cancel_meeting`, ‏`respond_to_meeting` |
| תיאום פגישות | `get_free_busy`, ‏`find_time`, ‏`list_rooms` |
| אנשים | `find_people`, ‏`get_person`, אנשי קשר (רשימה, קריאה, יצירה, עדכון, מחיקה) |
| משימות | `list_tasks`, ‏`get_task`, ‏`create_task`, ‏`update_task`, ‏`delete_task` |
| הגדרות | מענה אוטומטי (מחוץ למשרד), כללים, חתימות |

השם של כל כלי מתחיל ב־‎`outlook_`‎. הרשימה המלאה, עם מה שכל כלי עושה והמגבלות שלו בכל פלטפורמה, נמצאת ב[כל הכלים](#-כל-הכלים) שלמטה.

## 💡 דוגמאות לבקשות

פשוט תארו במילים מה אתם רוצים.

**מיון הדואר**

> *"עבור על הדואר שלא נקרא: סכם כל הודעה, קרא את הדוח המצורף, ונסח תשובות איפה שצריך."*

**שרשור**

> *"מצא את השרשור על המעבר למשרד החדש ואמור לי מה הוחלט ומה עדיין פתוח."*

**תיאום פגישות**

> *"מצא שעה בשבוע הבא שבה אנה, צ'ן ואני פנויים, עם חדר לארבעה, ושים אותה ביומן שלי."*

**מיזוג דואר**

> *"הכן טיוטת הזמנה לסדנה שלנו לכל אורח שב־guests.xlsx, בשעת המפגש שלו. הראה לי את שלוש הראשונות לפני שאתה יוצר אותן."*

**סדר**

> *"העבר לארכיון כל ניוזלטר בתיבת הדואר הנכנס שישן יותר מחודש. הראה לי קודם את הרשימה."*

**היעדרות**

> *"הפעל את המענה האוטומטי שלי מראשון עד חמישי בשבוע הבא, וכתוב שצ'ן מחליף אותי."*

## 🔍 התכונות בפירוט

### 📬 חשבונות ומאגרים

`outlook_get_status` מציג את שמות החשבונות והמאגרים: תיבות דואר, תיבות דואר משותפות וקבצים מקומיים. מאגר הוא החלק הראשון של כל נתיב תיקייה, כמו `Team Support/Inbox`; נתיב בלי מאגר פונה למאגר ברירת המחדל, כך ש־`Inbox` עובד. `Sent Items`, ‏`Drafts`, ‏`Deleted Items` ו־`Junk Email` מגיעים לתיקיות האלה בתיבת דואר בכל שפה. ב־Mac ציינו את החשבון: ברירת המחדל עשויה להיות תיבת דואר אחרת ממה שאתם מצפים.

### ✍️ טיוטות שמשתנות במקום

`outlook_create_draft`, ‏`outlook_reply` ו־`outlook_forward` מקבלים טקסט רגיל (שורות ריקות בין פסקאות) או HTML. `signature` מוסיף את החתימה שלכם מתחת לטקסט ("default", או שם מ־`outlook_list_signatures`). כשאתם מבקשים שינויים, ‏`outlook_update_draft` משנה את אותה טיוטה: `edits` לכמה מילים (העיצוב נשאר), ו־`body` כדי לכתוב את הטקסט שלכם מחדש. בשני המקרים המקור המצוטט והחתימה נשארים. ב־Windows טיוטות יכולות לכלול גם מסירה מושהית, אישורי קריאה ומסירה, ורמת רגישות. `from_mailbox` כותב בשם תיבת דואר משותפת, או בשם מי שנתן לכם הרשאה; ב־Windows, בטיוטה של תשובה להודעה שנמצאת בתיבה משותפת, השולח הוא התיבה הזאת, אלא אם ביקשתם אחרת.

### 🧵 שיחות

`outlook_get_conversation` מאחד שרשור שלם מכל התיקיות, גם מתיבת הדואר הנכנס וגם מהפריטים שנשלחו, מהישנה לחדשה, ומקצר כל הודעה לטקסט שהיא הוסיפה. זה מה שסוכן צריך כדי לסכם שרשור או לענות עליו בלי לקרוא שוב כל ציטוט.

### 📎 קבצים מצורפים

`outlook_read_attachment` קורא קובץ מצורף במקום שבו הוא נמצא: את הטקסט של קובץ PDF,‏ Word,‏ Excel,‏ PowerPoint, דואר (‎.eml; ‎.msg ופריטי Outlook מצורפים ב־Windows), HTML,‏ RTF או טקסט, בחלקים כשהוא ארוך. תמונה (PNG,‏ JPEG,‏ GIF,‏ WebP עד 3.7 MB) חוזרת כתמונה שהמודל יכול לראות. בקובצי PDF סרוקים אין טקסט לקרוא, וקבצים ישנים מסוג ‎.doc/.xls/.ppt נדחים.

### 📨 מיזוג דואר

`outlook_create_drafts` יוצר טיוטה אחת לכל שורה ברשימה (שורות, קובץ CSV או חוברת Excel), עם מצייני מיקום ‎`{{column}}`‎ בנושא ובטקסט, וקבצים מצורפים לכל שורה. כל השורות נבדקות לפני שנוצרת טיוטה כלשהי, ו־`preview` מראה את שלוש הראשונות בלי ליצור אותן.

### 🗓️ יומן ותיאום פגישות

אירועים בטווח זמן (כל מופע בנפרד), היומן של תיבת דואר משותפת או של עמית, והתשובות של המשתתפים. `outlook_find_time` מציע מועדים שבהם כולם פנויים, עם משתתפי חובה ומשתתפי רשות, בחירה בין כמה חדרים, שעות וימי עבודה, וזמן "טנטטיבי" שנספר כתפוס או כפנוי. אפשר לשנות או למחוק מופע אחד של סדרה בנפרד. ב־Windows פגישות נוצרות, נשלחות, מתעדכנות ומבוטלות.

### 🧹 שינויים גורפים, בבטחה

סימון כנקרא, סימון לטיפול (flag), שיוך לקטגוריות, העברה ומחיקה מקבלים עד 100 הודעות בקריאה ועונים על כל הודעה בנפרד. העברה ומחיקה מקבלות `dry_run` כדי לפרט מה כל מזהה בלי לשנות דבר, ויותר מ־10 בבת אחת דורשות `confirmed_count`, המספר שהמשתמש הסכים לו אחרי שראה את הרשימה. מחיקה מעבירה לפריטים שנמחקו (Deleted Items) ודוחה מה שכבר נמצא שם, כי זו הייתה מחיקה לצמיתות.

## ⚙️ הגדרות

משתני סביבה של השרת:

| משתנה | מה הוא עושה |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | מתיר לשרת לשלוח דואר, הזמנות לפגישות, עדכונים, ביטולים ותשובות. כבוי כברירת מחדל: אז השרת יוצר טיוטות ושומר פגישות, ואתם שולחים אותן מ־Outlook. |
| `OUTLOOK_TOOL_MODE=full` | מציג כל כלי בפני עצמו במקום שלושת כלי הקטלוג. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | כמה הודעות העברה או מחיקה אחת יכולה לקבל לפני שהיא צריכה `confirmed_count`. ‏0 שואל בכל פעם. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: מאפשר ל־‏`outlook_delete_event` עם ‏`permanent` להסיר אירוע מפריטים שנמחקו. כבוי כברירת מחדל: שום דבר לא נמחק לצמיתות. |

### רשימת הכלים: מצב קטלוג

לקוח שולח עם כל בקשה את התיאור של כל כלי שהוא מציג. כברירת מחדל השרת מציג שלושה כלים, והמודל מגיע אל השאר דרכם:

| כלי | מה הוא עושה |
|---|---|
| `outlook_describe` | בלי שמות: רשימת הכלים שעובדים בפלטפורמה שלכם, שורה לכל אחד. עם שמות: התיאור המלא והארגומנטים שלהם. |
| `outlook_run` | מריץ כלי אחד: ‎`{"tool": "outlook_list_messages", "params": {...}}`‎. |
| `outlook_run_steps` | מריץ כמה כלים לפי הסדר, בקריאה אחת. |

הכלים עצמם זהים. מה שמצב קטלוג מוותר עליו הוא שליטה ברמת הכלי בלקוח: אישור או חסימה של כלי לפי שמו חלים על שלושת הכלים שלמעלה ולא על כל כלי. לקוח שנשען על זה מגדיר `OUTLOOK_TOOL_MODE=full`.

### 🔒 אבטחה

השרת רץ על המחשב שלכם עם ההרשאות שלכם ומדבר עם לקוח מקומי אחד דרך stdio; הוא לא פותח אף פורט ולא שולח אף בקשת רשת משלו. הכול עובר דרך ה־Outlook שפתוח אצלכם.

‏AI שמשתמש בכלים האלה יכול לקרוא את הדואר, היומן ואנשי הקשר שלכם, ולכתוב טיוטות בשמכם. טקסט בתוך הודעה, בקובץ מצורף או בדף אינטרנט יכול לנסות לכוון את ה־AI, לכן בדקו מה הוא עושה עם דואר מאנשים שאתם לא מכירים, השאירו את השליחה כבויה אם אין לכם צורך בה, ואשרו את הקריאות שלו לכלים כשזה חשוב.

## 🛡️ הודעות האבטחה של Outlook

‏Outlook מגן על הגישה של סקריפטים מפני תוכנות שהוא לא סומך עליהן. הודעה שהוא מציג חוסמת את הקריאה עד שמישהו עונה עליה, כך שקריאה שנתקלת בהודעה כזו מחכה, ואחרי 60 שניות נכשלת עם "Outlook did not answer". ענו להודעה ב־Outlook ונסו שוב. שינוי שחיכה (אירוע חדש, הודעה לשליחה) עדיין יכול להתבצע אחרי שתענו, ולכן השרת לא פשוט מריץ אותו שוב: קריאה חוזרת זמן קצר אחר כך מחזירה את התוצאה של הראשונה.

‏**Windows (Outlook הקלאסי).** ‏Outlook שואל "A program is trying to access e-mail address information stored in Outlook" (או "...to send e-mail on your behalf") כשתוכנה קוראת כתובות או את פנקס הכתובות, או שולחת דואר. הוא עושה זאת רק כשהוא לא מחשיב את המחשב כמוגן: ראו File > Options > Trust Center > Trust Center Settings > Programmatic Access.

- **מצב האנטי־וירוס "Valid"** (המקרה הרגיל עם Microsoft Defender עדכני או עם אנטי־וירוס מנוהל): אין הודעות.
- **אחרת** אפשר לענות "Allow access for" לעד 10 דקות בכל פעם.
- **כדי להפסיק את ההודעות, הריצו את הסקריפט:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), כש־[`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) נמצא באותה תיקייה (שניהם בחבילת ה־Windows הלא־מקוונת). הוא אומר מה יוגדר, שואל, ואז Windows מבקש מנהל מערכת. אחר כך צאו מ־Outlook ופתחו אותו מחדש. לפני שתוכנה שולחת דואר, Outlook עדיין שואל; ‎`-Send`‎ מאשר גם את זה. ‎`-Status`‎ מציג מה מוגדר, ו־‎`-Undo`‎ מבטל.
- **או ידנית, דרך Group Policy** ‏(`gpedit.msc`): תחת User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings, קבעו את "Outlook Security Mode" ל־"Use Outlook Security Group Policy", ובתיקייה Programmatic Security קבעו את "Configure Outlook object model prompt when reading address information", את "...when accessing an address book" ואת "...when executing Save As" ל־"Automatically Approve". ההגדרות פועלות רק כמדיניות משתמש, ורק כשמצב האבטחה מוגדר. אפשר גם לקבוע את Programmatic Access ל־"Never warn me about suspicious activity" (ניתן לעריכה רק כש־Outlook רץ כמנהל), וזה מפסיק גם את ההודעה בשליחה.
- **לפני שעושים זאת:** כל תוכנה שתריצו תוכל לקרוא את הדואר ואת פנקס הכתובות שלכם דרך Outlook בלי לשאול, וכשמצב האבטחה מוגדר, Outlook לוקח מהמדיניות גם את שאר הגדרות האבטחה שלו, כמו אילו קבצים מצורפים נחסמים. במחשב עבודה זו החלטה של ה־IT: שאלו אותם קודם.

‏**macOS (Outlook מדור קודם).**

- בפעם הראשונה שהשרת רץ, macOS שואלת אם היישום שהוא רץ תחתיו (הטרמינל או לקוח ה־MCP) רשאי לשלוט ב־"Microsoft Outlook". אשרו; אפשר לשנות זאת אחר כך ב־System Settings > Privacy & Security > Automation.
- השליחה הראשונה מסקריפט גורמת ל־Outlook לשאול "A script is attempting to send a message...". ענו עליה פעם אחת כש־"Don't show this again" מסומן.

## 🍎 Windows ו־macOS

הכלים, הארגומנטים שלהם והתשובות שלהם זהים בשתי הפלטפורמות. ‏Outlook מדור קודם ל־Mac נותן לסקריפטים פחות מ־Outlook הקלאסי ב־Windows, ולכן הדברים הבאים זמינים רק ב־Windows. ב־Mac כלי שמיועד רק ל־Windows לא מופיע ברשימה, וארגומנט כזה נדחה עם הסבר:

- יצירה, שינוי או ביטול של פגישות עם משתתפים (ה־Mac עונה להזמנות, מנהל את פריטי היומן שלו וקורא זמינות)
- שינוי של אופן החזרה של אירוע או של מועד הסיום של סדרה (ה־Mac יוצר סדרות, ומשנה או מוחק את כל הסדרה או מופע אחד; במופע אחד הוא לא שומר קטגוריות, קבצים מצורפים וסימון כפרטי; בפגישה שהוזמנתם אליה הוא משנה רק את כל הסדרה)
- אירועים שנמחקו: הצגה שלהם, החזרה של אירוע ליומן או הסרה שלו לצמיתות
- היומן של אדם אחר לפי שם או כתובת (`owner`), והמצב `working_elsewhere`
- כללים, רשימת החדרים, הנמענים האחרונים של Outlook, והתפקיד, הטלפונים, המנהל והכפופים של אדם
- מסירה מושהית, אישורים ורמת רגישות בטיוטות, והערך "default" של `signature` (ב־Mac מציינים את החתימה בשמה)
- שמירה של הודעה כ־‎.msg (ה־Mac שומר ‎.eml), וקריאה של קובץ ‎.msg מצורף
- אחוז ההשלמה של משימה (`percent_complete`; ה־Mac מבחין רק בין בוצעה ללא בוצעה)
- זיהוי של אירוע או משימה שפתוחים בחלון נפרד (ה־Mac נותן את כותרת החלון) ושל תשובה שנכתבת כרגע בחלונית הקריאה, ופתיחה של מופע אחד בסדרה (ה־Mac פותח את הסדרה כולה)

מענה אוטומטי עובד ב־Mac; ‏Outlook הקלאסי ב־Windows לא נותן לסקריפטים שום דרך שעובדת להגיע אליו, ולכן הכלים שלו לא מופיעים שם ברשימה. ב־Mac הקטגוריות והחתימות שייכות לאפליקציה, לא לחשבון מסוים. את שבוע העבודה שהוגדר ב־Outlook אפשר לקרוא שם רק אם לאפליקציה שתחתיה השרת רץ יש גישה מלאה לדיסק; בלעדיה `outlook_find_time` מניח ימים שני עד שישי, 9:00 עד 17:00, ואומר זאת.

## 📚 כל הכלים

<details>
<summary>כל <!--tools-->69<!--/tools--> הכלים, עם המגבלות שלהם בכל פלטפורמה</summary>

- `outlook_get_status`: איזה Outlook, החשבונות והמאגרים שלו, התאריך של היום ושבוע העבודה שהוגדר ב־Outlook
- `outlook_get_selection`: מה שהמשתמש בחר או פתח ב־Outlook ("המייל הזה")
- `outlook_open_item`: פותח הודעה, טיוטה, אירוע, איש קשר או משימה בחלון נפרד ב־Outlook
- `outlook_list_folders`: נתיבי התיקיות והסוגים שלהן, וספירות לפי בקשה; ב־Windows הרשימה נשמרת לשתי דקות (`refresh` עובר עליהן שוב), כי מעבר על תיבת דואר משותפת לוקח שניות
- `outlook_list_messages`: ההודעות בתיקייה, מהחדשה לישנה, בעמודים, ולכל אחת כתובת השולח, הנמענים הראשונים, תחילת הטקסט, הדגל, והאם השבתם או העברתם אותה
- `outlook_get_message`: הודעה אחת במלואה (כתובות, גוף, קבצים מצורפים, פרטי פגישה); קריאה לא מסמנת אותה כנקראה
- `outlook_get_conversation`: כל השרשור של הודעה מכל התיקיות, מהישנה לחדשה, וכל הודעה רק עם הטקסט שהיא הוסיפה
- `outlook_search_messages`: לפי טקסט, נושא, שולח, נמען, תאריכים, לא נקראו, קבצים מצורפים, קטגוריה, דגל, חשיבות; בעמודים; בתיקייה, בתיקיות המשנה שלה או במאגר שלם
- `outlook_list_unanswered`: שרשורים שממתינים לתשובה, מאחרים או מכם, וכמה ימים; תשובה נחשבת מכל תיקייה, מענה אוטומטי על היעדרות לא; ניוזלטרים והודעות שאתם רק מכותבים בהן לא נכללים
- `outlook_save_attachment`: קובץ מצורף אחד לתיקייה במחשב הזה
- `outlook_save_message`: הודעה שלמה לקובץ: ‎.msg (Windows), ‎.eml (Mac), או HTML, טקסט או PDF עם שורות ה־From/To/Subject שלה
- `outlook_read_attachment`: קובץ מצורף אחד שנקרא במקום, בלי לשמור דבר
- `outlook_create_drafts`: מיזוג דואר, טיוטה אחת לכל שורה ברשימה, בקובץ CSV או בחוברת Excel
- `outlook_create_draft`, ‏`outlook_reply`, ‏`outlook_forward`: טיוטות בלבד (ב־Windows גם: מסירה מושהית `send_at`, אישורי קריאה ומסירה, רמת רגישות). אישור קריאה רק מתבקש: אם הוא יחזור, תלוי ב־Outlook של הקורא. התשובה מציגה את הכתובת של כל הנמענים בטיוטה וממי היא
- `outlook_update_draft`: משנה טיוטה שלא נשלחה: נושא, נמענים (כל הרשימה, או אדם אחד להוסיף או להסיר), חשיבות, קבצים מצורפים, והגוף, כמה מילים בכל פעם או כולו
- `outlook_send_draft`: שולח טיוטה, רק עם `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: מוחק טיוטה שלא נשלחה (לפריטים שנמחקו)
- `outlook_list_events`, ‏`outlook_get_event`: האירועים ביומן בטווח זמן, ואירוע אחד במלואו, עם התשובות של המשתתפים וקישור ההצטרפות לפגישה מקוונת (Teams, ‏Zoom, ‏Google Meet, ‏Webex, ‏GoTo)
- `outlook_list_calendars`, ‏`outlook_search_events`: כל לוחות השנה בתיבות הדואר הפתוחות, ואירועים שנמצאו לפי מילים, נושא, מיקום או קטגוריה בכולם, כל אחד עם לוח השנה שלו
- `outlook_create_event`, ‏`outlook_update_event`, ‏`outlook_delete_event`: פריטי יומן, חד־פעמיים או חוזרים, וב־Windows פגישות עם משתתפים וחדרים; פגישה נשמרת, לא נשלחת. לכל מופע יש מזהה משלו (‎`<series_id>@<time>`‎). ב־Windows, הפרמטר ‎`recurrence`‎ בעדכון משנה מתי סדרה נגמרת או באילו ימים היא חלה ("להאריך עד יוני", "כל שבועיים", "יום חמישי האחרון בחודש"), או הופך אירוע בודד לחוזר; מועדים שהוזזו, שונו או נמחקו נשארים כך, או שנשאלת שאלה קודם. בפגישה שהוזמנתם אליה משתנים רק הקטגוריות, התזכורת, מצב הזמינות וסימון הפרטיות של העותק שלכם, ואף אחד לא מקבל הודעה. ב־Windows כל משתתף מציין מה עומד מאחוריו: אדם, חדר או קבוצה מפנקס הכתובות (קבוצה עם מספר החברים בה), או כתובת חיצונית; ‎`address_book_only`‎ דוחה משתתפים שאינם בפנקס הכתובות. גם לאירועים אפשר לצרף קבצים: ‎`attachments`‎ ביצירה, ‎`add_attachments`‎ ו־‎`remove_attachments`‎ בשינוי, ו־‎`event`‎ ב־‎`outlook_read_attachment`‎ וב־‎`outlook_save_attachment`‎. פגישה שהוזמנת אליה יורדת מלוח השנה בעזרת ‎`outlook_delete_event`‎ עם ‎`send_response`‎: ‏false מסיר אותה בלי לשלוח למארגן דבר (Exchange עדיין עשוי להראות לו שדחית), ‏true דוחה אותה ומודיע לו.
- `outlook_list_deleted_events`, ‏`outlook_restore_event` (Windows): האירועים בפריטים שנמחקו, כל אחד עם התיקייה שבה הוא נמצא, והחזרה של אחד מהם ליומן. עם ‏`OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`, ‏`outlook_delete_event` עם ‏`permanent` מסיר אירוע מפריטים שנמחקו, ורק אירוע שכבר נמצא שם
- `outlook_send_meeting`, ‏`outlook_cancel_meeting` (Windows): שליחת ההזמנות או עדכון, או ביטול; דורשים `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: אישור, טנטטיבי או דחייה; עדכון המארגן דורש `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: מתי אנשים וחדרים תפוסים, ומתי כולם פנויים
- `outlook_find_time`: מועדי פגישה שמתאימים לכולם, בתוך שבוע העבודה שהוגדר ב־Outlook אלא אם ציינתם אחר
- `outlook_list_rooms` (Windows): רשימת החדרים בפנקס הכתובות, עם מספר המקומות והמיקום של כל חדר; ‏`seats` נותן רק חדרים למספר כזה של אנשים, ובנפרד את החדרים שגודלם לא ידוע
- `outlook_find_people`, ‏`outlook_get_person`: הנמענים האחרונים של Outlook (Windows), פנקס הכתובות של הארגון ואנשי הקשר שלכם, לפי כל חלק של שם או כתובת (‎`match`‎ לפנקסים גדולים); כל תוצאה מציינת היכן נמצאה; הפרטים של אדם (Windows), חברי קבוצה (בשתיהן)
- `outlook_resolve_recipient`: מה שהמשתמש הקליד, ככתובת אחת, כמו בשדה "אל": קודם הנמענים האחרונים, אחר כך אנשי הקשר ואז פנקס הכתובות, עם ציון המקור שענה
- `outlook_list_contacts`, ‏`outlook_get_contact`, ‏`outlook_create_contact`, ‏`outlook_update_contact`, ‏`outlook_delete_contact`: אנשי הקשר שלכם
- `outlook_mark_read`, ‏`outlook_flag_messages`, ‏`outlook_set_categories`, ‏`outlook_move_messages`, ‏`outlook_delete_messages`: עד 100 הודעות בקריאה, עם תשובה לכל הודעה. בהעברה ובמחיקה נאמר גם מאיזו תיקייה הגיעה כל הודעה, כדי שאפשר יהיה להחזיר אותה
- `outlook_list_categories`, ‏`outlook_create_category`, ‏`outlook_update_category`, ‏`outlook_delete_category`: ב־Mac שינוי שם או מחיקה מגיעים גם להודעות; ב־Windows ההודעות שומרות את השם הישן
- `outlook_create_folder`, ‏`outlook_rename_folder`, ‏`outlook_delete_folder`: תיקיות דואר שיצרתם; התיקיות של Outlook עצמו נדחות
- `outlook_get_auto_reply`, ‏`outlook_set_auto_reply` (Mac): מענה אוטומטי פועל או כבוי, תזמון, תשובות בתוך הארגון ומחוצה לו
- `outlook_list_rules`, ‏`outlook_create_rule`, ‏`outlook_update_rule`, ‏`outlook_enable_rule`, ‏`outlook_delete_rule` (Windows): כללים לדואר נכנס
- `outlook_list_signatures`, ‏`outlook_get_signature`, ‏`outlook_create_signature`
- `outlook_list_tasks`, ‏`outlook_get_task`, ‏`outlook_create_task`, ‏`outlook_update_task` (גם מסמן כבוצעה), ‏`outlook_delete_task`

</details>

## 🧩 פרויקטים אחים

‏Outlook MCP הוא אחד משלושה פרויקטים אחים שנותנים לסוכני AI את אפליקציות Office הפתוחות במחשב שלכם. כולם בנויים באותה דרך: כל אחד מפעיל את האפליקציה האמיתית שפתוחה אצלכם (דרך COM ב־Windows ודרך Apple Events ב־macOS), עובד בשתי הפלטפורמות ומציג את הכלים שלו במצב קטלוג. השתמשו בהם יחד בשביל כל חבילת Office:

| פרויקט | אפליקציה | התקנה | מתחזק |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (הפרויקט הזה) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

לדוגמה, סוכן אחד יכול לקרוא את הנתונים מדוח ב־Word, להפוך אותם לשקפים ב־PowerPoint ולהשאיר ב־Outlook טיוטה עם המצגת מצורפת.

## 🤝 תרומה

דיווחי באגים (issues) ובקשות משיכה יתקבלו בברכה. הבדיקות רצות בלי Outlook:

```bash
uv sync
uv run pytest
```

‏`uv run ms-outlook-mcp --check` מראה מה השרת רואה ב־Outlook שלכם. מה שנמדד על Outlook אמיתי, פלטפורמה אחר פלטפורמה, נמצא ב־[docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

כל בקשת משיכה מריצה את הבדיקות ב־Windows (עם mcp 2.x ו־1.x) וב־macOS, ומקבלת סקירת קוד של AI. בקשת משיכה שמשנה את האריזה גם בונה את החבילות הלא מקוונות ומפעילה כל אחת בפלטפורמה שלה.

כדי לשחרר גרסה, קבעו את הגרסה ב־`pyproject.toml` וב־`src/ms_outlook_mcp/__init__.py`, מזגו, ודחפו תג: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. ההודעה של התג הופכת להערות הגרסה. הבדיקות רצות שוב, ואז החבילה עולה ל־PyPI וגרסה ב־GitHub מקבלת את שלוש החבילות הלא מקוונות. ‏‎`uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>`‎ בונה חבילה מקומית.

## 📄 רישיון

‏MIT: ראו [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 תודות

המבנה והמוסכמות (מצב קטלוג, החבילה הלא מקוונת, הערות המדידה) הולכים בעקבות [ppt-mcp](https://github.com/ykuwai/ppt-mcp) ו־[ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) של [@ykuwai](https://github.com/ykuwai).

</div>
