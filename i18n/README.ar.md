<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <strong>العربية (ar)</strong>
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
  <strong>Outlook الخاص بكم، يقوده وكيل ذكاء اصطناعي على Windows وmacOS —<br>خادم MCP فيه <!--tools-->69<!--/tools--> أداة للبريد والتقويم والأشخاص والمهام والإعدادات.</strong>
</p>

<p align="center" dir="rtl">
  🧩 واحد من ثلاثة مشاريع شقيقة لتطبيقات Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **ليس منتجًا من Microsoft.** مشروع ms-outlook-mcp مشروع مستقل مفتوح المصدر. لم تصنعه Microsoft ولا تعتمده ولا ترعاه ولا تدعمه، ولا تربطه بها أي صلة على الإطلاق. ‏Microsoft،‏ Outlook،‏ Microsoft 365 وExchange علامات تجارية لمجموعة شركات Microsoft، وهي تظهر هنا فقط لتسمية البرامج التي يعمل معها هذا المشروع.

<div dir="rtl">

خادم MCP (Model Context Protocol) يمنح وكلاء الذكاء الاصطناعي برنامج Outlook المفتوح على حاسوبكم: Outlook الكلاسيكي على Windows عبر نموذج كائنات COM، وOutlook القديم (legacy) على macOS عبر AppleScript. لا يتصل بنفسه أبدًا بـExchange أو Microsoft 365 أو بأي خادم بريد، ولا يحتاج إلى تسجيل تطبيق أو مفتاح API أو موافقة مسؤول، ويصل تمامًا إلى ما يصل إليه Outlook المسجَّل الدخول فيه: صندوق بريدكم، وصناديق البريد المشتركة، وملفات PST، ودفتر عناوين المؤسسة.

> **الحالة:** البريد والتقويم والأشخاص والمهام وإعدادات صندوق البريد تعمل على المنصتين؛ وحين لا يستطيع Outlook على إحدى المنصتين فعل شيء ما، تقول الأداة ذلك.

## 🎬 عرض توضيحي

‏Claude Code على Mac، يقود نافذة Outlook على اليسار (بضعف السرعة). طلب واحد: لخِّص البريد غير المقروء والتقرير المرفق، واكتب مسودات الردود، وضع الاجتماعات في التقويم، ثم جهِّز دعوة لكل ضيف في جدول بيانات باستخدام دمج المراسلات في Outlook. لا يُرسَل شيء: ينتهي كل شيء في المسودات وفي التقويم.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ الميزات الرئيسية

- **مسودات افتراضيًا** — يكتب الخادم مسودات ولا يرسل شيئًا ما لم تشغّلوه مع `OUTLOOK_MCP_ALLOW_SEND=1`. أنتم تقرؤون وترسلون من Outlook
- **يقرأ كما يقرأ الإنسان** — القراءة لا تعلّم الرسالة أبدًا كمقروءة. تعود السلسلة كاملة من الأقدم إلى الأحدث من كل المجلدات، وكل رسالة بالنص الذي أضافته فقط
- **المرفقات تُقرأ في مكانها** — مرفقات PDF،‏ Word،‏ Excel،‏ PowerPoint والبريد وHTML والنصوص تُقرأ دون حفظها؛ والصور تعود صورًا
- **يكتب كما تكتبون** — توقيعكم أسفل النص، وخطوط Outlook نفسه، والفقرات العبرية أو العربية تُضبط من اليمين إلى اليسار تلقائيًا. تتغير المسودة ببضع كلمات في كل مرة مع الحفاظ على النص الأصلي المقتبس
- **دمج المراسلات** — مسودة شخصية واحدة لكل صف في قائمة أو ملف CSV أو مصنف Excel، مع معاينة قبل إنشاء أي مسودة
- **تقويم يجدول بنفسه** — أوقات التوفر (متاح/مشغول) للأشخاص والقاعات، ومواعيد اجتماعات تناسب الجميع ضمن ساعات عمل تحددونها (وأسبوع عمل من الأحد إلى الخميس أيضًا)
- **تغييرات جماعية آمنة** — نقل الكثير من الرسائل أو حذفها يعرض أولًا ما سيُنقل أو يُحذف، ويتطلب تأكيد العدد إذا تجاوز 10. لا تُحذف الرسائل والمجلدات والأحداث الكاملة نهائيًا أبدًا. الاستثناء الوحيد، على Windows: الأحداث الموجودة أصلًا في العناصر المحذوفة، إذا شغّلت الخادم مع ‏`OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **يعمل دون اتصال** — لكل إصدار حزمة فيها Python خاصة بها للأجهزة التي لا تتصل بالإنترنت

## 📋 المتطلبات

- ‏Windows 10 أو 11 مع **Outlook الكلاسيكي** ("Outlook (classic)")، أو macOS مع **Outlook القديم** (Outlook > Legacy Outlook). لا يمكن التحكم بتطبيق Outlook الجديد عبر السكربتات على أي من المنصتين
- **على Mac، لا يعمل صندوق بريد Microsoft 365 إلا حيث يكون EWS مفعّلًا:** منذ أكتوبر 2026 توقف Microsoft تدريجيًا الاتصال الذي يستخدمه Outlook القديم لنظام Mac ‏(EWS). ولا يعمل إلا حيث أبقاه مسؤول المؤسسة مفعّلًا، وينتهي للجميع في أبريل 2027 ([الجدول الزمني من Microsoft](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). ومع خادم Exchange الخاص بالمؤسسة يعمل حتى 9 أكتوبر 2029 ([صفحة Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). كان صندوق بريد Outlook.com الشخصي لا يزال يتصل في ديسمبر 2026
- ‏Outlook مفتوح ومسجَّل الدخول فيه: يتصل به الخادم ولا يشغّله أبدًا
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (أو Python 3.10 أو أحدث)

على macOS، يُظهر الاستدعاء الأول نافذة إذن الأتمتة الخاصة بالنظام: اسمحوا للتطبيق الذي يعمل الخادم تحته بالتحكم في Microsoft Outlook. راجعوا [مطالبات الأمان في Outlook](#️-مطالبات-الأمان-في-outlook).

## 🚀 البدء

الإعداد القياسي — يعمل في Claude Desktop وCursor و‎`.mcp.json`‎ ومعظم عملاء MCP الأخرى:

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

للسماح للخادم بإرسال البريد، أضيفوا ‎`"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}`‎ بجانب `args`.

### Claude Code

**على مستوى المستخدم** (متاح في كل المشاريع)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**على مستوى المشروع** (يُحفظ في ‎`.mcp.json`‎ ويُشارَك مع فريقكم)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

أو أضيفوا الإعداد القياسي أعلاه يدويًا إلى ‎`~/.cursor/mcp.json`‎.

### Claude Desktop

عدّلوا `claude_desktop_config.json` بالإعداد القياسي أعلاه. يوجد في ‎`%APPDATA%\Claude\`‎ على Windows وفي ‎`~/Library/Application Support/Claude/`‎ على macOS.

### Codex

عدّلوا ‎`~/.codex/config.toml`‎:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### التثبيت كأداة

```bash
uv tool install ms-outlook-mcp
```

ثم وجّهوا العميل إلى الأمر `ms-outlook-mcp`. ‏`ms-outlook-mcp --check` يطبع نسخة Outlook التي وجدها، وحساباتها ومخازنها (stores)، أو سبب عجزه عن الوصول إلى Outlook.

### الحزم دون اتصال

للأجهزة التي لا تتصل بالإنترنت، في كل [إصدار](https://github.com/AlonSoko/ms-outlook-mcp/releases) حزمة فيها Python محمولة وكل ما يلزم مثبتًا مسبقًا، لـWindows x64 وWindows على ARM وmacOS على Apple silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. فكّوا ضغطها، وشغّلوا `check.cmd` (Windows) أو `check.command` (Mac)، ثم وجّهوا العميل إلى `run-ms-outlook-mcp.cmd` أو `run-ms-outlook-mcp.sh`. الخطوات مشروحة في ملف README.txt المرفق بها.

### من الشيفرة المصدرية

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

## 🛠️ الأدوات

| المجال | الأدوات |
|---|---|
| الحسابات والمجلدات | `get_status`، ‏`list_folders`، ‏`create_folder`، ‏`rename_folder`، ‏`delete_folder` |
| قراءة البريد | `list_messages`، ‏`search_messages`، ‏`get_message`، ‏`get_conversation`، ‏`get_selection`، ‏`open_item` |
| المرفقات والملفات | `read_attachment`، ‏`save_attachment`، ‏`save_message` |
| كتابة البريد | `create_draft`، ‏`reply`، ‏`forward`، ‏`update_draft`، ‏`send_draft`، ‏`discard_draft`، ‏`create_drafts` (دمج المراسلات) |
| التنظيم | `mark_read`، ‏`flag_messages`، ‏`set_categories`، ‏`move_messages`، ‏`delete_messages`، الفئات |
| التقويم | `list_events`، ‏`get_event`، ‏`create_event`، ‏`update_event`، ‏`delete_event`، ‏`send_meeting`، ‏`cancel_meeting`، ‏`respond_to_meeting` |
| الجدولة | `get_free_busy`، ‏`find_time`، ‏`list_rooms` |
| الأشخاص | `find_people`، ‏`get_person`، جهات الاتصال (عرض القائمة، القراءة، الإنشاء، التحديث، الحذف) |
| المهام | `list_tasks`، ‏`get_task`، ‏`create_task`، ‏`update_task`، ‏`delete_task` |
| الإعدادات | الرد التلقائي (خارج المكتب)، القواعد، التواقيع |

يبدأ اسم كل أداة بـ‎`outlook_`‎. القائمة الكاملة، مع ما تفعله كل أداة وحدودها على كل منصة، موجودة في [كل الأدوات](#-كل-الأدوات) أدناه.

## 💡 أمثلة على الطلبات

صِفوا ما تريدونه بلغة عادية، وهذا كل شيء.

**فرز البريد**

> *"راجع بريدي غير المقروء: لخِّص كل رسالة، واقرأ التقرير المرفق، واكتب مسودات ردود حيث يلزم الرد."*

**سلسلة رسائل**

> *"ابحث عن سلسلة الرسائل الخاصة بالانتقال إلى المكتب الجديد، وأخبرني بما تقرر وما لا يزال مفتوحًا."*

**الجدولة**

> *"ابحث عن ساعة في الأسبوع القادم نكون فيها أنا وآنا وتشين متفرغين، مع قاعة تتسع لأربعة، وضعها في تقويمي."*

**دمج المراسلات**

> *"جهِّز مسودة دعوة إلى ورشتنا لكل ضيف في guests.xlsx في موعد جلسته. اعرض عليّ أول ثلاث قبل أن تنشئها."*

**الترتيب**

> *"انقل كل نشرة إخبارية مضى عليها أكثر من شهر من البريد الوارد إلى الأرشيف. اعرض عليّ القائمة أولًا."*

**الغياب**

> *"فعِّل الرد التلقائي من الأحد إلى الخميس في الأسبوع القادم، واذكر أن تشين ينوب عني."*

## 🔍 الميزات بالتفصيل

### 📬 الحسابات والمخازن

`outlook_get_status` يذكر أسماء الحسابات والمخازن: صناديق البريد، وصناديق البريد المشتركة، والملفات المحلية. المخزن هو الجزء الأول من كل مسار مجلد، مثل `Team Support/Inbox`؛ والمسار الذي لا مخزن فيه يعني المخزن الافتراضي، لذا يعمل `Inbox` وحده. وتصل الأسماء `Sent Items` و`Drafts` و`Deleted Items` و`Junk Email` إلى هذه المجلدات في صندوق بريد بأي لغة. على Mac، حدّدوا الحساب: فقد يكون الحساب الافتراضي صندوق بريد غير الذي تتوقعونه.

### ✍️ مسودات تتغير في مكانها

`outlook_create_draft` و‏`outlook_reply` و‏`outlook_forward` تقبل نصًا عاديًا (أسطر فارغة بين الفقرات) أو HTML. يضع `signature` توقيعكم أسفل النص ("default"، أو اسمًا من `outlook_list_signatures`). وحين تطلبون تعديلات، يغيّر ‏`outlook_update_draft` المسودة نفسها: `edits` لبضع كلمات (يبقى التنسيق)، و`body` لإعادة كتابة نصكم. وفي الحالتين يبقى النص الأصلي المقتبس والتوقيع. على Windows، يمكن أن تحمل المسودات أيضًا تأخير التسليم، وإيصالات القراءة والتسليم، ومستوى الحساسية. ويكتب `from_mailbox` باسم صندوق بريد مشترك، أو باسم شخص منحكم الإذن؛ أما على Windows فمسودة الرد على رسالة في صندوق بريد مشترك فمرسلها هو ذلك الصندوق، ما لم تطلبوا غير ذلك.

### 🧵 المحادثات

`outlook_get_conversation` يجمع سلسلة الرسائل كاملة من كل المجلدات، من البريد الوارد والعناصر المرسلة على حد سواء، من الأقدم إلى الأحدث، ويختصر كل رسالة إلى النص الذي أضافته. هذا ما يحتاجه الوكيل لتلخيص سلسلة أو الرد عليها دون قراءة كل اقتباس من جديد.

### 📎 المرفقات

`outlook_read_attachment` يقرأ المرفق في مكانه: نص ملف PDF،‏ Word،‏ Excel،‏ PowerPoint، أو رسالة بريد (‎.eml؛ و‎.msg وعناصر Outlook المرفقة على Windows)، أو ملف HTML،‏ RTF أو نصي، على أجزاء حين يكون طويلًا. الصورة (PNG،‏ JPEG،‏ GIF،‏ WebP حتى 3.7 MB) تعود صورةً يستطيع النموذج رؤيتها. ملفات PDF الممسوحة ضوئيًا لا نص فيها للقراءة، وملفات ‎.doc/.xls/.ppt القديمة تُرفض.

### 📨 دمج المراسلات

`outlook_create_drafts` ينشئ مسودة واحدة لكل صف في قائمة (صفوف، أو ملف CSV، أو مصنف Excel)، مع عناصر نائبة ‎`{{column}}`‎ في الموضوع والنص، ومرفقات خاصة بكل صف. يُفحص كل صف قبل إنشاء أي مسودة، ويعرض `preview` أول ثلاث مسودات دون إنشائها.

### 🗓️ التقويم وجدولة الاجتماعات

الأحداث في نطاق زمني (كل تكرار على حدة)، وتقويم صندوق بريد مشترك أو تقويم زميل، وردود الحضور. يقترح `outlook_find_time` مواعيد يكون فيها الجميع متفرغين، مع حضور إلزاميين واختياريين، واختيار بين عدة قاعات، وساعات وأيام عمل، واحتساب الوقت المبدئي (tentative) مشغولًا أو متاحًا. ويمكن تغيير تكرار واحد من سلسلة أو حذفه على حدة. على Windows، تُنشأ الاجتماعات وتُرسل وتُحدَّث وتُلغى.

### 🧹 تغييرات جماعية بأمان

تعليم الرسائل كمقروءة، ووضع علامة المتابعة عليها، وتصنيفها، ونقلها، وحذفها: كلها تقبل حتى 100 رسالة في الاستدعاء الواحد وتجيب عن كل رسالة على حدة. يقبل النقل والحذف `dry_run` لعرض ما يقابله كل معرّف دون تغيير شيء، وأكثر من 10 رسائل دفعة واحدة تتطلب `confirmed_count`، أي العدد الذي وافق عليه المستخدم بعد رؤية القائمة. الحذف ينقل الرسائل إلى العناصر المحذوفة (Deleted Items) ويرفض ما هو موجود فيها أصلًا، لأن ذلك سيكون حذفًا نهائيًا.

## ⚙️ الإعدادات

متغيرات البيئة الخاصة بالخادم:

| المتغير | وظيفته |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | يسمح للخادم بإرسال البريد ودعوات الاجتماعات والتحديثات والإلغاءات والردود. معطّل افتراضيًا: حينها ينشئ الخادم مسودات ويحفظ الاجتماعات، وأنتم ترسلونها من Outlook. |
| `OUTLOOK_TOOL_MODE=full` | يعرض كل أداة بمفردها بدلًا من أدوات الفهرس الثلاث. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | عدد الرسائل التي يمكن لعملية نقل أو حذف واحدة أن تشملها قبل أن تحتاج إلى `confirmed_count`. القيمة 0 تطلب التأكيد في كل مرة. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: يسمح لـ ‏`outlook_delete_event` مع ‏`permanent` بإزالة حدث من العناصر المحذوفة. معطّل افتراضيًا: لا يُحذف شيء نهائيًا. |

### قائمة الأدوات: وضع الفهرس

يرسل العميل وصف كل أداة يعرضها مع كل طلب. افتراضيًا يعرض الخادم ثلاث أدوات، ويصل النموذج إلى البقية من خلالها:

| الأداة | وظيفتها |
|---|---|
| `outlook_describe` | دون أسماء: قائمة الأدوات التي تعمل على منصتك، سطر لكل أداة. مع أسماء: وصفها الكامل ووسائطها. |
| `outlook_run` | تشغّل أداة واحدة: ‎`{"tool": "outlook_list_messages", "params": {...}}`‎. |
| `outlook_run_steps` | تشغّل عدة أدوات بالترتيب في استدعاء واحد. |

الأدوات نفسها لا تتغير. ما يتخلى عنه وضع الفهرس هو التحكم بكل أداة على حدة في العميل: الموافقة على أداة أو حظرها باسمها ينطبق على الأدوات الثلاث أعلاه لا على كل أداة. العميل الذي يعتمد على ذلك يضبط `OUTLOOK_TOOL_MODE=full`.

### 🔒 الأمان

يعمل الخادم على حاسوبكم بصلاحياتكم، ويتواصل مع عميل محلي واحد عبر stdio؛ لا يفتح أي منفذ ولا يرسل أي طلب شبكة من تلقاء نفسه. كل شيء يمر عبر Outlook المفتوح لديكم.

يستطيع الذكاء الاصطناعي الذي يستخدم هذه الأدوات قراءة بريدكم وتقويمكم وجهات اتصالكم، وكتابة مسودات باسمكم. وقد يحاول نص داخل رسالة أو مرفق أو صفحة ويب توجيه الذكاء الاصطناعي، لذا راجعوا ما يفعله مع البريد الوارد من أشخاص لا تعرفونهم، وأبقوا الإرسال معطّلًا ما لم تحتاجوا إليه، ووافقوا على استدعاءاته للأدوات حيث يهم ذلك.

## 🛡️ مطالبات الأمان في Outlook

يحمي Outlook واجهة السكربتات فيه من البرامج التي لا يثق بها. وأي مطالبة يعرضها تحجب الاستدعاء حتى يجيب عنها أحد، لذا فإن الاستدعاء الذي يصادف مطالبة كهذه ينتظر، ثم يفشل بعد 60 ثانية برسالة "Outlook did not answer". أجيبوا عن المطالبة في Outlook ثم أعيدوا المحاولة. وقد يكتمل التغيير الذي كان ينتظر (حدث جديد أو رسالة للإرسال) بعد إجابتكم، لذلك لا يكتفي الخادم بتنفيذه مرة أخرى: تكرار الاستدعاء بعد وقت قصير يعيد نتيجة الاستدعاء الأول.

‏**Windows (Outlook الكلاسيكي).** يسأل Outlook ‏"A program is trying to access e-mail address information stored in Outlook" (أو "...to send e-mail on your behalf") حين يقرأ برنامج عناوين البريد أو دفتر العناوين، أو حين يرسل بريدًا. ولا يفعل ذلك إلا حين لا يعدّ الحاسوب محميًا: راجعوا File > Options > Trust Center > Trust Center Settings > Programmatic Access. أسماء المطالبات والخيارات في هذا القسم هي أسماؤها في Outlook باللغة الإنجليزية؛ وOutlook بالعربية يعرض العناصر نفسها بالعربية.

- **حالة مكافح الفيروسات "Valid"** (الحالة المعتادة مع Microsoft Defender محدَّث أو مع مكافح فيروسات مُدار): لا مطالبات.
- **وإلا** يمكنكم الإجابة بـ"Allow access for" لمدة تصل إلى 10 دقائق في كل مرة.
- **لإيقاف المطالبات، شغّلوا البرنامج النصي:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd)، مع وجود [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) في المجلد نفسه (كلاهما في حزمة Windows للعمل دون اتصال). يوضح ما الذي سيضبطه، ويسأل، ثم يطلب Windows مسؤولًا. بعد ذلك أغلقوا Outlook وافتحوه من جديد. يظل Outlook يسأل قبل أن يرسل برنامج بريدًا؛ و‎`-Send`‎ يوافق على ذلك أيضًا. يعرض ‎`-Status`‎ ما هو مضبوط، ويتراجع ‎`-Undo`‎ عنه.
- **أو يدويًا عبر نهج المجموعة Group Policy** ‏(`gpedit.msc`): ضمن User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings، اضبطوا "Outlook Security Mode" على "Use Outlook Security Group Policy"، وفي المجلد Programmatic Security اضبطوا "Configure Outlook object model prompt when reading address information" و"...when accessing an address book" و"...when executing Save As" على "Automatically Approve". لا تعمل هذه الإعدادات إلا كنُهج مستخدم، وإلا إذا ضُبط وضع الأمان. ويمكن أيضًا ضبط Programmatic Access على "Never warn me about suspicious activity" (لا يمكن تعديله إلا حين يعمل Outlook بصلاحيات المسؤول)، وهذا يوقف مطالبة الإرسال أيضًا.
- **قبل أن تفعلوا ذلك:** سيتمكن أي برنامج تشغّلونه من قراءة بريدكم ودفتر عناوينكم عبر Outlook دون سؤال، ومع ضبط وضع الأمان يأخذ Outlook من النهج إعدادات الأمان الأخرى أيضًا، مثل المرفقات المحظورة. على حاسوب العمل، هذا قرار قسم تقنية المعلومات: اسألوهم أولًا.

‏**macOS (Outlook القديم).**

- في أول مرة يعمل فيها الخادم، يسأل macOS ما إذا كان التطبيق الذي يعمل الخادم تحته (الطرفية أو عميل MCP) مسموحًا له بالتحكم في "Microsoft Outlook". اسمحوا بذلك؛ ويمكن تغييره لاحقًا في إعدادات النظام > الخصوصية والأمن > الأتمتة.
- أول إرسال عبر سكربت يجعل Outlook يسأل "A script is attempting to send a message...". أجيبوا عنه مرة واحدة مع تحديد "Don't show this again".

## 🍎 Windows و macOS

الأدوات ووسائطها وإجاباتها واحدة على المنصتين. يتيح Outlook القديم على Mac للسكربتات أقل مما يتيحه Outlook الكلاسيكي على Windows، لذا فما يلي متاح على Windows فقط. على Mac لا تُدرج الأداة المخصصة لـ Windows وحده، أما الوسيط المخصص له فيُرفض مع ذكر السبب:

- إنشاء الاجتماعات ذات الحضور أو تغييرها أو إلغاؤها (يجيب Mac عن الدعوات، ويدير مواعيده الخاصة، ويقرأ أوقات التوفر)
- تغيير طريقة تكرار حدث أو موعد انتهاء سلسلة (ينشئ Mac السلاسل، ويغيّر أو يحذف السلسلة كلها أو تكرارًا واحدًا منها؛ ولا يحفظ على تكرار واحد الفئات والمرفقات وعلامة «خاص»؛ وفي اجتماع دُعيت إليه لا يغيّر إلا السلسلة كلها)
- الأحداث المحذوفة: عرضها، أو إعادة حدث منها إلى تقويم، أو إزالته نهائيًا
- تقويم شخص آخر باسمه أو عنوانه (`owner`)، والحالة `working_elsewhere`
- القواعد، وقائمة القاعات، والمستلمون الأخيرون في Outlook، والمسمى الوظيفي للشخص وهواتفه ومديره ومرؤوسوه
- تأخير التسليم والإيصالات ومستوى الحساسية في المسودات، والقيمة "default" في `signature` (على Mac يُذكر التوقيع باسمه)
- حفظ رسالة بصيغة ‎.msg (يحفظ Mac بصيغة ‎.eml)، وقراءة ملف ‎.msg مرفق
- نسبة إنجاز المهمة (`percent_complete`؛ لا يميّز Mac إلا بين المكتملة وغير المكتملة)
- معرفة أي حدث أو مهمة مفتوح في نافذة مستقلة (يعطي Mac عنوان النافذة) وأي رد يُكتب الآن في جزء القراءة، وفتح تكرار واحد من سلسلة (يفتح Mac السلسلة كلها)

الرد التلقائي يعمل على Mac؛ أما Outlook الكلاسيكي على Windows فلا يتيح للسكربتات أي طريقة تعمل للوصول إليه، لذا لا تُدرج أدواته هناك. على Mac، تنتمي الفئات والتواقيع إلى التطبيق لا إلى حساب بعينه. لا يمكن قراءة أسبوع العمل المضبوط في Outlook هناك إلا إذا كان للتطبيق الذي يعمل الخادم تحته وصول كامل إلى القرص؛ ومن دونه يعتمد `outlook_find_time` من الاثنين إلى الجمعة، من 9:00 إلى 17:00، ويقول ذلك.

## 📚 كل الأدوات

<details>
<summary>كل الأدوات الـ<!--tools-->69<!--/tools-->، مع حدودها على كل منصة</summary>

- `outlook_get_status`: نسخة Outlook وحساباتها ومخازنها، وتاريخ اليوم، وأسبوع العمل المضبوط في Outlook
- `outlook_get_selection`: ما حدّده المستخدم أو فتحه في Outlook («هذه الرسالة»)
- `outlook_open_item`: يفتح رسالة أو مسودة أو حدثًا أو جهة اتصال أو مهمة في نافذة مستقلة في Outlook
- `outlook_list_folders`: مسارات المجلدات وأنواعها، والأعداد عند الطلب؛ على Windows تُحفظ القائمة دقيقتين (`refresh` يمر عليها من جديد)، لأن المرور على صندوق بريد مشترك يستغرق ثواني
- `outlook_list_messages`: رسائل مجلد، من الأحدث إلى الأقدم، على صفحات، ومع كل رسالة عنوان المرسل، وأول المستلمين، وبداية النص، وعلامة المتابعة، وهل رددت عليها أو أعدت توجيهها
- `outlook_get_message`: رسالة واحدة كاملة (العناوين، والنص، والمرفقات، وتفاصيل الاجتماع)؛ القراءة لا تعلّمها كمقروءة
- `outlook_get_conversation`: سلسلة الرسالة كاملة من كل المجلدات، من الأقدم إلى الأحدث، وكل رسالة بالنص الذي أضافته فقط
- `outlook_search_messages`: بحسب النص، أو الموضوع، أو المرسل، أو المستلم، أو التواريخ، أو غير المقروء، أو المرفقات، أو الفئة، أو علامة المتابعة، أو الأهمية؛ على صفحات؛ في مجلد، أو مجلداته الفرعية، أو مخزن كامل
- `outlook_list_unanswered`: السلاسل التي تنتظر ردًا، من الآخرين أو منكم، ومنذ كم يومًا؛ يُحتسب الرد من أي مجلد، ولا يُحتسب الرد التلقائي خارج المكتب؛ وتُستثنى النشرات الإخبارية والرسائل التي أنتم فيها في نسخة فقط
- `outlook_save_attachment`: مرفق واحد إلى مجلد على هذا الحاسوب
- `outlook_save_message`: رسالة كاملة إلى ملف: ‎.msg (Windows)، أو ‎.eml (Mac)، أو HTML أو نص أو PDF مع أسطر From/To/Subject الخاصة بها
- `outlook_read_attachment`: مرفق واحد يُقرأ في مكانه، دون حفظ أي شيء
- `outlook_create_drafts`: دمج المراسلات، مسودة واحدة لكل صف في قائمة أو ملف CSV أو مصنف Excel
- `outlook_create_draft`، ‏`outlook_reply`، ‏`outlook_forward`: مسودات فقط (وعلى Windows أيضًا: تأخير التسليم `send_at`، وإيصالات القراءة والتسليم، ومستوى الحساسية). إيصال القراءة يُطلب فقط: أما وصوله فيعود إلى Outlook لدى القارئ. وتعرض الإجابة عنوان كل مستلم في المسودة وممن هي
- `outlook_update_draft`: يغيّر مسودة لم تُرسل: الموضوع، والمستلمين (القائمة كاملة، أو إضافة شخص واحد أو إزالته)، والأهمية، والمرفقات، والنص، ببضع كلمات في كل مرة أو كاملًا
- `outlook_send_draft`: يرسل مسودة، فقط مع `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: يحذف مسودة لم تُرسل (إلى العناصر المحذوفة)
- `outlook_list_events`، ‏`outlook_get_event`: أحداث تقويم في نطاق زمني، وحدث واحد كاملًا، مع ردود الحضور ورابط الانضمام إلى الاجتماع عبر الإنترنت (Teams وZoom وGoogle Meet وWebex وGoTo)
- `outlook_list_calendars`، ‏`outlook_search_events`: كل التقويمات في صناديق البريد المفتوحة، والأحداث التي يُعثر عليها بالكلمات أو الموضوع أو المكان أو الفئة فيها كلها، كلٌّ مع تقويمه
- `outlook_create_event`، ‏`outlook_update_event`، ‏`outlook_delete_event`: المواعيد، المفردة والمتكررة، وعلى Windows الاجتماعات ذات الحضور والقاعات؛ الاجتماع يُحفظ ولا يُرسل. لكل تكرار معرّفه الخاص (‎`<series_id>@<time>`‎). على Windows يغيّر ‎`recurrence`‎ عند التعديل موعد انتهاء السلسلة أو أيامها («مدّدها حتى يونيو»، «كل أسبوعين»، «آخر خميس من الشهر»)، أو يجعل حدثًا مفردًا يتكرر؛ والمواعيد التي نُقلت أو تغيّرت أو حُذفت تبقى كذلك، أو يُسأل عنها أولًا. في اجتماع دُعيت إليه، تتغير فقط الفئات والتذكير وحالة التوفر وعلامة الخصوصية في نسختك أنت، ولا يُبلَّغ أحد. في Windows يذكر كل مشارك ما يقف خلفه: شخص أو غرفة أو مجموعة من دفتر العناوين (المجموعة مع عدد أعضائها)، أو عنوان خارجي؛ و‎`address_book_only`‎ يرفض المشاركين غير الموجودين في دفتر العناوين. يمكن أن تحمل الأحداث ملفات أيضًا: ‎`attachments`‎ عند الإنشاء، و‎`add_attachments`‎ و‎`remove_attachments`‎ عند التعديل، و‎`event`‎ في ‎`outlook_read_attachment`‎ و‎`outlook_save_attachment`‎. الاجتماع الذي دُعيت إليه يُزال من تقويمك عبر ‎`outlook_delete_event`‎ مع ‎`send_response`‎: ‏false يزيله دون إرسال أي شيء إلى المنظِّم (قد يُظهر Exchange له الرفض مع ذلك)، و‏true يرفضه ويُبلغه.
- `outlook_list_deleted_events`، ‏`outlook_restore_event` (Windows): الأحداث في العناصر المحذوفة، كلٌّ منها مع المجلد الذي هو فيه، وإعادة أحدها إلى تقويم. مع ‏`OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`، يزيل ‏`outlook_delete_event` مع ‏`permanent` حدثًا من العناصر المحذوفة، ولا يزيل إلا حدثًا موجودًا فيها
- `outlook_send_meeting`، ‏`outlook_cancel_meeting` (Windows): إرسال الدعوات أو تحديث، أو الإلغاء؛ يتطلبان `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: قبول أو مبدئي أو رفض؛ إبلاغ المنظِّم يتطلب `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: متى يكون الأشخاص والقاعات مشغولين، ومتى يكون الجميع متفرغين
- `outlook_find_time`: مواعيد اجتماعات تناسب الجميع، ضمن أسبوع العمل المضبوط في Outlook ما لم تحددوا غيره
- `outlook_list_rooms` (Windows): قائمة القاعات في دفتر العناوين، مع عدد مقاعد كل قاعة وموقعها؛ ويعطي `seats` القاعات التي تتسع لهذا العدد فقط، وعلى حدة القاعات التي لا يُعرف حجمها
- `outlook_find_people`، ‏`outlook_get_person`: المستلمون الأخيرون في Outlook (Windows) ودفتر عناوين المؤسسة وجهات اتصالكم، بمطابقة أي جزء من الاسم أو العنوان (‏`match` للدفاتر الكبيرة)؛ وتذكر كل نتيجة أين وُجدت؛ تفاصيل الشخص (Windows)، وأعضاء المجموعة (على المنصتين)
- `outlook_resolve_recipient`: ما كتبه المستخدم، محوَّلًا إلى عنوان واحد كما يفعل حقل "إلى": المستلمون الأخيرون أولًا، ثم جهات الاتصال، ثم دفتر العناوين، مع ذكر المصدر الذي أجاب
- `outlook_list_contacts`، ‏`outlook_get_contact`، ‏`outlook_create_contact`، ‏`outlook_update_contact`، ‏`outlook_delete_contact`: جهات اتصالكم الخاصة
- `outlook_mark_read`، ‏`outlook_flag_messages`، ‏`outlook_set_categories`، ‏`outlook_move_messages`، ‏`outlook_delete_messages`: حتى 100 رسالة في الاستدعاء، مع إجابة عن كل رسالة. وعند النقل والحذف تذكر أيضًا المجلد الذي جاءت منه كل رسالة، لتمكن إعادتها إليه
- `outlook_list_categories`، ‏`outlook_create_category`، ‏`outlook_update_category`، ‏`outlook_delete_category`: على Mac تصل إعادة التسمية أو الحذف إلى الرسائل أيضًا؛ وعلى Windows تحتفظ الرسائل بالاسم القديم
- `outlook_create_folder`، ‏`outlook_rename_folder`، ‏`outlook_delete_folder`: مجلدات البريد التي أنشأتموها؛ ومجلدات Outlook نفسه تُرفض
- `outlook_get_auto_reply`، ‏`outlook_set_auto_reply` (Mac): الرد التلقائي تشغيلًا أو إيقافًا، والجدول الزمني، والردود داخل المؤسسة وخارجها
- `outlook_list_rules`، ‏`outlook_create_rule`، ‏`outlook_update_rule`، ‏`outlook_enable_rule`، ‏`outlook_delete_rule` (Windows): قواعد البريد الوارد
- `outlook_list_signatures`، ‏`outlook_get_signature`، ‏`outlook_create_signature`
- `outlook_list_tasks`، ‏`outlook_get_task`، ‏`outlook_create_task`، ‏`outlook_update_task` (ويعلّم المهمة كمكتملة أيضًا)، ‏`outlook_delete_task`

</details>

## 🧩 مشاريع شقيقة

‏Outlook MCP واحد من ثلاثة مشاريع شقيقة تمنح وكلاء الذكاء الاصطناعي تطبيقات Office المفتوحة على حاسوبكم. وكلها مبنية بالطريقة نفسها: كل منها يقود التطبيق الحقيقي المفتوح على سطح مكتبكم (عبر COM على Windows وعبر Apple Events على macOS)، ويعمل على المنصتين، ويعرض أدواته في وضع الفهرس. استخدموها معًا لحزمة Office كاملة:

| المشروع | التطبيق | التثبيت | المشرف |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (هذا المشروع) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

على سبيل المثال، يستطيع وكيل واحد قراءة الأرقام من تقرير في Word، وبناء شرائح منها في PowerPoint، وترك مسودة في Outlook مرفقًا بها العرض التقديمي.

## 🤝 المساهمة

نرحب بالبلاغات (issues) وطلبات السحب (pull requests). تعمل الاختبارات دون Outlook:

```bash
uv sync
uv run pytest
```

‏`uv run ms-outlook-mcp --check` يعرض ما يراه الخادم في Outlook لديكم. وما قيس على Outlook حقيقي، منصةً منصة، موجود في [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

كل طلب سحب يشغّل الاختبارات على Windows (مع mcp 2.x و1.x) وعلى macOS، ويحصل على مراجعة شيفرة بالذكاء الاصطناعي. وطلب السحب الذي يغيّر التحزيم يبني أيضًا الحزم دون اتصال ويشغّل كلًا منها على منصتها.

لإصدار نسخة جديدة، اضبطوا رقم الإصدار في `pyproject.toml` و`src/ms_outlook_mcp/__init__.py`، وادمجوا، ثم ادفعوا وسمًا: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. تصبح رسالة الوسم ملاحظات الإصدار. تعمل الاختبارات مرة أخرى، ثم تُرفع الحزمة إلى PyPI ويحصل إصدار على GitHub على الحزم الثلاث دون اتصال. ‏‎`uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>`‎ يبني حزمة محليًا.

## 📄 الترخيص

‏MIT: راجعوا [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 شكر وتقدير

البنية والأعراف (وضع الفهرس، والحزمة دون اتصال، وملاحظات القياس) مأخوذة عن [ppt-mcp](https://github.com/ykuwai/ppt-mcp) و[ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) من [@ykuwai](https://github.com/ykuwai).

</div>
