<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <strong>Deutsch (de)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Ihr eigenes Outlook, gesteuert von einem KI-Agenten unter Windows und macOS –<br>ein MCP-Server mit <!--tools-->69<!--/tools--> Tools für E-Mail, Kalender, Personen, Aufgaben und Einstellungen.</strong>
</p>

<p align="center">
  🧩 Eines von drei Schwesterprojekten für die Office-Apps: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **Kein Microsoft-Produkt.** ms-outlook-mcp ist ein unabhängiges Open-Source-Projekt. Es wird nicht von Microsoft entwickelt, empfohlen, gesponsert oder unterstützt und steht in keinerlei Verbindung zu Microsoft. Microsoft, Outlook, Microsoft 365 und Exchange sind Marken der Microsoft-Unternehmensgruppe; sie werden hier nur genannt, um die Software zu bezeichnen, mit der dieses Projekt arbeitet.

Ein MCP-Server (Model Context Protocol), der KI-Agenten Zugriff auf das Outlook gibt, das auf Ihrem Computer geöffnet ist: das klassische Outlook unter Windows über sein COM-Objektmodell und Legacy Outlook unter macOS über AppleScript. Er spricht nie selbst mit Exchange, Microsoft 365 oder einem Mailserver, braucht weder eine App-Registrierung noch einen API-Schlüssel oder eine Administratorzustimmung und erreicht genau das, was Ihr angemeldetes Outlook erreicht: Ihr Postfach, freigegebene Postfächer, PST-Dateien und das Adressbuch der Organisation.

> **Status:** E-Mail, Kalender, Personen, Aufgaben und Postfacheinstellungen funktionieren auf beiden Plattformen; wo das Outlook einer Plattform etwas nicht kann, sagt das Tool es.

## 🎬 Demo

Claude Code auf einem Mac steuert das Outlook-Fenster links (2-fache Geschwindigkeit). Ein einziger Prompt: die ungelesenen E-Mails und den angehängten Bericht zusammenfassen, Antworten entwerfen, die Besprechungen in den Kalender eintragen und dann mit dem Seriendruck von Outlook für jeden Gast aus einer Tabelle eine Einladung erstellen. Nichts wird gesendet: Alles landet in den Entwürfen und im Kalender.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ Wichtigste Funktionen

- **Standardmäßig Entwürfe** – Der Server schreibt Entwürfe und sendet nie etwas, es sei denn, Sie starten ihn mit `OUTLOOK_MCP_ALLOW_SEND=1`. Sie lesen und senden selbst aus Outlook
- **Liest wie ein Mensch** – Lesen markiert eine Nachricht nie als gelesen. Ein ganzer Thread kommt aus allen Ordnern zurück, älteste Nachricht zuerst, jede nur mit dem Text, den sie hinzugefügt hat
- **Anhänge direkt gelesen** – PDF-, Word-, Excel-, PowerPoint-, E-Mail-, HTML- und Textanhänge werden gelesen, ohne sie zu speichern; Bilder kommen als Bilder zurück
- **Schreibt wie Sie** – Ihre Signatur unter dem Text, die Schriftarten von Outlook selbst, und hebräische oder arabische Absätze werden automatisch von rechts nach links gesetzt. Ein Entwurf wird wenige Wörter auf einmal geändert, das zitierte Original bleibt erhalten
- **Seriendruck** – Ein persönlicher Entwurf pro Zeile einer Liste, einer CSV-Datei oder einer Excel-Arbeitsmappe, mit einer Vorschau, bevor ein Entwurf erstellt wird
- **Ein Kalender, der plant** – Frei/Gebucht für Personen und Räume und Besprechungszeiten, die allen passen, innerhalb der von Ihnen festgelegten Arbeitszeiten (auch mit einer Woche von Sonntag bis Donnerstag)
- **Sichere Massenänderungen** – Wer viele Nachrichten verschiebt oder löscht, sieht zuerst, was betroffen wäre, und muss ab mehr als 10 die Anzahl bestätigen. Nachrichten, Ordner und ganze Termine werden nie endgültig gelöscht. Die einzige Ausnahme, unter Windows: Termine, die schon in Gelöschte Elemente liegen, wenn Sie den Server mit `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` starten
- **Funktioniert offline** – Jedes Release enthält ein Paket mit eigenem Python für Rechner ohne Internetzugang

## 📋 Voraussetzungen

- Windows 10 oder 11 mit **klassischem Outlook** („Outlook (classic)“) oder macOS mit **Legacy Outlook** (Outlook > Legacy Outlook). Das neue Outlook lässt sich auf keiner der beiden Plattformen per Skript steuern
- **Auf dem Mac geht ein Microsoft 365-Postfach nur, wo EWS eingeschaltet ist:** Seit Oktober 2026 schaltet Microsoft die Verbindung ab, die Legacy Outlook für Mac nutzt (EWS). Sie funktioniert nur, wo der Administrator der Organisation sie noch eingeschaltet hat, und endet im April 2027 für alle ([Zeitplan von Microsoft](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). Mit einem eigenen Exchange-Server der Organisation funktioniert es bis zum 9. Oktober 2029 ([Seite von Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). Ein privates Outlook.com-Postfach ließ sich im Dezember 2026 noch verbinden
- Outlook geöffnet und angemeldet: Der Server verbindet sich damit und startet es nie selbst
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (oder Python 3.10 oder neuer)

Unter macOS löst der erste Aufruf die Automatisierungsabfrage des Systems aus: Erlauben Sie der App, unter der der Server läuft, Microsoft Outlook zu steuern. Siehe [Outlooks Sicherheitsabfragen](#️-outlooks-sicherheitsabfragen).

## 🚀 Erste Schritte

Standardkonfiguration – funktioniert in Claude Desktop, Cursor, `.mcp.json` und den meisten anderen MCP-Clients:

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

Damit der Server E-Mails senden darf, fügen Sie `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` neben `args` hinzu.

### Claude Code

**Benutzerbezogen** (in allen Projekten verfügbar)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**Projektbezogen** (in `.mcp.json` gespeichert und mit Ihrem Team geteilt)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

Oder tragen Sie die Standardkonfiguration von oben von Hand in `~/.cursor/mcp.json` ein.

### Claude Desktop

Tragen Sie die Standardkonfiguration von oben in `claude_desktop_config.json` ein. Die Datei liegt unter Windows in `%APPDATA%\Claude\` und unter macOS in `~/Library/Application Support/Claude/`.

### Codex

Bearbeiten Sie `~/.codex/config.toml`:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### Als Tool installiert

```bash
uv tool install ms-outlook-mcp
```

Lassen Sie den Client dann auf den Befehl `ms-outlook-mcp` zeigen. `ms-outlook-mcp --check` gibt aus, welches Outlook gefunden wurde, mit seinen Konten und Speichern, oder warum Outlook nicht erreichbar ist.

### Offline-Pakete

Für Rechner ohne Internetzugang enthält jedes [Release](https://github.com/AlonSoko/ms-outlook-mcp/releases) ein Paket mit einem portablen Python und allem vorinstalliert, für Windows x64, Windows on ARM und macOS auf Apple Silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Entpacken Sie es, führen Sie `check.cmd` (Windows) oder `check.command` (Mac) aus und lassen Sie den Client auf `run-ms-outlook-mcp.cmd` bzw. `run-ms-outlook-mcp.sh` zeigen. Die README.txt im Paket beschreibt die Schritte.

### Aus dem Quellcode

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

## 🛠️ Tools

| Bereich | Tools |
|---|---|
| Konten und Ordner | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| E-Mails lesen | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| Anhänge und Dateien | `read_attachment`, `save_attachment`, `save_message` |
| E-Mails schreiben | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts` (Seriendruck) |
| Organisieren | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, Kategorien |
| Kalender | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| Terminplanung | `get_free_busy`, `find_time`, `list_rooms` |
| Personen | `find_people`, `get_person`, Kontakte (auflisten, abrufen, erstellen, ändern, löschen) |
| Aufgaben | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| Einstellungen | Abwesenheitsnotiz, Regeln, Signaturen |

Der Name jedes Tools beginnt mit `outlook_`. Die vollständige Liste mit der Aufgabe jedes Tools und seinen Einschränkungen je Plattform steht weiter unten unter [Alle Tools](#-alle-tools).

## 💡 Beispiel-Prompts

Beschreiben Sie einfach in normaler Sprache, was Sie möchten.

**Sichten**

> *„Geh meine ungelesenen E-Mails durch: Fasse jede Nachricht zusammen, lies den angehängten Bericht und entwirf Antworten, wo eine nötig ist.“*

**Ein Thread**

> *„Such den Thread zum Büroumzug und sag mir, was entschieden wurde und was noch offen ist.“*

**Terminplanung**

> *„Finde nächste Woche eine Stunde, in der Ana, Chen und ich alle frei sind, mit einem Raum für vier Personen, und trag sie in meinen Kalender ein.“*

**Seriendruck**

> *„Erstell für jeden Gast in guests.xlsx einen Einladungsentwurf zu unserem Workshop zu seiner Sitzungszeit. Zeig mir die ersten drei, bevor du sie erstellst.“*

**Aufräumen**

> *„Verschieb alle Newsletter, die älter als einen Monat sind, aus meinem Posteingang ins Archiv. Zeig mir zuerst die Liste.“*

**Abwesend**

> *„Schalte meine Abwesenheitsnotiz für nächste Woche von Sonntag bis Donnerstag ein und schreib, dass Chen mich vertritt.“*

## 🔍 Funktionen im Detail

### 📬 Konten und Speicher

`outlook_get_status` nennt die Konten und Speicher (Stores): Postfächer, freigegebene Postfächer und lokale Dateien. Ein Speicher ist der erste Teil jedes Ordnerpfads, etwa `Team Support/Inbox`; ein Pfad ohne Speicher meint den Standardspeicher, daher funktioniert `Inbox`. `Sent Items`, `Drafts`, `Deleted Items` und `Junk Email` finden diese Ordner in einem Postfach jeder Sprache. Geben Sie auf dem Mac das Konto an: Das Standardkonto kann ein anderes Postfach sein, als Sie erwarten.

### ✍️ Entwürfe, an Ort und Stelle geändert

`outlook_create_draft`, `outlook_reply` und `outlook_forward` nehmen Nur-Text (Leerzeilen zwischen Absätzen) oder HTML entgegen. `signature` setzt Ihre Signatur unter den Text („default“ oder ein Name aus `outlook_list_signatures`). Wenn Sie Änderungen wünschen, ändert `outlook_update_draft` denselben Entwurf: `edits` für ein paar Wörter (die Formatierung bleibt erhalten), `body`, um Ihren Text neu zu schreiben. In beiden Fällen bleiben das zitierte Original und die Signatur erhalten. Unter Windows können Entwürfe außerdem eine verzögerte Zustellung, Lese- und Übermittlungsbestätigungen sowie eine Vertraulichkeitsstufe haben. `from_mailbox` schreibt für ein freigegebenes Postfach oder für jemanden, der es Ihnen erlaubt hat; unter Windows gilt: Der Entwurf einer Antwort auf eine Nachricht in einem freigegebenen Postfach hat dieses Postfach als Absender, sofern Sie nichts anderes wünschen.

### 🧵 Unterhaltungen

`outlook_get_conversation` führt einen ganzen Thread aus allen Ordnern zusammen, aus dem Posteingang ebenso wie aus Gesendete Elemente, älteste Nachricht zuerst, und kürzt jede Nachricht auf den Text, den sie hinzugefügt hat. Genau das braucht ein Agent, um einen Thread zusammenzufassen oder zu beantworten, ohne jedes Zitat erneut zu lesen.

### 📎 Anhänge

`outlook_read_attachment` liest einen Anhang dort, wo er ist: den Text einer PDF-, Word-, Excel-, PowerPoint-, E-Mail- (.eml; unter Windows auch .msg und angehängte Outlook-Elemente), HTML-, RTF- oder Textdatei, bei langen Dateien in Teilen. Ein Bild (PNG, JPEG, GIF, WebP bis 3,7 MB) kommt als Bild zurück, das das Modell sehen kann. Gescannte PDFs enthalten keinen lesbaren Text, und alte .doc-/.xls-/.ppt-Dateien werden abgelehnt.

### 📨 Seriendruck

`outlook_create_drafts` erstellt einen Entwurf pro Zeile einer Liste (Zeilen, eine CSV-Datei oder eine Excel-Arbeitsmappe), mit `{{column}}`-Platzhaltern in Betreff und Text und Anhängen pro Zeile. Jede Zeile wird geprüft, bevor ein Entwurf erstellt wird, und `preview` zeigt die ersten drei, ohne sie zu erstellen.

### 🗓️ Kalender und Terminplanung

Termine in einem Zeitraum (jedes Vorkommen einzeln), der Kalender eines freigegebenen Postfachs oder eines Kollegen, die Antworten der Teilnehmer. `outlook_find_time` schlägt Zeiten vor, zu denen alle frei sind, mit erforderlichen und optionalen Teilnehmern, einer Auswahl an Räumen, Arbeitszeiten und -tagen, wobei mit Vorbehalt gebuchte Zeit als gebucht oder frei gezählt werden kann. Ein einzelnes Vorkommen einer Serie lässt sich für sich ändern oder löschen. Unter Windows werden Besprechungen erstellt, gesendet, aktualisiert und abgesagt.

### 🧹 Massenänderungen, sicher

Als gelesen markieren, zur Nachverfolgung kennzeichnen, kategorisieren, verschieben und löschen nehmen bis zu 100 Nachrichten pro Aufruf und antworten für jede Nachricht einzeln. Verschieben und Löschen nehmen `dry_run` entgegen, um aufzulisten, was hinter jeder ID steckt, ohne etwas zu ändern, und mehr als 10 auf einmal erfordern `confirmed_count`, die Anzahl, der der Benutzer nach Ansicht der Liste zugestimmt hat. Löschen verschiebt nach Gelöschte Elemente und lehnt ab, was schon dort liegt, da das endgültig wäre.

## ⚙️ Einstellungen

Umgebungsvariablen für den Server:

| Variable | Wirkung |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | Erlaubt dem Server, E-Mails, Besprechungseinladungen, Aktualisierungen, Absagen und Antworten zu senden. Standardmäßig aus: Der Server erstellt dann Entwürfe und speichert Besprechungen, und Sie senden sie aus Outlook. |
| `OUTLOOK_TOOL_MODE=full` | Listet jedes Tool einzeln statt der drei Katalog-Tools. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | Wie viele Nachrichten ein Verschieben oder Löschen umfassen darf, bevor es `confirmed_count` braucht. 0 fragt jedes Mal. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: erlaubt `outlook_delete_event` mit `permanent`, einen Termin aus Gelöschte Elemente zu entfernen. Standardmäßig aus: Nichts wird endgültig gelöscht. |

### Die Tool-Liste: Katalogmodus

Ein Client sendet mit jeder Anfrage die Beschreibung jedes Tools, das er auflistet. Standardmäßig listet der Server drei Tools auf, über die das Modell alle anderen erreicht:

| Tool | Wirkung |
|---|---|
| `outlook_describe` | Ohne Namen die Liste der Tools, die auf Ihrer Plattform funktionieren, eine Zeile pro Tool. Mit Namen deren vollständige Beschreibung und Argumente. |
| `outlook_run` | Führt ein Tool aus: `{"tool": "outlook_list_messages", "params": {...}}`. |
| `outlook_run_steps` | Führt mehrere nacheinander in einem Aufruf aus. |

Die Tools selbst sind dieselben. Was der Katalogmodus aufgibt, ist die Steuerung pro Tool im Client: Ein Tool per Name freizugeben oder zu sperren, gilt für die drei Tools oben statt für jedes einzelne. Ein Client, der darauf angewiesen ist, setzt `OUTLOOK_TOOL_MODE=full`.

### 🔒 Sicherheit

Der Server läuft auf Ihrem Computer mit Ihren Berechtigungen und spricht über stdio mit einem einzigen lokalen Client; er öffnet keinen Port und stellt von sich aus keine Netzwerkanfragen. Alles läuft über das Outlook, das Sie geöffnet haben.

Eine KI, die diese Tools nutzt, kann Ihre E-Mails, Ihren Kalender und Ihre Kontakte lesen und in Ihrem Namen Entwürfe schreiben. Text in einer Nachricht, einem Anhang oder einer Webseite kann versuchen, die KI zu lenken. Prüfen Sie also, was sie mit E-Mails von Unbekannten macht, lassen Sie das Senden ausgeschaltet, solange Sie es nicht brauchen, und geben Sie ihre Tool-Aufrufe dort einzeln frei, wo es darauf ankommt.

## 🛡️ Outlooks Sicherheitsabfragen

Outlook schützt seine Skriptschnittstelle vor Programmen, denen es nicht vertraut. Eine angezeigte Abfrage blockiert den Aufruf, bis jemand sie beantwortet. Ein Aufruf, der auf eine solche Abfrage trifft, wartet also und schlägt nach 60 s mit „Outlook did not answer“ fehl. Beantworten Sie die Abfrage in Outlook und versuchen Sie es erneut. Eine wartende Änderung (ein neuer Termin, eine zu sendende E-Mail) kann nach Ihrer Antwort noch durchgehen. Deshalb führt der Server sie nicht einfach noch einmal aus: Eine baldige Wiederholung des Aufrufs liefert das Ergebnis des ersten.

**Windows (klassisches Outlook).** Outlook fragt „A program is trying to access e-mail address information stored in Outlook“ (oder „...to send e-mail on your behalf“), wenn ein Programm Adressen oder das Adressbuch liest oder etwas sendet. Das tut es nur, wenn es den Computer nicht für geschützt hält: siehe File > Options > Trust Center > Trust Center Settings > Programmatic Access. Die Namen der Abfragen und Optionen in diesem Abschnitt sind die des englischen Outlook; ein deutsches Outlook zeigt dieselben Elemente auf Deutsch.

- **Virenschutzstatus „Valid“** (der Normalfall mit einem aktuellen Microsoft Defender oder einem verwalteten Virenschutz): keine Abfragen.
- **Andernfalls** können Sie jedes Mal mit „Allow access for“ für bis zu 10 Minuten zustimmen.
- **Um die Abfragen abzustellen, das Skript ausführen:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), mit [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) im selben Ordner (beide liegen im Windows-Offline-Paket). Es sagt, was es setzt, fragt nach und lässt Windows nach einem Administrator fragen. Danach Outlook beenden und neu öffnen. Vor dem Senden durch ein Programm fragt Outlook weiterhin; `-Send` genehmigt auch das. `-Status` zeigt, was gesetzt ist, `-Undo` macht es rückgängig.
- **Oder von Hand per Gruppenrichtlinie** (`gpedit.msc`): unter User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings „Outlook Security Mode“ auf „Use Outlook Security Group Policy“ setzen und im Ordner Programmatic Security „Configure Outlook object model prompt when reading address information“, „...when accessing an address book“ und „...when executing Save As“ auf „Automatically Approve“. Sie wirken nur als Benutzerrichtlinien und nur mit gesetztem Sicherheitsmodus. Programmatic Access lässt sich auch auf „Never warn me about suspicious activity“ setzen (nur änderbar, wenn Outlook als Administrator läuft); das stellt auch die Abfrage beim Senden ab.
- **Vorher bedenken:** Jedes Programm, das Sie ausführen, kann dann ohne Nachfrage über Outlook Ihre E-Mails und Ihr Adressbuch lesen, und mit gesetztem Sicherheitsmodus übernimmt Outlook auch seine anderen Sicherheitseinstellungen, etwa blockierte Anhänge, aus der Richtlinie. Auf einem Arbeitsrechner entscheidet das die IT: Fragen Sie dort zuerst nach.

**macOS (Legacy Outlook).**

- Beim ersten Start des Servers fragt macOS, ob die App, unter der er läuft (das Terminal oder der MCP-Client), „Microsoft Outlook“ steuern darf. Erlauben Sie es; das lässt sich später unter Systemeinstellungen > Datenschutz & Sicherheit > Automation ändern.
- Beim ersten Senden per Skript fragt Outlook „A script is attempting to send a message...“. Beantworten Sie das einmal mit aktiviertem „Don't show this again“.

## 🍎 Windows und macOS

Die Tools, ihre Argumente und ihre Antworten sind auf beiden Plattformen gleich. Legacy Outlook für Mac bietet Skripten weniger als das klassische Outlook unter Windows. Deshalb gibt es Folgendes nur unter Windows. Auf dem Mac wird ein Tool, das es nur für Windows gibt, nicht aufgelistet, und ein solches Argument wird mit Begründung abgelehnt:

- Besprechungen mit Teilnehmern erstellen, ändern oder absagen (der Mac beantwortet Einladungen, verwaltet seine eigenen Termine und liest Frei/Gebucht-Zeiten)
- Ändern, wie sich ein Termin wiederholt oder wann eine Serie endet (der Mac erstellt Serien und ändert oder löscht die ganze Serie oder ein einzelnes Vorkommen; bei einem einzelnen Vorkommen behält er keine Kategorien, Anlagen und keine Kennzeichnung als privat; bei einer Besprechung, zu der man eingeladen wurde, ändert er nur die ganze Serie)
- Gelöschte Termine: auflisten, in einen Kalender zurücklegen oder endgültig entfernen
- Der Kalender einer anderen Person über ihren Namen oder ihre Adresse (`owner`) und der Status `working_elsewhere`
- Regeln, die Raumliste, die zuletzt verwendeten Empfänger von Outlook sowie Position, Telefonnummern, Vorgesetzte und Mitarbeitende einer Person
- Verzögerte Zustellung, Bestätigungen und Vertraulichkeit bei Entwürfen sowie der Wert „default“ für `signature` (auf dem Mac wird die Signatur beim Namen genannt)
- Eine Nachricht als .msg speichern (der Mac speichert .eml) und eine angehängte .msg-Datei lesen
- Wie weit eine Aufgabe ist, in Prozent (`percent_complete`; der Mac kennt nur erledigt oder nicht)
- Welcher Termin oder welche Aufgabe in einem eigenen Fenster geöffnet ist (der Mac nennt den Titel des Fensters), eine Antwort, die gerade im Lesebereich geschrieben wird, und das Öffnen eines einzelnen Vorkommens einer Serie (der Mac öffnet die Serie)

Die Abwesenheitsnotiz funktioniert auf dem Mac; das klassische Outlook unter Windows bietet Skripten keinen funktionierenden Weg dorthin, daher werden die Tools dafür dort nicht aufgelistet. Auf dem Mac gehören Kategorien und Signaturen zur App, nicht zu einem einzelnen Konto. Die in Outlook eingestellte Arbeitswoche lässt sich dort nur lesen, wenn die App, unter der der Server läuft, Festplattenvollzugriff hat; ohne ihn nimmt `outlook_find_time` Montag bis Freitag, 9:00 bis 17:00 Uhr, und sagt es.

## 📚 Alle Tools

<details>
<summary>Alle <!--tools-->69<!--/tools--> Tools mit ihren Einschränkungen je Plattform</summary>

- `outlook_get_status`: welches Outlook, seine Konten und Speicher, das heutige Datum und die in Outlook eingestellte Arbeitswoche
- `outlook_get_selection`: was in Outlook ausgewählt oder geöffnet ist („diese E-Mail“)
- `outlook_open_item`: öffnet eine Nachricht, einen Entwurf, einen Termin, einen Kontakt oder eine Aufgabe in Outlook in einem eigenen Fenster
- `outlook_list_folders`: Ordnerpfade und -typen, auf Wunsch mit Anzahlen; unter Windows wird die Liste zwei Minuten lang behalten (`refresh` durchläuft sie neu), da das Durchlaufen eines freigegebenen Postfachs Sekunden dauert
- `outlook_list_messages`: die Nachrichten eines Ordners, neueste zuerst, seitenweise, jeweils mit Absenderadresse, den ersten Empfängern, dem Textanfang, der Kennzeichnung und ob Sie geantwortet oder weitergeleitet haben
- `outlook_get_message`: eine Nachricht vollständig (Adressen, Text, Anhänge, Besprechungsdetails); Lesen markiert sie nicht als gelesen
- `outlook_get_conversation`: der ganze Thread einer Nachricht aus allen Ordnern, älteste zuerst, jede Nachricht nur mit dem Text, den sie hinzugefügt hat
- `outlook_search_messages`: nach Text, Betreff, Absender, Empfänger, Datum, ungelesen, Anhängen, Kategorie, Kennzeichnung, Wichtigkeit; seitenweise; in einem Ordner, seinen Unterordnern oder einem ganzen Speicher
- `outlook_list_unanswered`: Threads, die auf eine Antwort warten, von anderen oder von Ihnen, und seit wie vielen Tagen; eine Antwort zählt aus jedem Ordner, eine Abwesenheitsnotiz nicht; Newsletter und E-Mails, die Sie nur in Kopie erhalten, bleiben außen vor
- `outlook_save_attachment`: einen Anhang in einen Ordner auf diesem Computer
- `outlook_save_message`: eine ganze Nachricht in eine Datei: .msg (Windows), .eml (Mac) oder HTML, Text oder PDF mit den Zeilen Von/An/Betreff
- `outlook_read_attachment`: einen Anhang direkt lesen, ohne etwas zu speichern
- `outlook_create_drafts`: Seriendruck, ein Entwurf pro Zeile einer Liste, CSV-Datei oder Excel-Arbeitsmappe
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: nur Entwürfe (unter Windows außerdem: verzögerte Zustellung `send_at`, Lese- und Übermittlungsbestätigungen, Vertraulichkeit). Eine Lesebestätigung wird nur angefordert: Ob eine zurückkommt, entscheidet das Outlook des Empfängers. Die Antwort zeigt die Adresse aller Empfänger des Entwurfs und von wem er ist
- `outlook_update_draft`: ändert einen nicht gesendeten Entwurf: Betreff, Empfänger (die ganze Liste, oder eine Person dazu oder weg), Wichtigkeit, Anhänge und den Text, wenige Wörter auf einmal oder komplett
- `outlook_send_draft`: sendet einen Entwurf, nur mit `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: löscht einen nicht gesendeten Entwurf (nach Gelöschte Elemente)
- `outlook_list_events`, `outlook_get_event`: die Termine eines Kalenders in einem Zeitraum und ein Termin vollständig, mit den Antworten der Teilnehmer und dem Teilnahmelink einer Onlinebesprechung (Teams, Zoom, Google Meet, Webex, GoTo)
- `outlook_list_calendars`, `outlook_search_events`: alle Kalender der geöffneten Postfächer, und Termine nach Wörtern, Betreff, Ort oder Kategorie in allen davon gesucht, jeweils mit ihrem Kalender
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`: Termine, einzeln oder als Serie, und unter Windows Besprechungen mit Teilnehmern und Räumen; eine Besprechung wird gespeichert, nicht gesendet. Jedes Vorkommen hat eine eigene ID (`<series_id>@<time>`). Unter Windows ändert `recurrence` beim Ändern, wann eine Serie endet oder an welchen Tagen sie stattfindet („bis Juni verlängern“, „alle zwei Wochen“, „am letzten Donnerstag im Monat“), oder macht aus einem einzelnen Termin eine Serie; verschobene, geänderte oder gelöschte Termine bleiben so, oder es wird vorher gefragt. Bei einer Besprechung, zu der Sie eingeladen wurden, ändern sich nur Kategorien, Erinnerung, Anzeigen-als und das Privat-Kennzeichen Ihrer eigenen Kopie, und niemand wird benachrichtigt. Unter Windows gibt jeder Teilnehmer an, was dahintersteht: eine Person, ein Raum oder eine Gruppe aus dem Adressbuch (eine Gruppe mit ihrer Mitgliederzahl) oder eine externe Adresse; `address_book_only` lehnt Teilnehmer ab, die das Adressbuch nicht kennt. Auch Termine tragen Dateien: `attachments` beim Erstellen, `add_attachments` und `remove_attachments` beim Ändern, und `event` bei `outlook_read_attachment` und `outlook_save_attachment`. Eine Besprechung, zu der Sie eingeladen wurden, entfernt `outlook_delete_event` mit `send_response` aus Ihrem Kalender: false ohne dem Organisator etwas zu senden (Exchange kann ihm die Absage trotzdem anzeigen), true lehnt ab und teilt es ihm mit.
- `outlook_list_deleted_events`, `outlook_restore_event` (Windows): die Termine in Gelöschte Elemente, jeder mit dem Ordner, in dem er liegt, und einer davon zurück in einen Kalender. Mit `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` entfernt `outlook_delete_event` mit `permanent` einen Termin aus Gelöschte Elemente, und nur einen, der schon dort liegt
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows): senden die Einladungen oder eine Aktualisierung oder sagen ab; brauchen `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: zusagen, mit Vorbehalt oder absagen; den Organisator zu benachrichtigen braucht `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: wann Personen und Räume gebucht sind und wann alle frei sind
- `outlook_find_time`: Besprechungszeiten, die allen passen, in der in Outlook eingestellten Arbeitswoche, wenn Sie keine andere angeben
- `outlook_list_rooms` (Windows): die Raumliste des Adressbuchs, mit Plätzen und Ort jedes Raums; `seats` nennt nur die Räume für so viele Personen und getrennt davon die, deren Größe nicht bekannt ist
- `outlook_find_people`, `outlook_get_person`: die zuletzt verwendeten Empfänger von Outlook (Windows), das Adressbuch der Organisation und Ihre Kontakte, mit Treffern auf jeden Teil eines Namens oder einer Adresse (`match` für große Adressbücher); jedes Ergebnis nennt seine Quelle; die Details einer Person (Windows), die Mitglieder einer Gruppe (beide)
- `outlook_resolve_recipient`: das Eingegebene als eine Adresse, wie im Feld „An“: zuerst die zuletzt verwendeten Empfänger, dann die Kontakte, dann das Adressbuch, mit der Angabe, welche Quelle geantwortet hat
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact`: Ihre eigenen Kontakte
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages`: bis zu 100 Nachrichten pro Aufruf, Antwort für jede Nachricht einzeln. Beim Verschieben und Löschen steht auch dabei, aus welchem Ordner jede kam, damit sie zurückgelegt werden kann
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category`: auf dem Mac wirkt sich ein Umbenennen oder Löschen auch auf die Nachrichten aus; unter Windows behalten die Nachrichten den alten Namen
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`: selbst angelegte E-Mail-Ordner; die eigenen Ordner von Outlook werden abgelehnt
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac): Abwesenheitsnotiz ein oder aus, Zeitplan, Antworten innerhalb und außerhalb der Organisation
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule` (Windows): Regeln für eingehende E-Mails
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task` (markiert auch als erledigt), `outlook_delete_task`

</details>

## 🧩 Schwesterprojekte

Outlook MCP ist eines von drei Schwesterprojekten, die KI-Agenten Zugriff auf die Office-Apps auf Ihrem eigenen Computer geben. Sie sind alle gleich aufgebaut: Jedes steuert die echte App, die auf Ihrem Desktop geöffnet ist (über COM unter Windows und Apple Events unter macOS), funktioniert auf beiden Plattformen und listet seine Tools im Katalogmodus auf. Zusammen decken sie die ganze Office-Suite ab:

| Projekt | App | Installation | Maintainer |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (dieses Projekt) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

So kann zum Beispiel ein einziger Agent die Zahlen aus einem Word-Bericht lesen, daraus in PowerPoint Folien bauen und in Outlook einen Entwurf mit der Präsentation im Anhang hinterlassen.

## 🤝 Mitwirken

Issues und Pull Requests sind willkommen. Die Tests laufen ohne Outlook:

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` zeigt, was der Server in Ihrem Outlook sieht. Was an echtem Outlook gemessen wurde, Plattform für Plattform, steht in [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

Jeder Pull Request führt die Tests unter Windows (mit mcp 2.x und 1.x) und macOS aus und erhält ein KI-Code-Review. Ein Pull Request, der das Packaging ändert, baut außerdem die Offline-Pakete und startet jedes auf seiner eigenen Plattform.

Für ein Release setzen Sie die Version in `pyproject.toml` und `src/ms_outlook_mcp/__init__.py`, mergen und pushen ein Tag: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. Die Nachricht des Tags wird zu den Release Notes. Die Tests laufen erneut, dann geht das Paket auf PyPI, und ein GitHub-Release erhält die drei Offline-Pakete. `uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` baut ein Paket lokal.

## 📄 Lizenz

MIT: siehe [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 Danksagung

Struktur und Konventionen (Katalogmodus, das Offline-Paket, die Messnotizen) folgen [ppt-mcp](https://github.com/ykuwai/ppt-mcp) und [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) von [@ykuwai](https://github.com/ykuwai).
