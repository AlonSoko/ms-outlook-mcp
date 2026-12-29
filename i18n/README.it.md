<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <strong>Italiano (it)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Il tuo Outlook, guidato da un agente di IA su Windows e macOS:<br>un server MCP con <!--tools-->69<!--/tools--> strumenti per posta, calendario, persone, attività e impostazioni.</strong>
</p>

<p align="center">
  🧩 Uno dei tre progetti gemelli per le app di Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **Non è un prodotto Microsoft.** ms-outlook-mcp è un progetto indipendente e open source. Non è realizzato, approvato, sponsorizzato né supportato da Microsoft, e non è in alcun modo affiliato a Microsoft. Microsoft, Outlook, Microsoft 365 ed Exchange sono marchi del gruppo di società Microsoft; compaiono qui solo per indicare il software con cui questo progetto lavora.

Un server MCP (Model Context Protocol) che mette a disposizione degli agenti di IA il programma Outlook aperto sul tuo computer: Outlook classico su Windows tramite il suo modello a oggetti COM, e Outlook legacy su macOS tramite AppleScript. Non comunica mai direttamente con Exchange, Microsoft 365 o altri server di posta, non richiede registrazioni di app, chiavi API né il consenso di un amministratore, e raggiunge esattamente ciò che raggiunge il tuo Outlook con l'accesso eseguito: la tua cassetta postale, le cassette postali condivise, i file PST e la rubrica dell'organizzazione.

> **Stato:** Posta, calendario, persone, attività e impostazioni della cassetta postale funzionano su entrambe le piattaforme; quando l'Outlook di una piattaforma non può fare qualcosa, lo strumento lo segnala.

## 🎬 Demo

Claude Code su un Mac, che guida la finestra di Outlook a sinistra (velocità 2x). Un solo prompt: riassumere la posta non letta e il report allegato, preparare le bozze delle risposte, inserire le riunioni nel calendario e poi creare un invito per ogni ospite di un foglio di calcolo con la stampa unione di Outlook. Non viene inviato nulla: tutto finisce in Bozze e nel calendario.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ Funzionalità principali

- **Bozze per impostazione predefinita**: il server scrive bozze e non invia mai nulla, a meno che tu non lo avvii con `OUTLOOK_MCP_ALLOW_SEND=1`. Sei tu a rileggerle e inviarle da Outlook
- **Legge come una persona**: leggere un messaggio non lo segna mai come letto. Un'intera conversazione arriva dalla più vecchia alla più recente, da tutte le cartelle, e ogni messaggio porta solo il testo che ha aggiunto
- **Allegati letti sul posto**: gli allegati PDF, Word, Excel, PowerPoint, di posta, HTML e di testo vengono letti senza salvarli; le immagini arrivano come immagini
- **Scrive come te**: la tua firma sotto il testo, i caratteri di Outlook e i paragrafi in ebraico o arabo impostati da destra a sinistra in automatico. Una bozza si modifica poche parole alla volta, mantenendo l'originale citato
- **Stampa unione**: una bozza personalizzata per ogni riga di un elenco, di un file CSV o di una cartella di lavoro Excel, con un'anteprima prima di creare qualsiasi bozza
- **Un calendario che pianifica**: disponibilità di persone e sale, e orari di riunione adatti a tutti, entro l'orario di lavoro che imposti (anche con una settimana da domenica a giovedì)
- **Modifiche in blocco sicure**: spostare o eliminare molti messaggi mostra prima cosa verrebbe coinvolto, e oltre i 10 richiede di confermarne il numero. Messaggi, cartelle ed eventi interi non vengono mai eliminati definitivamente. L'unica eccezione, su Windows: gli eventi già in Posta eliminata, se il server viene avviato con `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **Funziona offline**: ogni release include un pacchetto con il proprio Python per i computer senza accesso a Internet

## 📋 Requisiti

- Windows 10 o 11 con **Outlook classico** ("Outlook (classic)"), oppure macOS con **Outlook legacy** (Outlook > Legacy Outlook). La nuova app Outlook non è automatizzabile tramite script su nessuna delle due piattaforme
- **Su Mac, una cassetta postale di Microsoft 365 funziona solo dove EWS è attivo:** da ottobre 2026 Microsoft sta disattivando la connessione usata da Outlook legacy per Mac (EWS). Funziona solo dove l'amministratore dell'organizzazione l'ha lasciata attiva e termina per tutti ad aprile 2027 ([calendario di Microsoft](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). Con un server Exchange dell'organizzazione funziona fino al 9 ottobre 2029 ([pagina di Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). Una cassetta postale personale di Outlook.com si connetteva ancora a dicembre 2026
- Outlook aperto e con l'accesso eseguito: il server vi si collega e non lo avvia mai
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (oppure Python 3.10 o successivo)

Su macOS la prima chiamata fa comparire la richiesta di automazione del sistema: consenti all'app con cui viene eseguito il server di controllare Microsoft Outlook. Vedi [Avvisi di sicurezza di Outlook](#️-avvisi-di-sicurezza-di-outlook).

## 🚀 Per iniziare

Configurazione standard, valida per Claude Desktop, Cursor, `.mcp.json` e la maggior parte degli altri client MCP:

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

Per consentire al server di inviare posta, aggiungi `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` accanto ad `args`.

### Claude Code

**Ambito utente** (disponibile in tutti i progetti)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**Ambito progetto** (salvato in `.mcp.json`, condiviso con il tuo team)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

Oppure aggiungilo a mano in `~/.cursor/mcp.json` con la configurazione standard qui sopra.

### Claude Desktop

Modifica `claude_desktop_config.json` con la configurazione standard qui sopra. Si trova in `%APPDATA%\Claude\` su Windows e in `~/Library/Application Support/Claude/` su macOS.

### Codex

Modifica `~/.codex/config.toml`:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### Installato come tool

```bash
uv tool install ms-outlook-mcp
```

Poi indica al client il comando `ms-outlook-mcp`. `ms-outlook-mcp --check` mostra quale Outlook ha trovato, i suoi account e archivi, oppure perché non riesce a raggiungere Outlook.

### Pacchetti offline

Per i computer senza accesso a Internet, ogni [release](https://github.com/AlonSoko/ms-outlook-mcp/releases) include un pacchetto con un Python portatile e tutto già installato, per Windows x64, Windows on ARM e macOS su Apple silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Estrailo, esegui `check.cmd` (Windows) o `check.command` (Mac) e indica al client `run-ms-outlook-mcp.cmd` o `run-ms-outlook-mcp.sh`. Il suo README.txt descrive i passaggi.

### Dal codice sorgente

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

## 🛠️ Strumenti

| Area | Strumenti |
|---|---|
| Account e cartelle | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| Lettura della posta | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| Allegati e file | `read_attachment`, `save_attachment`, `save_message` |
| Scrittura della posta | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts` (stampa unione) |
| Organizzazione | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, categorie |
| Calendario | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| Pianificazione | `get_free_busy`, `find_time`, `list_rooms` |
| Persone | `find_people`, `get_person`, contatti (elenco, lettura, creazione, modifica, eliminazione) |
| Attività | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| Impostazioni | fuori sede, regole, firme |

Il nome di ogni strumento inizia con `outlook_`. L'elenco completo, con cosa fa ciascuno e i suoi limiti per piattaforma, si trova più sotto in [Tutti gli strumenti](#-tutti-gli-strumenti).

## 💡 Esempi di prompt

Basta descrivere ciò che vuoi con parole tue.

**Smistamento**

> *"Passa in rassegna la mia posta non letta: riassumi ogni messaggio, leggi il report allegato e prepara una bozza di risposta dove serve."*

**Una conversazione**

> *"Trova la conversazione sul trasloco dell'ufficio e dimmi cosa è stato deciso e cosa è ancora in sospeso."*

**Pianificazione**

> *"Trova un'ora la settimana prossima in cui Ana, Chen e io siamo tutti liberi, con una sala per quattro, e inseriscila nel mio calendario."*

**Stampa unione**

> *"Crea una bozza di invito al nostro workshop per ogni ospite in guests.xlsx, all'orario della sua sessione. Mostrami le prime tre prima di crearle."*

**Fare ordine**

> *"Sposta da Posta in arrivo ad Archivio tutte le newsletter più vecchie di un mese. Mostrami prima l'elenco."*

**Fuori ufficio**

> *"Attiva la mia risposta automatica di fuori sede da domenica a giovedì della settimana prossima, e scrivi che mi sostituisce Chen."*

## 🔍 Funzionalità in dettaglio

### 📬 Account e archivi

`outlook_get_status` elenca gli account e gli archivi: cassette postali, cassette postali condivise e file locali. Un archivio è la prima parte di ogni percorso di cartella, come `Team Support/Inbox`; un percorso senza archivio si riferisce all'archivio predefinito, quindi `Inbox` funziona. `Sent Items`, `Drafts`, `Deleted Items` e `Junk Email` trovano queste cartelle in una cassetta postale di qualsiasi lingua. Sul Mac, indica l'account: quello predefinito potrebbe essere una cassetta postale diversa da quella che ti aspetti.

### ✍️ Bozze, modificate sul posto

`outlook_create_draft`, `outlook_reply` e `outlook_forward` accettano testo semplice (con righe vuote tra i paragrafi) oppure HTML. `signature` aggiunge la tua firma sotto il testo ("default", o un nome restituito da `outlook_list_signatures`). Quando chiedi delle modifiche, `outlook_update_draft` modifica la stessa bozza: `edits` per poche parole (la formattazione resta), `body` per riscrivere il tuo testo. In entrambi i casi l'originale citato e la firma restano. Su Windows, le bozze possono avere anche il recapito ritardato, le conferme di lettura e di recapito e il livello di riservatezza. `from_mailbox` scrive per conto di una cassetta postale condivisa, o di qualcuno che ti ha dato il permesso; su Windows la bozza di una risposta a un messaggio in una cassetta condivisa ha quella cassetta come mittente, se non chiedi altro.

### 🧵 Conversazioni

`outlook_get_conversation` riunisce un'intera conversazione da tutte le cartelle, sia Posta in arrivo sia Posta inviata, dalla più vecchia alla più recente, e riduce ogni messaggio al testo che ha aggiunto. È ciò che serve a un agente per riassumere o rispondere a una conversazione senza rileggere ogni citazione.

### 📎 Allegati

`outlook_read_attachment` legge un allegato dove si trova: il testo di un file PDF, Word, Excel, PowerPoint, di posta (.eml; .msg ed elementi di Outlook allegati su Windows), HTML, RTF o di testo, a blocchi quando è lungo. Un'immagine (PNG, JPEG, GIF, WebP fino a 3,7 MB) arriva come immagine che il modello può vedere. I PDF scansionati non hanno testo da leggere, e i vecchi file .doc/.xls/.ppt vengono rifiutati.

### 📨 Stampa unione

`outlook_create_drafts` crea una bozza per ogni riga di un elenco (righe, un file CSV o una cartella di lavoro Excel), con segnaposto `{{column}}` nell'oggetto e nel testo e allegati per riga. Ogni riga viene verificata prima di creare qualsiasi bozza, e `preview` mostra le prime tre senza crearle.

### 🗓️ Calendario e pianificazione

Eventi in un intervallo (ogni occorrenza separatamente), il calendario di una cassetta postale condivisa o di un collega, le risposte dei partecipanti. `outlook_find_time` suggerisce orari in cui tutti sono liberi, con partecipanti obbligatori e facoltativi, una scelta di sale, orari e giorni lavorativi, e il tempo provvisorio considerato occupato o libero. Una singola occorrenza di una serie si può modificare o eliminare da sola. Su Windows le riunioni si creano, si inviano, si aggiornano e si annullano.

### 🧹 Modifiche in blocco, in sicurezza

Segnare come letto, contrassegnare, categorizzare, spostare ed eliminare accettano fino a 100 messaggi per chiamata e rispondono messaggio per messaggio. Spostare ed eliminare accettano `dry_run` per elencare a cosa corrisponde ogni id senza cambiare nulla, e oltre 10 messaggi alla volta richiedono `confirmed_count`, il numero che l'utente ha approvato dopo aver visto l'elenco. L'eliminazione sposta in Posta eliminata e rifiuta ciò che vi si trova già, perché sarebbe definitiva.

## ⚙️ Impostazioni

Variabili d'ambiente del server:

| Variabile | Cosa fa |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | Consente al server di inviare posta, inviti a riunioni, aggiornamenti, annullamenti e risposte. Disattivata per impostazione predefinita: il server allora crea bozze e salva le riunioni, e sei tu a inviarle da Outlook. |
| `OUTLOOK_TOOL_MODE=full` | Elenca ogni strumento singolarmente invece dei tre strumenti del catalogo. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | Quanti messaggi può coinvolgere un singolo spostamento o eliminazione prima di richiedere `confirmed_count`. 0 chiede conferma ogni volta. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: consente a `outlook_delete_event` con `permanent` di togliere un evento da Posta eliminata. Disattivato per impostazione predefinita: nulla viene eliminato definitivamente. |

### L'elenco degli strumenti: modalità catalogo

Un client invia la descrizione di ogni strumento che elenca a ogni richiesta. Per impostazione predefinita il server elenca tre strumenti, e il modello raggiunge tutti gli altri attraverso di essi:

| Strumento | Cosa fa |
|---|---|
| `outlook_describe` | Senza nomi, l'elenco degli strumenti che funzionano sulla tua piattaforma, una riga ciascuno. Con dei nomi, la loro descrizione completa e i loro argomenti. |
| `outlook_run` | Esegue uno strumento: `{"tool": "outlook_list_messages", "params": {...}}`. |
| `outlook_run_steps` | Ne esegue diversi in ordine, in una sola chiamata. |

Gli strumenti in sé sono gli stessi. Ciò a cui la modalità catalogo rinuncia è il controllo per singolo strumento nel client: approvare o bloccare uno strumento per nome vale per i tre strumenti qui sopra anziché per ciascuno. Un client che si basa su questo imposta `OUTLOOK_TOOL_MODE=full`.

### 🔒 Sicurezza

Il server gira sul tuo computer con i tuoi permessi e comunica con un unico client locale tramite stdio; non apre porte e non effettua richieste di rete per conto proprio. Tutto passa attraverso l'Outlook che hai aperto.

Un'IA che usa questi strumenti può leggere la tua posta, il tuo calendario e i tuoi contatti, e scrivere bozze a tuo nome. Il testo contenuto in un messaggio, in un allegato o in una pagina web può tentare di manovrare l'IA: controlla quindi cosa fa con la posta di persone che non conosci, tieni l'invio disattivato se non ti serve e approva le sue chiamate agli strumenti quando conta.

## 🛡️ Avvisi di sicurezza di Outlook

Outlook protegge la propria automazione dai programmi di cui non si fida. Un avviso che mostra blocca la chiamata finché qualcuno non risponde, quindi una chiamata che ne incontra uno resta in attesa e, dopo 60 s, fallisce con "Outlook did not answer". Rispondi all'avviso in Outlook e riprova. Una modifica in attesa (un nuovo evento, un'e-mail da inviare) può ancora andare a buon fine dopo la risposta, quindi il server non la esegue semplicemente di nuovo: ripetendo la chiamata poco dopo si ottiene l'esito della prima.

**Windows (Outlook classico).** Outlook chiede "A program is trying to access e-mail address information stored in Outlook" (oppure "...to send e-mail on your behalf") quando un programma legge indirizzi o la rubrica, oppure invia. Lo fa solo quando non considera il computer protetto: vedi File > Options > Trust Center > Trust Center Settings > Programmatic Access. I nomi di avvisi e opzioni in questa sezione sono quelli di Outlook in inglese; un Outlook in italiano mostra gli stessi elementi in italiano.

- **Stato dell'antivirus "Valid"** (il caso tipico con un Microsoft Defender aggiornato o un antivirus gestito): nessun avviso.
- **Altrimenti** puoi rispondere "Allow access for" fino a 10 minuti ogni volta.
- **Per eliminare gli avvisi, esegui lo script:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), con [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) nella stessa cartella (sono entrambi nel pacchetto offline per Windows). Dice che cosa imposterà, chiede conferma e fa chiedere a Windows un amministratore. Poi esci da Outlook e riaprilo. Outlook chiede ancora prima che un programma invii; `-Send` approva anche questo. `-Status` mostra che cosa è impostato e `-Undo` lo annulla.
- **Oppure a mano, con i Criteri di gruppo** (`gpedit.msc`): in User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings, imposta "Outlook Security Mode" su "Use Outlook Security Group Policy" e, nella sua cartella Programmatic Security, imposta "Configure Outlook object model prompt when reading address information", "...when accessing an address book" e "...when executing Save As" su "Automatically Approve". Funzionano solo come criteri utente e solo con la modalità di sicurezza impostata. Programmatic Access si può anche impostare su "Never warn me about suspicious activity" (modificabile solo quando Outlook è eseguito come amministratore), che elimina anche l'avviso all'invio.
- **Prima di farlo:** qualsiasi programma che esegui potrà leggere la tua posta e la tua rubrica tramite Outlook senza chiedere, e con la modalità di sicurezza impostata Outlook prende dai criteri anche le altre impostazioni di sicurezza, come gli allegati bloccati. Su un computer di lavoro la decisione spetta all'IT: chiedi prima a loro.

**macOS (Outlook legacy).**

- La prima volta che il server viene eseguito, macOS chiede se l'app con cui gira (il terminale o il client MCP) può controllare "Microsoft Outlook". Consentilo; puoi cambiarlo in seguito in Impostazioni di Sistema > Privacy e sicurezza > Automazione.
- Il primo invio tramite script fa sì che Outlook chieda "A script is attempting to send a message...". Rispondi una sola volta con l'opzione "Don't show this again" selezionata.

## 🍎 Windows e macOS

Gli strumenti, i loro argomenti e le loro risposte sono gli stessi su entrambe le piattaforme. Outlook legacy per Mac offre agli script meno possibilità di Outlook classico su Windows, quindi le funzioni seguenti sono solo per Windows. Sul Mac uno strumento solo per Windows non è elencato, e un argomento solo per Windows viene rifiutato spiegando il motivo:

- Creare, modificare o annullare riunioni con partecipanti (il Mac risponde agli inviti, gestisce i propri appuntamenti e legge la disponibilità)
- Modificare come si ripete un evento o quando finisce una serie (il Mac crea serie, e modifica o elimina l'intera serie o una singola occorrenza; su una singola occorrenza non conserva categorie, allegati né l'indicazione di privato; di una riunione a cui sei stato invitato modifica solo l'intera serie)
- Gli eventi eliminati: elencarli, rimetterne uno in un calendario o toglierlo per sempre
- Il calendario di un'altra persona dal nome o dall'indirizzo (`owner`), e lo stato `working_elsewhere`
- Le regole, l'elenco delle sale, i destinatari recenti di Outlook, e la qualifica, i numeri di telefono, il responsabile e i collaboratori diretti di una persona
- Il recapito ritardato, le conferme e il livello di riservatezza nelle bozze, e il valore "default" di `signature` (sul Mac la firma si indica per nome)
- Salvare un messaggio come .msg (il Mac salva .eml) e leggere un file .msg allegato
- La percentuale di completamento di un'attività (`percent_complete`; il Mac distingue solo completata o no)
- Sapere quale evento o attività è aperto in una finestra propria (il Mac dà il titolo della finestra) e quale risposta si sta scrivendo nel riquadro di lettura, e aprire una singola occorrenza di una serie (il Mac apre la serie)

Il fuori sede funziona sul Mac; Outlook classico su Windows non offre agli script alcun modo funzionante per gestirlo, quindi lì i suoi strumenti non sono elencati. Sul Mac, categorie e firme appartengono all'app, non a un singolo account. La settimana lavorativa impostata in Outlook si può leggere lì solo se l'app sotto cui gira il server ha l'accesso completo al disco; senza, `outlook_find_time` usa dal lunedì al venerdì, dalle 9:00 alle 17:00, e lo segnala.

## 📚 Tutti gli strumenti

<details>
<summary>Tutti i <!--tools-->69<!--/tools--> strumenti, con i loro limiti per piattaforma</summary>

- `outlook_get_status`: quale Outlook, i suoi account e archivi, la data di oggi e la settimana lavorativa impostata in Outlook
- `outlook_get_selection`: ciò che l'utente ha selezionato o aperto in Outlook ("questa email")
- `outlook_open_item`: apre un messaggio, una bozza, un evento, un contatto o un'attività in una finestra propria di Outlook
- `outlook_list_folders`: percorsi e tipi di cartelle, con i conteggi su richiesta; su Windows l'elenco viene conservato per due minuti (`refresh` lo ripercorre), perché percorrere una cassetta postale condivisa richiede alcuni secondi
- `outlook_list_messages`: i messaggi di una cartella, dal più recente, a pagine, ciascuno con l'indirizzo del mittente, i primi destinatari, l'inizio del testo, il contrassegno e se hai risposto o inoltrato
- `outlook_get_message`: un messaggio completo (indirizzi, corpo, allegati, dettagli della riunione); leggerlo non lo segna come letto
- `outlook_get_conversation`: l'intera conversazione di un messaggio da tutte le cartelle, dalla più vecchia, ogni messaggio solo con il testo che ha aggiunto
- `outlook_search_messages`: per testo, oggetto, mittente, destinatario, date, non letti, allegati, categoria, contrassegno, priorità; a pagine; in una cartella, nelle sue sottocartelle o in un intero archivio
- `outlook_list_unanswered`: le conversazioni che aspettano una risposta, dagli altri o da te, e da quanti giorni; una risposta conta in qualsiasi cartella, una risposta automatica di fuori sede no; sono escluse le newsletter e i messaggi in cui sei solo in copia
- `outlook_save_attachment`: un allegato in una cartella di questo computer
- `outlook_save_message`: un intero messaggio in un file: .msg (Windows), .eml (Mac), oppure HTML, testo o PDF con le righe Da/A/Oggetto
- `outlook_read_attachment`: un allegato letto sul posto, senza salvare nulla
- `outlook_create_drafts`: stampa unione, una bozza per ogni riga di un elenco, di un file CSV o di una cartella di lavoro Excel
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: solo bozze (su Windows anche: recapito ritardato `send_at`, conferme di lettura e di recapito, riservatezza). Una conferma di lettura viene solo richiesta: se arriverà dipende dall'Outlook del destinatario. La risposta mostra l'indirizzo di tutti i destinatari della bozza e da chi parte
- `outlook_update_draft`: modifica una bozza non inviata: oggetto, destinatari (l'elenco intero, o una persona in più o in meno), priorità, allegati e il corpo, poche parole alla volta o per intero
- `outlook_send_draft`: invia una bozza, solo con `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: elimina una bozza non inviata (in Posta eliminata)
- `outlook_list_events`, `outlook_get_event`: gli eventi di un calendario in un intervallo di tempo e un singolo evento completo, con le risposte dei partecipanti e il link per partecipare a una riunione online (Teams, Zoom, Google Meet, Webex, GoTo)
- `outlook_list_calendars`, `outlook_search_events`: tutti i calendari delle cassette postali aperte, e gli eventi cercati per parole, oggetto, luogo o categoria in tutti, ciascuno con il suo calendario
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`: appuntamenti, singoli o ricorrenti, e, su Windows, riunioni con partecipanti e sale; una riunione viene salvata, non inviata. Ogni occorrenza ha il proprio id (`<series_id>@<time>`). Su Windows `recurrence` alla modifica cambia quando finisce una serie o in quali giorni cade («prolungala fino a giugno», «ogni due settimane», «l'ultimo giovedì del mese»), oppure fa ripetere un evento singolo; le date spostate, modificate o eliminate restano così, oppure lo chiede prima. In una riunione a cui sei stato invitato cambiano solo le categorie, il promemoria, lo stato («mostra come») e il contrassegno privato della tua copia, senza avvisare nessuno. Su Windows ogni partecipante indica cosa c'è dietro: una persona, una sala o un gruppo della rubrica (un gruppo con il numero dei suoi membri) oppure un indirizzo esterno; `address_book_only` rifiuta i partecipanti che la rubrica non contiene. Anche gli eventi portano file: `attachments` alla creazione, `add_attachments` e `remove_attachments` alla modifica, ed `event` su `outlook_read_attachment` e `outlook_save_attachment`. Una riunione a cui sei stato invitato esce dal tuo calendario con `outlook_delete_event` e `send_response`: false la toglie senza inviare nulla all'organizzatore (Exchange può comunque mostrargli il rifiuto), true la rifiuta e glielo comunica.
- `outlook_list_deleted_events`, `outlook_restore_event` (Windows): gli eventi in Posta eliminata, ognuno con la cartella in cui si trova, e uno di essi rimesso in un calendario. Con `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`, `outlook_delete_event` con `permanent` toglie un evento da Posta eliminata, e solo uno che è già lì
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows): inviano gli inviti o un aggiornamento, oppure annullano; richiedono `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: accetta, provvisorio o rifiuta; avvisare l'organizzatore richiede `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: quando persone e sale sono occupate, e quando sono tutte libere
- `outlook_find_time`: orari di riunione adatti a tutti, nella settimana lavorativa impostata in Outlook se non ne indichi un'altra
- `outlook_list_rooms` (Windows): l'elenco delle sale della rubrica, con i posti e la posizione di ciascuna; `seats` dà solo le sale per quel numero di persone e, a parte, quelle di cui non si conosce la capienza
- `outlook_find_people`, `outlook_get_person`: i destinatari recenti di Outlook (Windows), la rubrica dell'organizzazione e i tuoi contatti, su qualsiasi parte di un nome o di un indirizzo (`match` per le rubriche grandi); ogni risultato dice dove è stato trovato; i dati di una persona (Windows), i membri di un gruppo (entrambe)
- `outlook_resolve_recipient`: ciò che l'utente ha scritto, ridotto a un solo indirizzo come fa il campo A: prima i destinatari recenti, poi i contatti, poi la rubrica, indicando quale ha risposto
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact`: i tuoi contatti
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages`: fino a 100 messaggi per chiamata, con risposta messaggio per messaggio. Spostando ed eliminando, dice anche da quale cartella veniva ciascuno, così si può rimettere al suo posto
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category`: sul Mac una rinomina o un'eliminazione si riflette anche sui messaggi; su Windows i messaggi mantengono il vecchio nome
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`: cartelle di posta create da te; le cartelle di Outlook vengono rifiutate
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac): fuori sede attivato o disattivato, pianificazione, risposte all'interno e all'esterno dell'organizzazione
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule` (Windows): regole per la posta in arrivo
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task` (segna anche come completata), `outlook_delete_task`

</details>

## 🧩 Progetti gemelli

Outlook MCP è uno dei tre progetti gemelli che mettono a disposizione degli agenti di IA le app di Office aperte sul tuo computer. Sono costruiti allo stesso modo: ognuno guida l'app vera e propria aperta sul tuo desktop (tramite COM su Windows e Apple Events su macOS), funziona su entrambe le piattaforme ed elenca i propri strumenti in modalità catalogo. Usali insieme per l'intera suite Office:

| Progetto | App | Installazione | Manutentore |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (questo progetto) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Per esempio, un solo agente può leggere i dati di un report Word, costruirci delle slide in PowerPoint e lasciare in Outlook una bozza con la presentazione allegata.

## 🤝 Contribuire

Issue e pull request sono benvenute. I test girano senza Outlook:

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` mostra cosa vede il server nel tuo Outlook. Ciò che è stato misurato su Outlook reale, piattaforma per piattaforma, si trova in [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

Ogni pull request esegue i test su Windows (con mcp 2.x e 1.x) e macOS, e riceve una code review fatta dall'IA. Una pull request che modifica il packaging genera anche i pacchetti offline e avvia ciascuno sulla propria piattaforma.

Per pubblicare una release, imposta la versione in `pyproject.toml` e `src/ms_outlook_mcp/__init__.py`, fai il merge e pubblica un tag: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. Il messaggio del tag diventa le note di rilascio. I test vengono eseguiti di nuovo, poi il pacchetto va su PyPI e una release di GitHub riceve i tre pacchetti offline. `uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` genera un pacchetto in locale.

## 📄 Licenza

MIT: vedi [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 Riconoscimenti

La struttura e le convenzioni (la modalità catalogo, il pacchetto offline, le note sulle misurazioni) seguono [ppt-mcp](https://github.com/ykuwai/ppt-mcp) e [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) di [@ykuwai](https://github.com/ykuwai).
