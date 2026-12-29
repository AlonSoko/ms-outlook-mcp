<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <strong>Français (fr)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Votre propre Outlook, piloté par un agent IA sous Windows et macOS —<br>un serveur MCP avec <!--tools-->69<!--/tools--> outils pour la messagerie, le calendrier, les contacts, les tâches et les paramètres.</strong>
</p>

<p align="center">
  🧩 L'un des trois projets frères pour les applications Office : <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **Ce n'est pas un produit Microsoft.** ms-outlook-mcp est un projet indépendant et open source. Il n'est ni conçu, ni approuvé, ni parrainé, ni pris en charge par Microsoft, et n'a aucun lien avec Microsoft. Microsoft, Outlook, Microsoft 365 et Exchange sont des marques du groupe Microsoft ; elles ne figurent ici que pour désigner les logiciels avec lesquels ce projet fonctionne.

Un serveur MCP (Model Context Protocol) qui donne aux agents IA accès au programme Outlook ouvert sur votre ordinateur : Outlook classique sous Windows via son modèle objet COM, et Outlook hérité sous macOS via AppleScript. Il ne communique jamais lui-même avec Exchange, Microsoft 365 ni aucun serveur de messagerie, ne demande ni inscription d'application, ni clé d'API, ni consentement administrateur, et atteint exactement ce qu'atteint votre Outlook connecté : votre boîte aux lettres, les boîtes aux lettres partagées, les fichiers PST et le carnet d'adresses de l'organisation.

> **Statut :** La messagerie, le calendrier, les contacts, les tâches et les paramètres de la boîte aux lettres fonctionnent sur les deux plateformes ; lorsque l'Outlook d'une plateforme ne sait pas faire quelque chose, l'outil le signale.

## 🎬 Démo

Claude Code sur un Mac, pilotant la fenêtre Outlook à gauche (vitesse x2). Une seule requête : résumer les messages non lus et le rapport joint, rédiger les réponses, inscrire les réunions au calendrier, puis préparer une invitation pour chaque invité d'une feuille de calcul avec le publipostage d'Outlook. Rien n'est envoyé : tout finit dans Brouillons et dans le calendrier.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ Fonctionnalités principales

- **Brouillons par défaut** — Le serveur rédige des brouillons et n'envoie jamais rien, sauf si vous le lancez avec `OUTLOOK_MCP_ALLOW_SEND=1`. C'est vous qui relisez et envoyez depuis Outlook
- **Lit comme une personne** — Lire un message ne le marque jamais comme lu. Un fil complet est renvoyé du plus ancien au plus récent, depuis tous les dossiers, chaque message réduit au texte qu'il a ajouté
- **Pièces jointes lues sur place** — Les pièces jointes PDF, Word, Excel, PowerPoint, e-mail, HTML et texte sont lues sans être enregistrées ; les images sont renvoyées comme images
- **Écrit comme vous** — Votre signature sous le texte, les polices d'Outlook lui-même, et les paragraphes en hébreu ou en arabe mis de droite à gauche automatiquement. Un brouillon se modifie quelques mots à la fois, en conservant l'original cité
- **Publipostage** — Un brouillon personnalisé par ligne d'une liste, d'un fichier CSV ou d'un classeur Excel, avec un aperçu avant la création du moindre brouillon
- **Un calendrier qui planifie** — Disponibilités des personnes et des salles, et créneaux de réunion qui conviennent à tous, dans les heures de travail que vous définissez (y compris une semaine du dimanche au jeudi)
- **Modifications en masse sans risque** — Déplacer ou supprimer de nombreux messages montre d'abord ce qui partirait, et au-delà de 10 il faut confirmer le nombre. Les messages, les dossiers et les événements entiers ne sont jamais supprimés définitivement. Seule exception, sous Windows : les événements déjà dans Éléments supprimés, si vous lancez le serveur avec `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **Fonctionne hors ligne** — Chaque version comprend un paquet avec son propre Python pour les machines sans accès à Internet

## 📋 Prérequis

- Windows 10 ou 11 avec **Outlook classique** (« Outlook (classic) »), ou macOS avec **Outlook hérité** (Outlook > Legacy Outlook). La nouvelle application Outlook ne peut être pilotée par script sur aucune des deux plateformes
- **Sur Mac, une boîte aux lettres Microsoft 365 ne fonctionne que là où EWS est activé :** depuis octobre 2026, Microsoft désactive la connexion qu'utilise Outlook hérité pour Mac (EWS). Elle ne fonctionne que là où l'administrateur de l'organisation l'a laissée active, et prend fin pour tous en avril 2027 ([calendrier de Microsoft](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). Avec un serveur Exchange propre à l'organisation, il fonctionne jusqu'au 9 octobre 2029 ([page de Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). Une boîte personnelle Outlook.com se connectait encore en décembre 2026
- Outlook ouvert et connecté : le serveur s'y attache et ne le lance jamais
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (ou Python 3.10 ou ultérieur)

Sous macOS, le premier appel déclenche la demande d'autorisation d'automatisation du système : autorisez l'application sous laquelle tourne le serveur à contrôler Microsoft Outlook. Voir [Alertes de sécurité d'Outlook](#️-alertes-de-sécurité-doutlook).

## 🚀 Prise en main

Configuration standard — fonctionne dans Claude Desktop, Cursor, `.mcp.json` et la plupart des autres clients MCP :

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

Pour autoriser le serveur à envoyer du courrier, ajoutez `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` à côté de `args`.

### Claude Code

**Portée utilisateur** (disponible dans tous les projets)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**Portée projet** (enregistré dans `.mcp.json`, partagé avec votre équipe)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

Ou ajoutez-le à la main dans `~/.cursor/mcp.json` avec la configuration standard ci-dessus.

### Claude Desktop

Modifiez `claude_desktop_config.json` avec la configuration standard ci-dessus. Il se trouve dans `%APPDATA%\Claude\` sous Windows et dans `~/Library/Application Support/Claude/` sous macOS.

### Codex

Modifiez `~/.codex/config.toml` :

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### Installé comme outil

```bash
uv tool install ms-outlook-mcp
```

Pointez ensuite le client vers la commande `ms-outlook-mcp`. `ms-outlook-mcp --check` affiche l'Outlook trouvé, ses comptes et ses magasins, ou la raison pour laquelle il ne peut pas joindre Outlook.

### Paquets hors ligne

Pour les machines sans accès à Internet, chaque [version](https://github.com/AlonSoko/ms-outlook-mcp/releases) comprend un paquet avec un Python portable et tout le nécessaire déjà installé, pour Windows x64, Windows sur ARM et macOS sur Apple silicon : `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Décompressez-le, lancez `check.cmd` (Windows) ou `check.command` (Mac), et pointez le client vers `run-ms-outlook-mcp.cmd` ou `run-ms-outlook-mcp.sh`. Son README.txt détaille les étapes.

### Depuis les sources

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

## 🛠️ Outils

| Domaine | Outils |
|---|---|
| Comptes et dossiers | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| Lire le courrier | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| Pièces jointes et fichiers | `read_attachment`, `save_attachment`, `save_message` |
| Écrire du courrier | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts` (publipostage) |
| Organiser | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, catégories |
| Calendrier | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| Planification | `get_free_busy`, `find_time`, `list_rooms` |
| Contacts | `find_people`, `get_person`, contacts (lister, lire, créer, modifier, supprimer) |
| Tâches | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| Paramètres | absence du bureau, règles, signatures |

Le nom de chaque outil commence par `outlook_`. La liste complète, avec le rôle de chacun et ses limites selon la plateforme, se trouve plus bas dans [Tous les outils](#-tous-les-outils).

## 💡 Exemples de requêtes

Décrivez simplement ce que vous voulez, en langage courant.

**Tri**

> *« Parcours mes messages non lus : résume chacun, lis le rapport joint et rédige des réponses quand il le faut. »*

**Un fil de discussion**

> *« Trouve le fil sur le déménagement des bureaux et dis-moi ce qui a été décidé et ce qui reste en suspens. »*

**Planification**

> *« Trouve une heure la semaine prochaine où Ana, Chen et moi sommes tous libres, avec une salle pour quatre, et mets-la dans mon calendrier. »*

**Publipostage**

> *« Prépare un brouillon d'invitation à notre atelier pour chaque invité de guests.xlsx, à l'heure de sa session. Montre-moi les trois premiers avant de les créer. »*

**Rangement**

> *« Déplace de ma Boîte de réception vers Archive toutes les newsletters de plus d'un mois. Montre-moi d'abord la liste. »*

**Absence**

> *« Active ma réponse d'absence du dimanche au jeudi de la semaine prochaine, et indique que Chen me remplace. »*

## 🔍 Fonctionnalités en détail

### 📬 Comptes et magasins

`outlook_get_status` indique les comptes et les magasins (stores) : boîtes aux lettres, boîtes aux lettres partagées et fichiers locaux. Le magasin est la première partie de chaque chemin de dossier, comme `Team Support/Inbox` ; un chemin sans magasin désigne le magasin par défaut, donc `Inbox` fonctionne. `Sent Items`, `Drafts`, `Deleted Items` et `Junk Email` trouvent ces dossiers dans une boîte aux lettres de n'importe quelle langue. Sur Mac, précisez le compte : celui par défaut peut être une autre boîte aux lettres que celle que vous attendez.

### ✍️ Brouillons, modifiés sur place

`outlook_create_draft`, `outlook_reply` et `outlook_forward` acceptent du texte brut (lignes vides entre les paragraphes) ou du HTML. `signature` place la vôtre sous le texte (« default », ou un nom renvoyé par `outlook_list_signatures`). Quand vous demandez des modifications, `outlook_update_draft` modifie le même brouillon : `edits` pour quelques mots (la mise en forme est conservée), `body` pour réécrire votre texte. Dans les deux cas, l'original cité et la signature sont conservés. Sous Windows, les brouillons peuvent aussi porter une remise différée, des accusés de lecture et de remise, et un niveau de confidentialité. `from_mailbox` écrit au nom d'une boîte aux lettres partagée, ou de quelqu'un qui vous y a autorisé ; sous Windows, le brouillon d'une réponse à un message d'une boîte partagée a cette boîte comme expéditeur, sauf demande contraire.

### 🧵 Conversations

`outlook_get_conversation` rassemble un fil complet depuis tous les dossiers, Boîte de réception comme Éléments envoyés, du plus ancien au plus récent, et réduit chaque message au texte qu'il a ajouté. C'est ce dont un agent a besoin pour résumer un fil ou y répondre sans relire chaque citation.

### 📎 Pièces jointes

`outlook_read_attachment` lit une pièce jointe là où elle se trouve : le texte d'un fichier PDF, Word, Excel, PowerPoint, e-mail (.eml ; .msg et éléments Outlook joints sous Windows), HTML, RTF ou texte, par morceaux s'il est long. Une image (PNG, JPEG, GIF, WebP jusqu'à 3,7 Mo) est renvoyée comme une image que le modèle peut voir. Les PDF numérisés n'ont pas de texte à lire, et les anciens fichiers .doc/.xls/.ppt sont refusés.

### 📨 Publipostage

`outlook_create_drafts` crée un brouillon par ligne d'une liste (des lignes, un fichier CSV ou un classeur Excel), avec des espaces réservés `{{column}}` dans l'objet et le texte, et des pièces jointes propres à chaque ligne. Chaque ligne est vérifiée avant la création du moindre brouillon, et `preview` montre les trois premiers sans les créer.

### 🗓️ Calendrier et planification

Les événements d'une période (chaque occurrence séparément), le calendrier d'une boîte aux lettres partagée ou celui d'un collègue, les réponses des participants. `outlook_find_time` propose des créneaux où tout le monde est libre, avec participants obligatoires et facultatifs, un choix de salles, des heures et jours de travail, et le temps provisoire compté comme occupé ou libre. Une occurrence d'une série peut être modifiée ou supprimée seule. Sous Windows, les réunions se créent, s'envoient, se mettent à jour et s'annulent.

### 🧹 Modifications en masse, en toute sécurité

Marquer comme lu, signaler, catégoriser, déplacer et supprimer acceptent jusqu'à 100 messages par appel et répondent message par message. Déplacer et supprimer acceptent `dry_run` pour lister ce qu'est chaque id sans rien modifier, et au-delà de 10 à la fois il faut `confirmed_count`, le nombre que l'utilisateur a accepté après avoir vu la liste. Supprimer déplace vers Éléments supprimés et refuse ce qui s'y trouve déjà, car ce serait définitif.

## ⚙️ Paramètres

Variables d'environnement du serveur :

| Variable | Rôle |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | Autorise le serveur à envoyer du courrier, des invitations à des réunions, des mises à jour, des annulations et des réponses. Désactivé par défaut : le serveur crée alors des brouillons et enregistre les réunions, et c'est vous qui les envoyez depuis Outlook. |
| `OUTLOOK_TOOL_MODE=full` | Liste chaque outil individuellement au lieu des trois outils du catalogue. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | Nombre de messages qu'un déplacement ou une suppression peut traiter avant d'exiger `confirmed_count`. 0 demande à chaque fois. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows : permet à `outlook_delete_event` avec `permanent` de retirer un événement d’Éléments supprimés. Désactivé par défaut : rien n'est supprimé définitivement. |

### La liste des outils : mode catalogue

Un client envoie, avec chaque requête, la description de chaque outil qu'il liste. Par défaut, le serveur liste trois outils, et le modèle accède aux autres par leur intermédiaire :

| Outil | Rôle |
|---|---|
| `outlook_describe` | Sans noms, la liste des outils qui fonctionnent sur votre plateforme, une ligne chacun. Avec des noms, leur description complète et leurs arguments. |
| `outlook_run` | Exécute un outil : `{"tool": "outlook_list_messages", "params": {...}}`. |
| `outlook_run_steps` | En exécute plusieurs dans l'ordre, en un seul appel. |

Les outils eux-mêmes sont identiques. Ce que le mode catalogue sacrifie, c'est le contrôle outil par outil dans le client : approuver ou bloquer un outil par son nom s'applique aux trois outils ci-dessus plutôt qu'à chacun. Un client qui en dépend définit `OUTLOOK_TOOL_MODE=full`.

### 🔒 Sécurité

Le serveur s'exécute sur votre ordinateur avec vos droits et dialogue avec un seul client local via stdio ; il n'ouvre aucun port et n'émet aucune requête réseau de lui-même. Tout passe par l'Outlook que vous avez ouvert.

Une IA qui utilise ces outils peut lire votre courrier, votre calendrier et vos contacts, et rédiger des brouillons en votre nom. Le texte d'un message, d'une pièce jointe ou d'une page web peut tenter d'orienter l'IA : vérifiez donc ce qu'elle fait des messages de personnes que vous ne connaissez pas, laissez l'envoi désactivé si vous n'en avez pas besoin, et approuvez ses appels d'outils lorsque c'est important.

## 🛡️ Alertes de sécurité d'Outlook

Outlook protège son interface de script contre les programmes auxquels il ne fait pas confiance. Une alerte qu'il affiche bloque l'appel jusqu'à ce que quelqu'un y réponde : un appel qui en rencontre une attend donc et, au bout de 60 s, échoue avec « Outlook did not answer ». Répondez à l'alerte dans Outlook et réessayez. Une modification en attente (un nouvel événement, un message à envoyer) peut encore aboutir une fois que vous avez répondu ; le serveur ne la relance donc pas simplement : répéter l'appel peu après renvoie le résultat du premier.

**Windows (Outlook classique).** Outlook demande « A program is trying to access e-mail address information stored in Outlook » (ou « ...to send e-mail on your behalf ») lorsqu'un programme lit des adresses ou le carnet d'adresses, ou envoie un message. Il ne le fait que s'il ne considère pas l'ordinateur comme protégé : voir File > Options > Trust Center > Trust Center Settings > Programmatic Access. Les noms d'alertes et d'options de cette section sont ceux de l'Outlook anglais ; un Outlook en français affiche les mêmes éléments en français.

- **État de l'antivirus « Valid »** (le cas habituel avec un Microsoft Defender à jour ou un antivirus géré) : aucune alerte.
- **Sinon**, vous pouvez répondre « Allow access for » jusqu'à 10 minutes à chaque fois.
- **Pour supprimer les alertes, lancez le script :** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), avec [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) dans le même dossier (les deux sont dans le paquet hors ligne Windows). Il indique ce qu'il va régler, demande confirmation, puis Windows demande un administrateur. Quittez ensuite Outlook et rouvrez-le. Outlook demande toujours avant qu'un programme envoie ; `-Send` approuve cela aussi. `-Status` montre ce qui est réglé et `-Undo` l'annule.
- **Ou à la main, par stratégie de groupe** (`gpedit.msc`) : sous User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings, réglez « Outlook Security Mode » sur « Use Outlook Security Group Policy » et, dans son dossier Programmatic Security, réglez « Configure Outlook object model prompt when reading address information », « ...when accessing an address book » et « ...when executing Save As » sur « Automatically Approve ». Ces réglages n'agissent qu'en tant que stratégies utilisateur, et seulement si le mode de sécurité est défini. Programmatic Access peut aussi être réglé sur « Never warn me about suspicious activity » (modifiable uniquement quand Outlook est lancé en tant qu'administrateur), ce qui supprime aussi l'alerte à l'envoi.
- **Avant de le faire :** tout programme que vous lancez pourra alors lire votre courrier et votre carnet d'adresses via Outlook sans demander, et avec le mode de sécurité défini, Outlook prend aussi dans la stratégie ses autres réglages de sécurité, comme les pièces jointes bloquées. Sur un ordinateur professionnel, c'est au service informatique de décider : demandez-leur d'abord.

**macOS (Outlook hérité).**

- Au premier lancement du serveur, macOS demande si l'application sous laquelle il tourne (le terminal ou le client MCP) peut contrôler « Microsoft Outlook ». Autorisez-la ; cela peut être modifié plus tard dans Réglages Système > Confidentialité et sécurité > Automatisation.
- Le premier envoi par script amène Outlook à demander « A script is attempting to send a message... ». Répondez-y une fois en cochant « Don't show this again ».

## 🍎 Windows et macOS

Les outils, leurs arguments et leurs réponses sont les mêmes sur les deux plateformes. Outlook hérité pour Mac offre moins aux scripts qu'Outlook classique sous Windows ; ce qui suit est donc réservé à Windows. Sur Mac, un outil réservé à Windows n'est pas listé, et un argument qui l'est est refusé avec la raison :

- Créer, modifier ou annuler des réunions avec participants (le Mac répond aux invitations, gère ses propres rendez-vous et lit les disponibilités)
- Modifier la périodicité d'un événement ou la fin d'une série (le Mac crée des séries, et modifie ou supprime la série entière ou une seule occurrence ; sur une seule occurrence il ne garde ni catégories, ni pièces jointes, ni l'indication « privé » ; d'une réunion à laquelle vous êtes invité, il ne modifie que la série entière)
- Les événements supprimés : les lister, en remettre un dans un calendrier ou le retirer définitivement
- Le calendrier d'une autre personne par son nom ou son adresse (`owner`), et l'état `working_elsewhere`
- Les règles, la liste des salles, les destinataires récents d'Outlook, ainsi que la fonction, les téléphones, le responsable et les collaborateurs directs d'une personne
- La remise différée, les accusés et le niveau de confidentialité sur les brouillons, et la valeur « default » de `signature` (sur Mac, la signature se demande par son nom)
- Enregistrer un message en .msg (le Mac enregistre en .eml) et lire un fichier .msg joint
- Le pourcentage d'avancement d'une tâche (`percent_complete` ; le Mac ne distingue que terminée ou non)
- Savoir quel événement ou quelle tâche est ouvert dans sa propre fenêtre (le Mac donne le titre de la fenêtre) et quelle réponse est en cours de rédaction dans le volet de lecture, et ouvrir une seule occurrence d'une série (le Mac ouvre la série)

L'absence du bureau fonctionne sur Mac ; Outlook classique sous Windows n'offre aux scripts aucun moyen fiable d'y accéder, et ses outils n'y sont donc pas listés. Sur Mac, les catégories et les signatures appartiennent à l'application, pas à un compte. La semaine de travail réglée dans Outlook n'y est lisible que si l'application sous laquelle tourne le serveur a l'accès complet au disque ; sans lui, `outlook_find_time` prend du lundi au vendredi, de 9 h à 17 h, et le signale.

## 📚 Tous les outils

<details>
<summary>Les <!--tools-->69<!--/tools--> outils, avec leurs limites selon la plateforme</summary>

- `outlook_get_status` : quel Outlook, ses comptes et ses magasins, la date du jour et la semaine de travail réglée dans Outlook
- `outlook_get_selection` : ce que l'utilisateur a sélectionné ou ouvert dans Outlook (« cet e-mail »)
- `outlook_open_item` : ouvre un message, un brouillon, un événement, un contact ou une tâche dans sa propre fenêtre d'Outlook
- `outlook_list_folders` : chemins et types des dossiers, nombres de messages sur demande ; sous Windows la liste est conservée deux minutes (`refresh` la reparcourt), car parcourir une boîte aux lettres partagée prend plusieurs secondes
- `outlook_list_messages` : les messages d'un dossier, du plus récent au plus ancien, par pages, chacun avec l'adresse de l'expéditeur, les premiers destinataires, le début du texte, son indicateur de suivi et si vous y avez répondu ou l'avez transféré
- `outlook_get_message` : un message complet (adresses, corps, pièces jointes, détails de réunion) ; le lire ne le marque pas comme lu
- `outlook_get_conversation` : le fil complet d'un message depuis tous les dossiers, du plus ancien au plus récent, chaque message réduit au texte qu'il a ajouté
- `outlook_search_messages` : par texte, objet, expéditeur, destinataire, dates, non lus, pièces jointes, catégorie, indicateur de suivi, importance ; par pages ; dans un dossier, ses sous-dossiers ou tout un magasin
- `outlook_list_unanswered` : les fils qui attendent une réponse, des autres ou de vous, et depuis combien de jours ; une réponse compte quel que soit son dossier, un message d'absence non ; les newsletters et les messages où vous êtes seulement en copie sont laissés de côté
- `outlook_save_attachment` : une pièce jointe vers un dossier de cet ordinateur
- `outlook_save_message` : un message complet vers un fichier : .msg (Windows), .eml (Mac), ou HTML, texte ou PDF avec ses lignes De/À/Objet
- `outlook_read_attachment` : une pièce jointe lue sur place, sans rien enregistrer
- `outlook_create_drafts` : publipostage, un brouillon par ligne d'une liste, d'un fichier CSV ou d'un classeur Excel
- `outlook_create_draft`, `outlook_reply`, `outlook_forward` : brouillons uniquement (sous Windows aussi : remise différée `send_at`, accusés de lecture et de remise, confidentialité). Un accusé de lecture n'est que demandé : qu'il revienne ou non dépend de l'Outlook du destinataire. La réponse montre l'adresse de chaque destinataire du brouillon et de qui il vient
- `outlook_update_draft` : modifie un brouillon non envoyé : objet, destinataires (toute la liste, ou une personne en plus ou en moins), importance, pièces jointes, et le corps, quelques mots à la fois ou en entier
- `outlook_send_draft` : envoie un brouillon, uniquement avec `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft` : supprime un brouillon non envoyé (vers Éléments supprimés)
- `outlook_list_events`, `outlook_get_event` : les événements d'un calendrier sur une période et un événement complet, avec les réponses des participants et le lien pour rejoindre une réunion en ligne (Teams, Zoom, Google Meet, Webex, GoTo)
- `outlook_list_calendars`, `outlook_search_events` : tous les calendriers des boîtes aux lettres ouvertes, et les événements trouvés par mots, objet, lieu ou catégorie dans chacun d'eux, chacun avec son calendrier
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event` : rendez-vous, uniques ou périodiques, et, sous Windows, réunions avec participants et salles ; une réunion est enregistrée, pas envoyée. Chaque occurrence a son propre id (`<series_id>@<time>`). Sous Windows, `recurrence` à la modification change la fin d'une série ou ses jours (« prolonge-la jusqu'en juin », « toutes les deux semaines », « le dernier jeudi du mois »), ou fait se répéter un événement unique ; les dates déplacées, modifiées ou supprimées le restent, ou la question est posée avant. Sur une réunion à laquelle vous êtes invité, seuls les catégories, le rappel, la disponibilité et l'indicateur privé de votre propre copie changent, et personne n'est prévenu. Sous Windows, chaque participant indique ce qu'il recouvre : une personne, une salle ou un groupe du carnet d'adresses (un groupe avec son nombre de membres), ou une adresse externe ; `address_book_only` refuse les participants absents du carnet d'adresses. Les événements portent aussi des fichiers : `attachments` à la création, `add_attachments` et `remove_attachments` à la modification, et `event` pour `outlook_read_attachment` et `outlook_save_attachment`. Une réunion à laquelle vous êtes invité quitte votre calendrier avec `outlook_delete_event` et `send_response` : false la retire sans rien envoyer à l'organisateur (Exchange peut quand même lui montrer votre refus), true la refuse et le lui dit.
- `outlook_list_deleted_events`, `outlook_restore_event` (Windows) : les événements d’Éléments supprimés, chacun avec le dossier où il se trouve, et l’un d’eux remis dans un calendrier. Avec `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`, `outlook_delete_event` avec `permanent` retire un événement d’Éléments supprimés, et seulement un événement qui s’y trouve déjà
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows) : envoient les invitations ou une mise à jour, ou annulent ; nécessitent `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting` : accepter, provisoire ou refuser ; prévenir l'organisateur nécessite `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy` : quand les personnes et les salles sont occupées, et quand toutes sont libres
- `outlook_find_time` : créneaux de réunion qui conviennent à tous, dans la semaine de travail réglée dans Outlook sauf si vous en donnez une autre
- `outlook_list_rooms` (Windows) : la liste des salles du carnet d'adresses, avec les places et l'emplacement de chacune ; `seats` ne donne que les salles pour ce nombre de personnes et, à part, celles dont la taille n'est pas connue
- `outlook_find_people`, `outlook_get_person` : les destinataires récents d'Outlook (Windows), le carnet d'adresses de l'organisation et vos contacts, sur n'importe quelle partie d'un nom ou d'une adresse (`match` pour les grands carnets) ; chaque résultat indique où il a été trouvé ; les coordonnées d'une personne (Windows), les membres d'un groupe (les deux)
- `outlook_resolve_recipient` : ce que l'utilisateur a saisi, ramené à une seule adresse comme le fait le champ À : d'abord les destinataires récents, puis les contacts, puis le carnet d'adresses, en indiquant lequel a répondu
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact` : vos propres contacts
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages` : jusqu'à 100 messages par appel, avec une réponse par message. Pour un déplacement ou une suppression, elle dit aussi de quel dossier venait chaque message, pour pouvoir l'y remettre
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category` : sur Mac, un renommage ou une suppression s'applique aussi aux messages ; sous Windows, les messages gardent l'ancien nom
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder` : les dossiers de courrier que vous avez créés ; les dossiers propres à Outlook sont refusés
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac) : absence du bureau activée ou non, planification, réponses internes et externes
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule` (Windows) : règles pour le courrier entrant
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task` (marque aussi comme terminée), `outlook_delete_task`

</details>

## 🧩 Projets frères

Outlook MCP est l'un des trois projets frères qui donnent aux agents IA accès aux applications Office ouvertes sur votre propre ordinateur. Ils sont conçus de la même façon : chacun pilote la véritable application ouverte sur votre bureau (via COM sous Windows et Apple Events sous macOS), fonctionne sur les deux plateformes et présente ses outils en mode catalogue. Utilisez-les ensemble pour toute la suite Office :

| Projet | Application | Installation | Mainteneur |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (ce projet) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Par exemple, un même agent peut lire les chiffres d'un rapport Word, en faire des diapositives dans PowerPoint et laisser dans Outlook un brouillon avec la présentation en pièce jointe.

## 🤝 Contribuer

Les issues et les pull requests sont les bienvenues. Les tests s'exécutent sans Outlook :

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` affiche ce que le serveur voit dans votre Outlook. Ce qui a été mesuré sur un véritable Outlook, plateforme par plateforme, se trouve dans [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

Chaque pull request lance les tests sous Windows (avec mcp 2.x et 1.x) et macOS, et reçoit une revue de code par IA. Une pull request qui modifie le packaging construit aussi les paquets hors ligne et lance chacun sur sa propre plateforme.

Pour publier une version, indiquez le numéro de version dans `pyproject.toml` et `src/ms_outlook_mcp/__init__.py`, fusionnez, puis poussez un tag : `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. Le message du tag devient les notes de version. Les tests s'exécutent à nouveau, puis le paquet part sur PyPI et une release GitHub reçoit les trois paquets hors ligne. `uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` construit un paquet en local.

## 📄 Licence

MIT : voir [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 Remerciements

La structure et les conventions (le mode catalogue, le paquet hors ligne, les notes de mesures) reprennent celles de [ppt-mcp](https://github.com/ykuwai/ppt-mcp) et [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) de [@ykuwai](https://github.com/ykuwai).
