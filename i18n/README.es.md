<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <strong>Español (es)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Tu propio Outlook, controlado por un agente de IA en Windows y macOS:<br>un servidor MCP con <!--tools-->69<!--/tools--> herramientas para el correo, el calendario, las personas, las tareas y la configuración.</strong>
</p>

<p align="center">
  🧩 Uno de los tres proyectos hermanos para las apps de Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **No es un producto de Microsoft.** ms-outlook-mcp es un proyecto independiente y de código abierto. No lo crea, respalda, patrocina ni da soporte Microsoft, y no tiene ninguna relación con Microsoft. Microsoft, Outlook, Microsoft 365 y Exchange son marcas comerciales del grupo de empresas Microsoft; aparecen aquí solo para nombrar el software con el que trabaja este proyecto.

Un servidor MCP (Model Context Protocol) que da a los agentes de IA el programa Outlook abierto en tu equipo: Outlook clásico en Windows mediante su modelo de objetos COM, y Outlook heredado en macOS mediante AppleScript. Nunca habla por su cuenta con Exchange, Microsoft 365 ni ningún servidor de correo, no necesita registrar ninguna aplicación, ni clave de API, ni consentimiento del administrador, y llega exactamente a lo que llega tu Outlook con la sesión iniciada: tu buzón, los buzones compartidos, los archivos PST y la libreta de direcciones de la organización.

> **Estado:** El correo, el calendario, las personas, las tareas y la configuración del buzón funcionan en las dos plataformas; cuando el Outlook de una plataforma no puede hacer algo, la herramienta lo dice.

## 🎬 Demostración

Claude Code en un Mac, controlando la ventana de Outlook de la izquierda (a 2x). Una sola instrucción: resumir el correo no leído y el informe adjunto, redactar las respuestas, poner las reuniones en el calendario y luego crear una invitación para cada invitado de una hoja de cálculo con la combinación de correspondencia de Outlook. No se envía nada: todo acaba en Borradores y en el calendario.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ Características principales

- **Borradores de forma predeterminada**: el servidor escribe borradores y nunca envía nada salvo que lo inicies con `OUTLOOK_MCP_ALLOW_SEND=1`. Tú los lees y los envías desde Outlook
- **Lee como una persona**: leer un mensaje nunca lo marca como leído. Un hilo completo llega del más antiguo al más reciente desde todas las carpetas, y cada mensaje solo con el texto que añadió
- **Adjuntos leídos donde están**: los adjuntos PDF, Word, Excel, PowerPoint, de correo, HTML y de texto se leen sin guardarlos; las imágenes llegan como imágenes
- **Escribe como tú**: tu firma debajo del texto, las propias fuentes de Outlook, y los párrafos en hebreo o árabe se ponen de derecha a izquierda solos. Un borrador se cambia unas pocas palabras cada vez, conservando el original citado
- **Combinación de correspondencia**: un borrador personal por cada fila de una lista, un archivo CSV o un libro de Excel, con una vista previa antes de crear ningún borrador
- **Un calendario que programa**: disponibilidad de personas y salas, y horarios de reunión que convienen a todos, dentro del horario laboral que definas (también con una semana de domingo a jueves)
- **Cambios masivos seguros**: mover o eliminar muchos mensajes muestra primero lo que se iría, y por encima de 10 requiere confirmar el número. Los mensajes, las carpetas y los eventos completos nunca se eliminan de forma definitiva. La única excepción, en Windows: eventos que ya están en Elementos eliminados, si inicias el servidor con `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **Funciona sin conexión**: cada versión incluye un paquete con su propio Python para equipos sin acceso a Internet

## 📋 Requisitos

- Windows 10 u 11 con **Outlook clásico** ("Outlook (classic)"), o macOS con **Outlook heredado** (Outlook > Legacy Outlook). La nueva app de Outlook no se puede controlar mediante scripts en ninguna de las dos plataformas
- **En un Mac, un buzón de Microsoft 365 solo funciona donde EWS está activado:** desde octubre de 2026, Microsoft está desactivando la conexión que usa el Outlook heredado para Mac (EWS). Solo funciona donde el administrador de la organización la mantiene activada, y termina para todos en abril de 2027 ([calendario de Microsoft](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). Con un servidor Exchange propio de la organización funciona hasta el 9 de octubre de 2029 ([página de Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). Un buzón personal de Outlook.com todavía se conectaba en diciembre de 2026
- Outlook abierto y con la sesión iniciada: el servidor se conecta a él y nunca lo inicia
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (o Python 3.10 o posterior)

En macOS, la primera llamada muestra el aviso de automatización del sistema: permite que la app bajo la que se ejecuta el servidor controle Microsoft Outlook. Consulta [Avisos de seguridad de Outlook](#️-avisos-de-seguridad-de-outlook).

## 🚀 Primeros pasos

Configuración estándar; funciona en Claude Desktop, Cursor, `.mcp.json` y la mayoría de los demás clientes MCP:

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

Para que el servidor pueda enviar correo, añade `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` junto a `args`.

### Claude Code

**Ámbito de usuario** (disponible en todos los proyectos)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**Ámbito de proyecto** (se guarda en `.mcp.json` y se comparte con tu equipo)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

O añádelo a mano en `~/.cursor/mcp.json` con la configuración estándar de arriba.

### Claude Desktop

Edita `claude_desktop_config.json` con la configuración estándar de arriba. Está en `%APPDATA%\Claude\` en Windows y en `~/Library/Application Support/Claude/` en macOS.

### Codex

Edita `~/.codex/config.toml`:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### Instalado como herramienta

```bash
uv tool install ms-outlook-mcp
```

Luego apunta el cliente al comando `ms-outlook-mcp`. `ms-outlook-mcp --check` muestra qué Outlook encontró, sus cuentas y almacenes, o por qué no puede llegar a Outlook.

### Paquetes sin conexión

Para equipos sin acceso a Internet, cada [versión](https://github.com/AlonSoko/ms-outlook-mcp/releases) incluye un paquete con un Python portátil y todo instalado, para Windows x64, Windows on ARM y macOS en Apple silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Extráelo, ejecuta `check.cmd` (Windows) o `check.command` (Mac), y apunta el cliente a `run-ms-outlook-mcp.cmd` o `run-ms-outlook-mcp.sh`. Su README.txt explica los pasos.

### Desde el código fuente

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

## 🛠️ Herramientas

| Área | Herramientas |
|---|---|
| Cuentas y carpetas | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| Leer correo | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| Adjuntos y archivos | `read_attachment`, `save_attachment`, `save_message` |
| Escribir correo | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts` (combinación de correspondencia) |
| Organizar | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, categorías |
| Calendario | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| Programación | `get_free_busy`, `find_time`, `list_rooms` |
| Personas | `find_people`, `get_person`, contactos (listar, obtener, crear, actualizar, eliminar) |
| Tareas | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| Configuración | fuera de la oficina, reglas, firmas |

El nombre de cada herramienta empieza por `outlook_`. La lista completa, con lo que hace cada una y sus límites por plataforma, está más abajo en [Todas las herramientas](#-todas-las-herramientas).

## 💡 Ejemplos de instrucciones

Describe lo que quieres con tus propias palabras.

**Clasificar**

> *"Revisa mi correo no leído: resume cada mensaje, lee el informe adjunto y redacta respuestas donde haga falta."*

**Un hilo**

> *"Busca el hilo sobre la mudanza de la oficina y dime qué se decidió y qué sigue pendiente."*

**Programar**

> *"Busca una hora la semana que viene en la que Ana, Chen y yo estemos libres, con una sala para cuatro, y ponla en mi calendario."*

**Combinación de correspondencia**

> *"Crea un borrador de invitación a nuestro taller para cada invitado de guests.xlsx, a la hora de su sesión. Enséñame los tres primeros antes de crearlos."*

**Ordenar**

> *"Mueve de mi Bandeja de entrada a Archivo todos los boletines de hace más de un mes. Enséñame primero la lista."*

**Ausente**

> *"Activa mi respuesta de fuera de la oficina de domingo a jueves de la semana que viene, y di que Chen me sustituye."*

## 🔍 Funciones en detalle

### 📬 Cuentas y almacenes

`outlook_get_status` nombra las cuentas y los almacenes: buzones, buzones compartidos y archivos locales. Un almacén es la primera parte de cada ruta de carpeta, como `Team Support/Inbox`; una ruta sin almacén se refiere al almacén predeterminado, así que `Inbox` funciona. `Sent Items`, `Drafts`, `Deleted Items` y `Junk Email` encuentran esas carpetas en un buzón de cualquier idioma. En el Mac, nombra la cuenta: la predeterminada puede ser un buzón distinto del que esperas.

### ✍️ Borradores, cambiados en su sitio

`outlook_create_draft`, `outlook_reply` y `outlook_forward` aceptan texto sin formato (con líneas en blanco entre párrafos) o HTML. `signature` pone tu firma debajo del texto ("default", o un nombre de `outlook_list_signatures`). Cuando pides cambios, `outlook_update_draft` cambia el mismo borrador: `edits` para unas pocas palabras (el formato se mantiene), `body` para reescribir tu texto. En ambos casos se mantienen el original citado y la firma. En Windows, los borradores también pueden llevar entrega retrasada, confirmaciones de lectura y de entrega, y confidencialidad. `from_mailbox` escribe en nombre de un buzón compartido o de alguien que te haya dado permiso; en Windows, el borrador de una respuesta a un mensaje de un buzón compartido tiene ese buzón como remitente, salvo que pidas otra cosa.

### 🧵 Conversaciones

`outlook_get_conversation` reúne un hilo completo desde todas las carpetas, tanto la Bandeja de entrada como Enviados, del más antiguo al más reciente, y reduce cada mensaje al texto que añadió. Es lo que necesita un agente para resumir o responder un hilo sin volver a leer cada cita.

### 📎 Adjuntos

`outlook_read_attachment` lee un adjunto donde está: el texto de un archivo PDF, Word, Excel, PowerPoint, de correo (.eml; .msg y elementos de Outlook adjuntos en Windows), HTML, RTF o de texto, por partes cuando es largo. Una imagen (PNG, JPEG, GIF, WebP de hasta 3,7 MB) llega como una imagen que el modelo puede ver. Los PDF escaneados no tienen texto que leer, y los archivos antiguos .doc/.xls/.ppt se rechazan.

### 📨 Combinación de correspondencia

`outlook_create_drafts` crea un borrador por cada fila de una lista (filas, un archivo CSV o un libro de Excel), con marcadores `{{column}}` en el asunto y el texto, y adjuntos por fila. Cada fila se comprueba antes de crear ningún borrador, y `preview` muestra los tres primeros sin crearlos.

### 🗓️ Calendario y programación

Eventos de un intervalo (cada repetición por separado), el calendario de un buzón compartido o el de un compañero, y las respuestas de los asistentes. `outlook_find_time` sugiere horarios en los que todos están libres, con asistentes obligatorios y opcionales, una selección de salas, horario y días laborables, y el tiempo provisional contado como ocupado o libre. Una repetición de una serie se puede cambiar o eliminar por separado. En Windows, las reuniones se crean, se envían, se actualizan y se cancelan.

### 🧹 Cambios masivos, con seguridad

Marcar como leído, marcar con marca, categorizar, mover y eliminar aceptan hasta 100 mensajes por llamada y responden mensaje por mensaje. Mover y eliminar aceptan `dry_run` para enumerar qué es cada id sin cambiar nada, y más de 10 a la vez requieren `confirmed_count`, el número que el usuario aceptó tras ver la lista. Eliminar mueve a Elementos eliminados y rechaza lo que ya está ahí, porque eso sería definitivo.

## ⚙️ Configuración

Variables de entorno del servidor:

| Variable | Qué hace |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | Permite que el servidor envíe correo, invitaciones a reuniones, actualizaciones, cancelaciones y respuestas. Desactivado de forma predeterminada: el servidor entonces crea borradores y guarda las reuniones, y tú las envías desde Outlook. |
| `OUTLOOK_TOOL_MODE=full` | Lista cada herramienta por separado en lugar de las tres herramientas del catálogo. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | Cuántos mensajes puede abarcar un movimiento o una eliminación antes de necesitar `confirmed_count`. 0 pregunta siempre. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: permite que `outlook_delete_event` con `permanent` quite un evento de Elementos eliminados. Desactivado por defecto: no se elimina nada de forma definitiva. |

### La lista de herramientas: modo catálogo

Un cliente envía la descripción de cada herramienta que lista con cada petición. De forma predeterminada, el servidor lista tres herramientas, y el modelo llega al resto a través de ellas:

| Herramienta | Qué hace |
|---|---|
| `outlook_describe` | Sin nombres, la lista de las herramientas que funcionan en tu plataforma, una línea por cada una. Con nombres, su descripción completa y sus argumentos. |
| `outlook_run` | Ejecuta una herramienta: `{"tool": "outlook_list_messages", "params": {...}}`. |
| `outlook_run_steps` | Ejecuta varias en orden, en una sola llamada. |

Las herramientas en sí son las mismas. Lo que se pierde en modo catálogo es el control por herramienta en el cliente: aprobar o bloquear una herramienta por su nombre se aplica a las tres herramientas de arriba y no a cada una. Un cliente que depende de eso define `OUTLOOK_TOOL_MODE=full`.

### 🔒 Seguridad

El servidor se ejecuta en tu equipo con tus permisos y habla con un único cliente local mediante stdio; no abre ningún puerto ni hace ninguna petición de red por su cuenta. Todo pasa por el Outlook que tienes abierto.

Una IA que usa estas herramientas puede leer tu correo, tu calendario y tus contactos, y escribir borradores en tu nombre. El texto dentro de un mensaje, un adjunto o una página web puede intentar dirigir a la IA, así que revisa lo que hace con el correo de personas que no conoces, mantén el envío desactivado salvo que lo necesites, y aprueba sus llamadas a herramientas cuando eso importe.

## 🛡️ Avisos de seguridad de Outlook

Outlook protege sus scripts frente a los programas en los que no confía. Un aviso que muestra bloquea la llamada hasta que alguien lo responde, así que una llamada que se topa con uno espera y, pasados 60 s, falla con "Outlook did not answer". Responde al aviso en Outlook y vuelve a intentarlo. Un cambio que estaba esperando (un evento nuevo, un correo por enviar) aún puede completarse cuando respondas, así que el servidor no lo ejecuta de nuevo sin más: si repites la llamada poco después, devuelve el resultado de la primera.

**Windows (Outlook clásico).** Outlook pregunta "A program is trying to access e-mail address information stored in Outlook" (o "...to send e-mail on your behalf") cuando un programa lee direcciones o la libreta de direcciones, o envía. Solo lo hace cuando no considera que el equipo esté protegido: consulta File > Options > Trust Center > Trust Center Settings > Programmatic Access. Los nombres de avisos y opciones de esta sección son los de Outlook en inglés; un Outlook en español muestra los mismos elementos en español.

- **Estado del antivirus "Valid"** (el caso habitual con un Microsoft Defender actual o un antivirus administrado): sin avisos.
- **Si no**, puedes responder "Allow access for" hasta 10 minutos cada vez.
- **Para quitar los avisos, ejecuta el script:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), con [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) en la misma carpeta (los dos vienen en el paquete sin conexión de Windows). Dice qué va a cambiar, pregunta y hace que Windows pida un administrador. Después, cierra Outlook y vuelve a abrirlo. Outlook sigue preguntando antes de que un programa envíe; `-Send` aprueba también eso. `-Status` muestra lo que está puesto y `-Undo` lo deshace.
- **O a mano, con la directiva de grupo** (`gpedit.msc`): en User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings, pon "Outlook Security Mode" en "Use Outlook Security Group Policy" y, en su carpeta Programmatic Security, pon "Configure Outlook object model prompt when reading address information", "...when accessing an address book" y "...when executing Save As" en "Automatically Approve". Solo funcionan como directivas de usuario y solo con el modo de seguridad puesto. Programmatic Access también se puede poner en "Never warn me about suspicious activity" (solo se puede cambiar cuando Outlook se ejecuta como administrador), lo que quita también el aviso al enviar.
- **Antes de hacerlo:** cualquier programa que ejecutes podrá leer tu correo y tu libreta de direcciones a través de Outlook sin preguntar, y con el modo de seguridad puesto Outlook toma también de la directiva sus otros ajustes de seguridad, como los adjuntos bloqueados. En un equipo de trabajo, esa decisión es de TI: pregúntales primero.

**macOS (Outlook heredado).**

- La primera vez que se ejecuta el servidor, macOS pregunta si la app bajo la que se ejecuta (la terminal o el cliente MCP) puede controlar "Microsoft Outlook". Permítelo; se puede cambiar más tarde en Ajustes del Sistema > Privacidad y seguridad > Automatización.
- El primer envío mediante script hace que Outlook pregunte "A script is attempting to send a message...". Respóndelo una vez con "Don't show this again" marcado.

## 🍎 Windows y macOS

Las herramientas, sus argumentos y sus respuestas son los mismos en las dos plataformas. Outlook heredado para Mac da a los scripts menos que Outlook clásico en Windows, así que esto es solo para Windows. En el Mac, una herramienta que es solo para Windows no aparece en la lista, y un argumento que lo es se rechaza explicando por qué:

- Crear, cambiar o cancelar reuniones con asistentes (el Mac responde a invitaciones, mantiene sus propias citas y lee la disponibilidad)
- Cambiar cómo se repite un evento o cuándo termina una serie (el Mac crea series, y cambia o elimina la serie entera o una sola repetición; en una sola repetición no guarda categorías, archivos adjuntos ni la marca de privado; de una reunión a la que te han invitado cambia solo la serie entera)
- Los eventos eliminados: verlos, devolver uno a un calendario o quitarlo del todo
- El calendario de otra persona por su nombre o dirección (`owner`), y el estado `working_elsewhere`
- Las reglas, la lista de salas, los destinatarios recientes de Outlook, y el cargo, los teléfonos, el jefe y los subordinados de una persona
- La entrega retrasada, las confirmaciones y la confidencialidad en los borradores, y el valor "default" de `signature` (en el Mac, la firma se pide por su nombre)
- Guardar un mensaje como .msg (el Mac guarda .eml) y leer un archivo .msg adjunto
- El porcentaje completado de una tarea (`percent_complete`; el Mac solo distingue completada o no)
- Saber qué evento o tarea está abierto en su propia ventana (el Mac da el título de la ventana) y qué respuesta se está escribiendo en el panel de lectura, y abrir una sola repetición de una serie (el Mac abre la serie)

La respuesta de fuera de la oficina funciona en el Mac; Outlook clásico en Windows no da a los scripts ninguna forma de llegar a ella que funcione, así que ahí sus herramientas no aparecen en la lista. En el Mac, las categorías y las firmas pertenecen a la app, no a una cuenta. La semana laboral configurada en Outlook solo se puede leer allí si la app desde la que se ejecuta el servidor tiene acceso total al disco; sin él, `outlook_find_time` usa de lunes a viernes, de 9:00 a 17:00, y lo dice.

## 📚 Todas las herramientas

<details>
<summary>Las <!--tools-->69<!--/tools--> herramientas, con sus límites por plataforma</summary>

- `outlook_get_status`: qué Outlook es, sus cuentas y sus almacenes, la fecha de hoy y la semana laboral configurada en Outlook
- `outlook_get_selection`: lo que el usuario tiene seleccionado o abierto en Outlook («este correo»)
- `outlook_open_item`: abre un mensaje, borrador, evento, contacto o tarea en su propia ventana de Outlook
- `outlook_list_folders`: rutas y tipos de carpetas, recuentos si se piden; en Windows la lista se conserva dos minutos (`refresh` la vuelve a recorrer), ya que recorrer un buzón compartido tarda segundos
- `outlook_list_messages`: los mensajes de una carpeta, del más reciente al más antiguo, por páginas, cada uno con la dirección del remitente, los primeros destinatarios, el comienzo del texto, su marca de seguimiento y si lo respondiste o reenviaste
- `outlook_get_message`: un mensaje completo (direcciones, cuerpo, adjuntos, detalles de la reunión); leerlo no lo marca como leído
- `outlook_get_conversation`: el hilo completo de un mensaje desde todas las carpetas, del más antiguo al más reciente, cada mensaje solo con el texto que añadió
- `outlook_search_messages`: por texto, asunto, remitente, destinatario, fechas, no leídos, adjuntos, categoría, marca de seguimiento, importancia; por páginas; en una carpeta, sus subcarpetas o un almacén entero
- `outlook_list_unanswered`: hilos que esperan una respuesta, de otros o de ti, y desde hace cuántos días; cuenta una respuesta en cualquier carpeta, pero no una respuesta automática de fuera de la oficina; se excluyen los boletines y los mensajes en los que solo estás en copia
- `outlook_save_attachment`: un adjunto a una carpeta de este equipo
- `outlook_save_message`: un mensaje completo a un archivo: .msg (Windows), .eml (Mac), o HTML, texto o PDF con sus líneas De/Para/Asunto
- `outlook_read_attachment`: un adjunto leído donde está, sin guardar nada
- `outlook_create_drafts`: combinación de correspondencia, un borrador por cada fila de una lista, un archivo CSV o un libro de Excel
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: solo borradores (Windows además: entrega retrasada `send_at`, confirmaciones de lectura y de entrega, confidencialidad). Una confirmación de lectura solo se solicita: que llegue o no depende del Outlook del destinatario. La respuesta muestra la dirección de todos los destinatarios del borrador y de quién es
- `outlook_update_draft`: cambia un borrador sin enviar: asunto, destinatarios (la lista entera, o una persona más o menos), importancia, adjuntos y el cuerpo, unas pocas palabras cada vez o entero
- `outlook_send_draft`: envía un borrador, solo con `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: elimina un borrador sin enviar (a Elementos eliminados)
- `outlook_list_events`, `outlook_get_event`: los eventos de un calendario en un intervalo de tiempo y un evento completo, con las respuestas de los asistentes y el enlace para unirse a una reunión en línea (Teams, Zoom, Google Meet, Webex, GoTo)
- `outlook_list_calendars`, `outlook_search_events`: todos los calendarios de los buzones abiertos, y eventos buscados por palabras, asunto, ubicación o categoría en todos ellos, cada uno con su calendario
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`: citas, únicas o periódicas, y, en Windows, reuniones con asistentes y salas; una reunión se guarda, no se envía. Cada repetición tiene su propio id (`<series_id>@<time>`). En Windows, `recurrence` al cambiar un evento cambia cuándo termina una serie o en qué días cae («amplíala hasta junio», «cada dos semanas», «el último jueves del mes»), o hace que un evento único se repita; las fechas que se movieron, cambiaron o eliminaron se quedan así, o se pregunta antes. En una reunión a la que te invitaron, solo cambian las categorías, el aviso, el estado («mostrar como») y la marca de privado de tu propia copia, sin avisar a nadie. En Windows cada asistente indica qué hay detrás: una persona, sala o grupo de la libreta de direcciones (un grupo con su número de miembros) o una dirección externa; `address_book_only` rechaza los asistentes que la libreta de direcciones no tiene. Los eventos también llevan archivos: `attachments` al crearlos, `add_attachments` y `remove_attachments` al cambiarlos, y `event` en `outlook_read_attachment` y `outlook_save_attachment`. Una reunión a la que te invitaron sale de tu calendario con `outlook_delete_event` y `send_response`: false la quita sin enviar nada al organizador (Exchange aún puede mostrarle que la rechazaste), true la rechaza y se lo comunica.
- `outlook_list_deleted_events`, `outlook_restore_event` (Windows): los eventos de Elementos eliminados, cada uno con la carpeta en la que está, y uno de ellos devuelto a un calendario. Con `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`, `outlook_delete_event` con `permanent` quita un evento de Elementos eliminados, y solo uno que ya está ahí
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows): envían las invitaciones o una actualización, o cancelan; necesitan `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: aceptar, provisional o rechazar; avisar al organizador necesita `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: cuándo están ocupadas las personas y las salas, y cuándo están todas libres
- `outlook_find_time`: horarios de reunión que convienen a todos, dentro de la semana laboral configurada en Outlook si no indicas otra
- `outlook_list_rooms` (Windows): la lista de salas de la libreta de direcciones, con las plazas y la ubicación de cada una; `seats` da solo las salas para ese número de personas y, aparte, las que no indican su tamaño
- `outlook_find_people`, `outlook_get_person`: los destinatarios recientes de Outlook (Windows), la libreta de direcciones de la organización y tus contactos, buscando cualquier parte de un nombre o una dirección (`match` para libretas grandes); cada resultado dice dónde se encontró; los datos de una persona (Windows), los miembros de un grupo (ambas)
- `outlook_resolve_recipient`: lo que escribió el usuario, convertido en una sola dirección como lo hace el campo Para: primero los destinatarios recientes, luego los contactos y luego la libreta, indicando cuál respondió
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact`: tus propios contactos
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages`: hasta 100 mensajes por llamada, con respuesta mensaje por mensaje. Al mover y eliminar se indica también de qué carpeta venía cada uno, para poder devolverlo
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category`: en el Mac un cambio de nombre o una eliminación llega también a los mensajes; en Windows los mensajes conservan el nombre anterior
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`: carpetas de correo creadas por ti; las carpetas propias de Outlook se rechazan
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac): fuera de la oficina activado o desactivado, programación, respuestas dentro y fuera de la organización
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule` (Windows): reglas para el correo entrante
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task` (también marca como completada), `outlook_delete_task`

</details>

## 🧩 Proyectos hermanos

Outlook MCP es uno de los tres proyectos hermanos que dan a los agentes de IA las apps de Office abiertas en tu propio equipo. Están hechos de la misma manera: cada uno controla la app real abierta en tu escritorio (por COM en Windows y por Apple Events en macOS), funciona en las dos plataformas y presenta sus herramientas en modo catálogo. Úsalos juntos para toda la suite de Office:

| Proyecto | App | Instalación | Mantenedor |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (este proyecto) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Por ejemplo, un mismo agente puede leer las cifras de un informe de Word, convertirlas en diapositivas en PowerPoint y dejar en Outlook un borrador con la presentación adjunta.

## 🤝 Contribuir

Los issues y las pull requests son bienvenidos. Las pruebas se ejecutan sin Outlook:

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` muestra lo que el servidor ve en tu Outlook. Lo que se midió en un Outlook real, plataforma por plataforma, está en [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

Cada pull request ejecuta las pruebas en Windows (con mcp 2.x y 1.x) y macOS, y recibe una revisión de código hecha por IA. Una pull request que cambia el empaquetado también genera los paquetes sin conexión e inicia cada uno en su propia plataforma.

Para publicar una versión, pon la versión en `pyproject.toml` y `src/ms_outlook_mcp/__init__.py`, haz merge y sube una etiqueta: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. El mensaje de la etiqueta se convierte en las notas de la versión. Las pruebas se ejecutan de nuevo, y luego el paquete va a PyPI y una versión de GitHub recibe los tres paquetes sin conexión. `uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` genera un paquete en local.

## 📄 Licencia

MIT: consulta [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 Créditos

La estructura y las convenciones (el modo catálogo, el paquete sin conexión, las notas de las mediciones) siguen a [ppt-mcp](https://github.com/ykuwai/ppt-mcp) y [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) de [@ykuwai](https://github.com/ykuwai).
