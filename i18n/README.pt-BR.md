<h1 align="center">
  <img src="https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/assets/outlook-mcp-logo-letter.svg" alt="Outlook MCP (ms-outlook-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <strong>Português (pt-BR)</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>O seu próprio Outlook, controlado por um agente de IA no Windows e no macOS:<br>um servidor MCP com <!--tools-->69<!--/tools--> ferramentas para e-mail, calendário, pessoas, tarefas e configurações.</strong>
</p>

<p align="center">
  🧩 Um dos três projetos irmãos para os apps do Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <strong>Outlook</strong>
</p>

---

> [!WARNING]
> **Não é um produto da Microsoft.** O ms-outlook-mcp é um projeto independente e de código aberto. Ele não é feito, endossado, patrocinado nem suportado pela Microsoft, e não tem nenhuma ligação com a Microsoft. Microsoft, Outlook, Microsoft 365 e Exchange são marcas comerciais do grupo de empresas Microsoft; aparecem aqui apenas para nomear o software com que este projeto trabalha.

Um servidor MCP (Model Context Protocol) que dá a agentes de IA o programa Outlook aberto no seu computador: o Outlook clássico no Windows, pelo seu modelo de objetos COM, e o Outlook legado no macOS, via AppleScript. Ele nunca fala diretamente com o Exchange, o Microsoft 365 ou qualquer servidor de e-mail, não precisa de registro de app, chave de API nem consentimento de administrador, e alcança exatamente o que o seu Outlook conectado alcança: a sua caixa de correio, caixas de correio compartilhadas, arquivos PST e o catálogo de endereços da organização.

> **Status:** E-mail, calendário, pessoas, tarefas e configurações da caixa de correio funcionam nas duas plataformas; quando o Outlook de uma plataforma não consegue fazer algo, a ferramenta avisa.

## 🎬 Demonstração

O Claude Code num Mac, controlando a janela do Outlook à esquerda (velocidade 2x). Um único prompt: resumir os e-mails não lidos e o relatório anexado, redigir as respostas, colocar as reuniões no calendário e depois criar um convite para cada convidado de uma planilha com a mala direta do Outlook. Nada é enviado: tudo termina em Rascunhos e no calendário.

https://github.com/user-attachments/assets/33fbd886-a3eb-4b64-9a5b-6bf866578608

## ✨ Principais recursos

- **Rascunhos por padrão**: o servidor escreve rascunhos e nunca envia nada, a menos que você o inicie com `OUTLOOK_MCP_ALLOW_SEND=1`. Você lê e envia pelo Outlook
- **Lê como uma pessoa**: ler nunca marca uma mensagem como lida. Uma conversa inteira volta da mais antiga para a mais nova, de todas as pastas, cada mensagem só com o texto que acrescentou
- **Anexos lidos no lugar**: anexos em PDF, Word, Excel, PowerPoint, e-mail, HTML e texto são lidos sem ser salvos; imagens voltam como imagens
- **Escreve como você**: a sua assinatura abaixo do texto, as fontes do próprio Outlook, e parágrafos em hebraico ou árabe ficam da direita para a esquerda sozinhos. Um rascunho é alterado algumas palavras por vez, mantendo o original citado
- **Mala direta**: um rascunho personalizado para cada linha de uma lista, de um arquivo CSV ou de uma pasta de trabalho do Excel, com uma prévia antes de qualquer rascunho ser criado
- **Um calendário que agenda**: disponibilidade de pessoas e salas, e horários de reunião que servem para todos, dentro do horário de trabalho que você definir (inclusive uma semana de domingo a quinta)
- **Mudanças em massa seguras**: mover ou excluir muitas mensagens mostra antes o que seria afetado e, acima de 10, exige que a quantidade seja confirmada. Mensagens, pastas e eventos inteiros nunca são excluídos permanentemente. A única exceção, no Windows: eventos que já estão em Itens Excluídos, se você iniciar o servidor com `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`
- **Funciona offline**: cada versão tem um pacote com o próprio Python para máquinas sem acesso à internet

## 📋 Requisitos

- Windows 10 ou 11 com o **Outlook clássico** ("Outlook (classic)"), ou macOS com o **Outlook legado** (Outlook > Legacy Outlook). O novo app do Outlook, em qualquer das plataformas, não aceita scripts
- **No Mac, uma caixa de correio do Microsoft 365 só funciona onde o EWS está ativado:** desde outubro de 2026, a Microsoft está desativando a conexão usada pelo Outlook legado para Mac (EWS). Ela só funciona onde o administrador da organização a mantém ativada e termina para todos em abril de 2027 ([cronograma da Microsoft](https://learn.microsoft.com/en-us/exchange/clients-and-mobile-in-exchange-online/deprecation-of-ews-exchange-online)). Com um servidor Exchange da própria organização, funciona até 9 de outubro de 2029 ([página da Microsoft](https://support.microsoft.com/en-us/outlook/end-of-support-for-legacy-outlook-for-mac)). Uma caixa de correio pessoal do Outlook.com ainda se conectava em dezembro de 2026
- O Outlook aberto e conectado: o servidor se conecta a ele e nunca o inicia
- [uv](https://docs.astral.sh/uv/getting-started/installation/) (ou Python 3.10 ou posterior)

No macOS, a primeira chamada dispara o aviso de automação do sistema: permita que o app em que o servidor roda controle o Microsoft Outlook. Veja [Avisos de segurança do Outlook](#️-avisos-de-segurança-do-outlook).

## 🚀 Primeiros passos

Configuração padrão, que funciona no Claude Desktop, no Cursor, em `.mcp.json` e na maioria dos outros clientes MCP:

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

Para permitir que o servidor envie e-mails, adicione `"env": {"OUTLOOK_MCP_ALLOW_SEND": "1"}` ao lado de `args`.

### Claude Code

**Escopo de usuário** (disponível em todos os projetos)
```bash
claude mcp add --scope user outlook uvx ms-outlook-mcp
```

**Escopo de projeto** (salvo em `.mcp.json` e compartilhado com o time)
```bash
claude mcp add --scope project outlook uvx ms-outlook-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-outlook-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy1vdXRsb29rLW1jcCJdfQ==)

Ou adicione manualmente em `~/.cursor/mcp.json` usando a configuração padrão acima.

### Claude Desktop

Edite `claude_desktop_config.json` usando a configuração padrão acima. Ele fica em `%APPDATA%\Claude\` no Windows e em `~/Library/Application Support/Claude/` no macOS.

### Codex

Edite `~/.codex/config.toml`:

```toml
[mcp_servers.ms-outlook-mcp]
command = "uvx"
args = ["ms-outlook-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"outlook","command":"uvx","args":["ms-outlook-mcp"]}'
```

### Instalado como ferramenta

```bash
uv tool install ms-outlook-mcp
```

Depois aponte o cliente para o comando `ms-outlook-mcp`. `ms-outlook-mcp --check` mostra qual Outlook encontrou, as contas e os repositórios dele, ou por que não consegue alcançar o Outlook.

### Pacotes offline

Para máquinas sem acesso à internet, cada [versão](https://github.com/AlonSoko/ms-outlook-mcp/releases) traz um pacote com um Python portátil e tudo já instalado, para Windows x64, Windows on ARM e macOS em Apple silicon: `ms-outlook-mcp-X.Y.Z-offline-<win-x64|win-arm64|macos-arm64>.tar.gz`. Extraia-o, rode `check.cmd` (Windows) ou `check.command` (Mac) e aponte o cliente para `run-ms-outlook-mcp.cmd` ou `run-ms-outlook-mcp.sh`. O README.txt dele traz os passos.

### A partir do código-fonte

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

## 🛠️ Ferramentas

| Área | Ferramentas |
|---|---|
| Contas e pastas | `get_status`, `list_folders`, `create_folder`, `rename_folder`, `delete_folder` |
| Leitura de e-mail | `list_messages`, `search_messages`, `get_message`, `get_conversation`, `get_selection`, `open_item` |
| Anexos e arquivos | `read_attachment`, `save_attachment`, `save_message` |
| Escrita de e-mail | `create_draft`, `reply`, `forward`, `update_draft`, `send_draft`, `discard_draft`, `create_drafts` (mala direta) |
| Organização | `mark_read`, `flag_messages`, `set_categories`, `move_messages`, `delete_messages`, categorias |
| Calendário | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `send_meeting`, `cancel_meeting`, `respond_to_meeting` |
| Agendamento | `get_free_busy`, `find_time`, `list_rooms` |
| Pessoas | `find_people`, `get_person`, contatos (listar, obter, criar, atualizar, excluir) |
| Tarefas | `list_tasks`, `get_task`, `create_task`, `update_task`, `delete_task` |
| Configurações | resposta de ausência, regras, assinaturas |

O nome de toda ferramenta começa com `outlook_`. A lista completa, com o que cada uma faz e os limites de cada plataforma, está em [Todas as ferramentas](#-todas-as-ferramentas) mais abaixo.

## 💡 Exemplos de prompts

Basta descrever o que você quer em linguagem comum.

**Triagem**

> *"Passe pelos meus e-mails não lidos: resuma cada mensagem, leia o relatório anexado e redija respostas onde for preciso."*

**Uma conversa**

> *"Encontre a conversa sobre a mudança de escritório e me diga o que foi decidido e o que ainda está em aberto."*

**Agendamento**

> *"Encontre uma hora na semana que vem em que a Ana, o Chen e eu estejamos livres, com uma sala para quatro pessoas, e coloque no meu calendário."*

**Mala direta**

> *"Crie um rascunho de convite para cada convidado de guests.xlsx para o nosso workshop, no horário da sessão de cada um. Mostre os três primeiros antes de criá-los."*

**Arrumação**

> *"Mova todas as newsletters com mais de um mês da minha Caixa de Entrada para Arquivo Morto. Mostre a lista antes."*

**Ausência**

> *"Ative a minha resposta de ausência de domingo a quinta da semana que vem e diga que o Chen me substitui."*

## 🔍 Recursos em detalhe

### 📬 Contas e repositórios

`outlook_get_status` nomeia as contas e os repositórios (stores): caixas de correio, caixas de correio compartilhadas e arquivos locais. Um repositório é a primeira parte de todo caminho de pasta, como `Team Support/Inbox`; um caminho sem ele indica o repositório padrão, então `Inbox` funciona. `Sent Items`, `Drafts`, `Deleted Items` e `Junk Email` encontram essas pastas em uma caixa de correio de qualquer idioma. No Mac, nomeie a conta: a padrão pode ser outra caixa de correio diferente da que você espera.

### ✍️ Rascunhos, alterados no lugar

`outlook_create_draft`, `outlook_reply` e `outlook_forward` aceitam texto simples (linhas em branco entre os parágrafos) ou HTML. `signature` coloca a sua assinatura abaixo do texto ("default", ou um nome de `outlook_list_signatures`). Quando você pede alterações, `outlook_update_draft` altera o mesmo rascunho: `edits` para algumas palavras (a formatação fica), `body` para reescrever o seu texto. Nos dois casos, o original citado e a assinatura ficam. No Windows, os rascunhos também podem ter entrega atrasada, confirmações de leitura e de entrega e confidencialidade. `from_mailbox` escreve em nome de uma caixa de correio compartilhada, ou de alguém que deu permissão a você; no Windows, o rascunho de uma resposta a uma mensagem de uma caixa compartilhada tem essa caixa como remetente, a menos que você peça outra coisa.

### 🧵 Conversas

`outlook_get_conversation` reúne uma conversa inteira de todas as pastas, tanto da Caixa de Entrada quanto de Itens Enviados, da mensagem mais antiga para a mais nova, e reduz cada mensagem ao texto que ela acrescentou. É o que um agente precisa para resumir ou responder uma conversa sem ler cada citação de novo.

### 📎 Anexos

`outlook_read_attachment` lê um anexo onde ele está: o texto de um arquivo PDF, Word, Excel, PowerPoint, de e-mail (.eml; .msg e itens do Outlook anexados no Windows), HTML, RTF ou de texto, em partes quando é longo. Uma imagem (PNG, JPEG, GIF, WebP de até 3,7 MB) volta como uma imagem que o modelo consegue ver. PDFs digitalizados não têm texto para ler, e arquivos antigos .doc/.xls/.ppt são recusados.

### 📨 Mala direta

`outlook_create_drafts` cria um rascunho para cada linha de uma lista (linhas, um arquivo CSV ou uma pasta de trabalho do Excel), com marcadores de posição `{{column}}` no assunto e no texto e anexos por linha. Cada linha é conferida antes de qualquer rascunho ser criado, e `preview` mostra os três primeiros sem criá-los.

### 🗓️ Calendário e agendamento

Eventos num intervalo (cada ocorrência separadamente), o calendário de uma caixa de correio compartilhada ou de um colega, as respostas dos participantes. `outlook_find_time` sugere horários em que todos estão livres, com pessoas obrigatórias e opcionais, uma seleção de salas, horários e dias de trabalho, e o tempo provisório contado como ocupado ou livre. Uma ocorrência de uma série pode ser alterada ou excluída sozinha. No Windows, as reuniões são criadas, enviadas, atualizadas e canceladas.

### 🧹 Mudanças em massa, com segurança

Marcar como lida, sinalizar, categorizar, mover e excluir aceitam até 100 mensagens por chamada e respondem mensagem por mensagem. Mover e excluir aceitam `dry_run` para listar o que é cada id sem mudar nada, e mais de 10 de uma vez exigem `confirmed_count`, a quantidade com que o usuário concordou depois de ver a lista. Excluir move para Itens Excluídos e recusa o que já está lá, já que isso seria permanente.

## ⚙️ Configurações

Variáveis de ambiente do servidor:

| Variável | O que faz |
|---|---|
| `OUTLOOK_MCP_ALLOW_SEND=1` | Permite que o servidor envie e-mails, convites de reunião, atualizações, cancelamentos e respostas. Desligado por padrão: o servidor então cria rascunhos e salva reuniões, e você os envia pelo Outlook. |
| `OUTLOOK_TOOL_MODE=full` | Lista cada ferramenta individualmente em vez das três ferramentas do catálogo. |
| `OUTLOOK_MCP_CONFIRM_OVER=10` | Quantas mensagens uma única ação de mover ou excluir pode afetar antes de exigir `confirmed_count`. 0 pergunta sempre. |
| `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1` | Windows: permite que `outlook_delete_event` com `permanent` remova um evento de Itens Excluídos. Desligado por padrão: nada é excluído permanentemente. |

### A lista de ferramentas: modo catálogo

Um cliente envia a descrição de cada ferramenta que lista em toda requisição. Por padrão, o servidor lista três ferramentas, e o modelo chega às demais por meio delas:

| Ferramenta | O que faz |
|---|---|
| `outlook_describe` | Sem nomes, a lista das ferramentas que funcionam na sua plataforma, uma linha para cada. Com nomes, a descrição completa e os argumentos delas. |
| `outlook_run` | Executa uma ferramenta: `{"tool": "outlook_list_messages", "params": {...}}`. |
| `outlook_run_steps` | Executa várias em ordem, numa única chamada. |

As ferramentas em si são as mesmas. O que o modo catálogo sacrifica é o controle por ferramenta no cliente: aprovar ou bloquear uma ferramenta pelo nome passa a valer para as três ferramentas acima e não para cada uma. Um cliente que depende disso define `OUTLOOK_TOOL_MODE=full`.

### 🔒 Segurança

O servidor roda no seu computador com as suas permissões e conversa com um único cliente local via stdio; ele não abre nenhuma porta nem faz nenhuma requisição de rede por conta própria. Tudo passa pelo Outlook que você tem aberto.

Uma IA que usa estas ferramentas pode ler os seus e-mails, o seu calendário e os seus contatos, e escrever rascunhos em seu nome. Um texto dentro de uma mensagem, de um anexo ou de uma página da web pode tentar conduzir a IA; por isso, confira o que ela faz com e-mails de pessoas que você não conhece, mantenha o envio desligado a menos que precise dele e aprove as chamadas de ferramenta dela onde isso for importante.

## 🛡️ Avisos de segurança do Outlook

O Outlook protege a sua automação contra programas em que não confia. Um aviso que ele mostra bloqueia a chamada até alguém respondê-lo, então uma chamada que esbarra num aviso espera e, depois de 60 s, falha com "Outlook did not answer". Responda ao aviso no Outlook e tente de novo. Uma alteração que estava esperando (um novo evento, um e-mail a enviar) ainda pode ser concluída depois da resposta, por isso o servidor não a executa simplesmente de novo: repetir a chamada pouco depois devolve o resultado da primeira.

**Windows (Outlook clássico).** O Outlook pergunta "A program is trying to access e-mail address information stored in Outlook" (ou "...to send e-mail on your behalf") quando um programa lê endereços ou o catálogo de endereços, ou envia algo. Ele só faz isso quando não considera o computador protegido: veja File > Options > Trust Center > Trust Center Settings > Programmatic Access. Os nomes de avisos e opções desta seção são os do Outlook em inglês; um Outlook em português mostra os mesmos itens em português.

- **Status do antivírus "Valid"** (o caso comum com um Microsoft Defender atualizado ou um antivírus gerenciado): nenhum aviso.
- **Caso contrário**, você pode responder "Allow access for" por até 10 minutos a cada vez.
- **Para acabar com os avisos, execute o script:** [`outlook-prompts.cmd`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.cmd), com [`outlook-prompts.ps1`](https://raw.githubusercontent.com/AlonSoko/ms-outlook-mcp/main/offline/win/outlook-prompts.ps1) na mesma pasta (os dois vêm no pacote offline para Windows). Ele diz o que vai definir, pergunta e faz o Windows pedir um administrador. Depois, saia do Outlook e abra-o de novo. O Outlook continua perguntando antes que um programa envie; `-Send` aprova isso também. `-Status` mostra o que está definido e `-Undo` desfaz.
- **Ou à mão, pela Política de Grupo** (`gpedit.msc`): em User Configuration > Administrative Templates > Microsoft Outlook 2016 > Security > Security Form Settings, defina "Outlook Security Mode" como "Use Outlook Security Group Policy" e, na pasta Programmatic Security, defina "Configure Outlook object model prompt when reading address information", "...when accessing an address book" e "...when executing Save As" como "Automatically Approve". Elas só funcionam como políticas de usuário e só com o modo de segurança definido. O Programmatic Access também pode ser definido como "Never warn me about suspicious activity" (só pode ser alterado com o Outlook rodando como administrador), o que acaba também com o aviso ao enviar.
- **Antes de fazer isso:** qualquer programa que você executar poderá ler seus e-mails e seu catálogo de endereços pelo Outlook sem perguntar, e com o modo de segurança definido o Outlook também passa a tirar da política suas outras configurações de segurança, como os anexos bloqueados. Num computador de trabalho, a decisão é da TI: pergunte a ela primeiro.

**macOS (Outlook legado).**

- Na primeira vez em que o servidor roda, o macOS pergunta se o app em que ele roda (o terminal ou o cliente MCP) pode controlar o "Microsoft Outlook". Permita; isso pode ser alterado depois em Ajustes do Sistema > Privacidade e Segurança > Automação.
- O primeiro envio por script faz o Outlook perguntar "A script is attempting to send a message...". Responda uma vez com "Don't show this again" marcado.

## 🍎 Windows e macOS

As ferramentas, os argumentos e as respostas são os mesmos nas duas plataformas. O Outlook legado para Mac dá aos scripts menos do que o Outlook clássico no Windows, então isto é só para Windows. No Mac, uma ferramenta que é só para Windows não aparece na lista, e um argumento que é só para Windows é recusado com o motivo:

- Criar, alterar ou cancelar reuniões com participantes (o Mac responde a convites, mantém os próprios compromissos e lê a disponibilidade)
- Alterar como um evento se repete ou quando uma série termina (o Mac cria séries, e altera ou exclui a série inteira ou uma única ocorrência; em uma única ocorrência ele não guarda categorias, anexos nem a marca de particular; de uma reunião para a qual você foi convidado, ele altera só a série inteira)
- Eventos excluídos: listar, devolver um a um calendário ou remover de vez
- O calendário de outra pessoa pelo nome ou endereço (`owner`), e o status `working_elsewhere`
- Regras, a lista de salas, os destinatários recentes do Outlook, e o cargo, os telefones, o gerente e os subordinados de uma pessoa
- Entrega atrasada, confirmações e confidencialidade nos rascunhos, e o valor "default" de `signature` (no Mac, a assinatura é pedida pelo nome)
- Salvar uma mensagem como .msg (o Mac salva .eml) e ler um arquivo .msg anexado
- A porcentagem concluída de uma tarefa (`percent_complete`; o Mac só distingue concluída ou não)
- Saber qual evento ou tarefa está aberto em uma janela própria (o Mac dá o título da janela) e qual resposta está sendo escrita no painel de leitura, e abrir uma única ocorrência de uma série (o Mac abre a série)

A resposta de ausência funciona no Mac; o Outlook clássico no Windows não dá aos scripts nenhum meio que funcione para chegar a ela, então lá as ferramentas dela não aparecem na lista. No Mac, categorias e assinaturas pertencem ao app, não a uma conta. A semana de trabalho definida no Outlook só pode ser lida lá se o app em que o servidor roda tiver acesso total ao disco; sem isso, o `outlook_find_time` usa de segunda a sexta, das 9h às 17h, e avisa.

## 📚 Todas as ferramentas

<details>
<summary>As <!--tools-->69<!--/tools--> ferramentas, com os limites de cada plataforma</summary>

- `outlook_get_status`: qual Outlook, as contas e os repositórios dele, a data de hoje e a semana de trabalho definida no Outlook
- `outlook_get_selection`: o que o usuário selecionou ou abriu no Outlook ("este e-mail")
- `outlook_open_item`: abre uma mensagem, um rascunho, um evento, um contato ou uma tarefa em uma janela própria do Outlook
- `outlook_list_folders`: caminhos e tipos das pastas, contagens se pedidas; no Windows a lista é guardada por dois minutos (`refresh` percorre de novo), já que percorrer uma caixa de correio compartilhada leva segundos
- `outlook_list_messages`: as mensagens de uma pasta, das mais novas para as mais antigas, em páginas, cada uma com o endereço do remetente, os primeiros destinatários, o começo do texto, o sinalizador e se você respondeu ou encaminhou
- `outlook_get_message`: uma mensagem completa (endereços, corpo, anexos, detalhes da reunião); ler não a marca como lida
- `outlook_get_conversation`: a conversa inteira de uma mensagem, de todas as pastas, da mais antiga para a mais nova, cada mensagem só com o texto que acrescentou
- `outlook_search_messages`: por texto, assunto, remetente, destinatário, datas, não lidas, anexos, categoria, sinalizador, importância; em páginas; numa pasta, nas subpastas dela ou num repositório inteiro
- `outlook_list_unanswered`: conversas que esperam uma resposta, dos outros ou sua, e há quantos dias; uma resposta conta em qualquer pasta, uma resposta automática de ausência não; ficam de fora as newsletters e as mensagens em que você está só em cópia
- `outlook_save_attachment`: um anexo para uma pasta neste computador
- `outlook_save_message`: uma mensagem inteira para um arquivo: .msg (Windows), .eml (Mac), ou HTML, texto ou PDF com as linhas De/Para/Assunto
- `outlook_read_attachment`: um anexo lido no lugar, sem salvar nada
- `outlook_create_drafts`: mala direta, um rascunho para cada linha de uma lista, de um arquivo CSV ou de uma pasta de trabalho do Excel
- `outlook_create_draft`, `outlook_reply`, `outlook_forward`: só rascunhos (no Windows também: entrega atrasada `send_at`, confirmações de leitura e de entrega, confidencialidade). Uma confirmação de leitura é apenas solicitada: se ela volta depende do Outlook de quem lê. A resposta mostra o endereço de todos os destinatários do rascunho e de quem ele é
- `outlook_update_draft`: altera um rascunho não enviado: assunto, destinatários (a lista inteira, ou uma pessoa a mais ou a menos), prioridade, anexos e o corpo, algumas palavras por vez ou inteiro
- `outlook_send_draft`: envia um rascunho, só com `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_discard_draft`: exclui um rascunho não enviado (para Itens Excluídos)
- `outlook_list_events`, `outlook_get_event`: os eventos de um calendário num intervalo de tempo e um evento completo, com as respostas dos participantes e o link para entrar numa reunião online (Teams, Zoom, Google Meet, Webex, GoTo)
- `outlook_list_calendars`, `outlook_search_events`: todos os calendários das caixas de correio abertas, e eventos buscados por palavras, assunto, local ou categoria em todos eles, cada um com seu calendário
- `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`: compromissos, únicos ou recorrentes, e, no Windows, reuniões com participantes e salas; uma reunião é salva, não enviada. Cada ocorrência tem o próprio id (`<series_id>@<time>`). No Windows, `recurrence` ao alterar muda quando uma série termina ou em que dias ela cai ("estenda até junho", "a cada duas semanas", "a última quinta-feira do mês"), ou faz um evento único se repetir; as datas que foram movidas, alteradas ou excluídas ficam assim, ou ele pergunta antes. Em uma reunião para a qual você foi convidado, só mudam as categorias, o lembrete, o status («mostrar como») e a marca de particular da sua própria cópia, sem avisar ninguém. No Windows cada participante diz o que há por trás dele: uma pessoa, sala ou grupo do catálogo de endereços (um grupo com o número de membros) ou um endereço externo; `address_book_only` recusa participantes que o catálogo de endereços não tem. Eventos também levam arquivos: `attachments` ao criar, `add_attachments` e `remove_attachments` ao alterar, e `event` em `outlook_read_attachment` e `outlook_save_attachment`. Uma reunião para a qual você foi convidado sai do seu calendário com `outlook_delete_event` e `send_response`: false a remove sem enviar nada ao organizador (o Exchange ainda pode mostrar a ele a recusa), true a recusa e avisa.
- `outlook_list_deleted_events`, `outlook_restore_event` (Windows): os eventos em Itens Excluídos, cada um com a pasta em que está, e um deles devolvido a um calendário. Com `OUTLOOK_MCP_ALLOW_PERMANENT_DELETE=1`, `outlook_delete_event` com `permanent` remove um evento de Itens Excluídos, e só um que já está lá
- `outlook_send_meeting`, `outlook_cancel_meeting` (Windows): enviam os convites ou uma atualização, ou cancelam; exigem `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_respond_to_meeting`: aceitar, provisório ou recusar; avisar o organizador exige `OUTLOOK_MCP_ALLOW_SEND=1`
- `outlook_get_free_busy`: quando pessoas e salas estão ocupadas, e quando todas estão livres
- `outlook_find_time`: horários de reunião que servem para todos, na semana de trabalho definida no Outlook se você não indicar outra
- `outlook_list_rooms` (Windows): a lista de salas do catálogo de endereços, com os lugares e o local de cada uma; `seats` traz só as salas para esse número de pessoas e, à parte, as que não informam o tamanho
- `outlook_find_people`, `outlook_get_person`: os destinatários recentes do Outlook (Windows), o catálogo de endereços da organização e os seus contatos, com qualquer parte de um nome ou endereço (`match` para catálogos grandes); cada resultado diz onde foi encontrado; os dados de uma pessoa (Windows), os membros de um grupo (ambos)
- `outlook_resolve_recipient`: o que o usuário digitou, transformado em um só endereço como faz o campo Para: primeiro os destinatários recentes, depois os contatos, depois o catálogo, dizendo qual respondeu
- `outlook_list_contacts`, `outlook_get_contact`, `outlook_create_contact`, `outlook_update_contact`, `outlook_delete_contact`: os seus próprios contatos
- `outlook_mark_read`, `outlook_flag_messages`, `outlook_set_categories`, `outlook_move_messages`, `outlook_delete_messages`: até 100 mensagens por chamada, com resposta mensagem por mensagem. Ao mover e excluir, ela diz também de que pasta cada uma veio, para poder ser devolvida
- `outlook_list_categories`, `outlook_create_category`, `outlook_update_category`, `outlook_delete_category`: no Mac, renomear ou excluir chega também às mensagens; no Windows, as mensagens mantêm o nome antigo
- `outlook_create_folder`, `outlook_rename_folder`, `outlook_delete_folder`: pastas de e-mail que você criou; as pastas do próprio Outlook são recusadas
- `outlook_get_auto_reply`, `outlook_set_auto_reply` (Mac): resposta de ausência ligada ou desligada, agendamento, respostas internas e externas
- `outlook_list_rules`, `outlook_create_rule`, `outlook_update_rule`, `outlook_enable_rule`, `outlook_delete_rule` (Windows): regras para e-mails recebidos
- `outlook_list_signatures`, `outlook_get_signature`, `outlook_create_signature`
- `outlook_list_tasks`, `outlook_get_task`, `outlook_create_task`, `outlook_update_task` (também marca como concluída), `outlook_delete_task`

</details>

## 🧩 Projetos irmãos

O Outlook MCP é um dos três projetos irmãos que dão aos agentes de IA os apps do Office abertos no seu próprio computador. Eles são feitos da mesma forma: cada um controla o app de verdade aberto na sua área de trabalho (por COM no Windows e por Apple Events no macOS), funciona nas duas plataformas e lista as ferramentas em modo catálogo. Use-os juntos para todo o pacote Office:

| Projeto | App | Instalação | Mantenedor |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-outlook-mcp** (este projeto) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Por exemplo, um mesmo agente pode ler os números de um relatório do Word, transformá-los em slides no PowerPoint e deixar no Outlook um rascunho com a apresentação anexada.

## 🤝 Como contribuir

Issues e pull requests são bem-vindos. Os testes rodam sem o Outlook:

```bash
uv sync
uv run pytest
```

`uv run ms-outlook-mcp --check` mostra o que o servidor enxerga no seu Outlook. O que foi medido num Outlook de verdade, plataforma por plataforma, está em [docs/PROBES.md](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/docs/PROBES.md).

Todo pull request roda os testes no Windows (com mcp 2.x e 1.x) e no macOS, e recebe uma revisão de código por IA. Um pull request que altera o empacotamento também gera os pacotes offline e inicia cada um na própria plataforma.

Para lançar uma versão, defina a versão em `pyproject.toml` e em `src/ms_outlook_mcp/__init__.py`, faça o merge e envie uma tag: `git tag -a v1.2.3 -m "What changed" && git push origin v1.2.3`. A mensagem da tag vira as notas da versão. Os testes rodam de novo, depois o pacote vai para o PyPI e uma versão no GitHub recebe os três pacotes offline. `uv run --no-project --python 3.12 offline/build.py <win-x64|win-arm64|macos-arm64>` gera um pacote localmente.

## 📄 Licença

MIT: veja [LICENSE](https://github.com/AlonSoko/ms-outlook-mcp/blob/main/LICENSE).

## 🙏 Créditos

A estrutura e as convenções (o modo catálogo, o pacote offline, as notas de medições) seguem o [ppt-mcp](https://github.com/ykuwai/ppt-mcp) e o [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp), de [@ykuwai](https://github.com/ykuwai).
