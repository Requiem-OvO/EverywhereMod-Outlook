<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <strong>Português (Brasil)</strong> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Mod do Outlook para Everywhere

Deixe o [Everywhere](https://github.com/Sylinko/Everywhere) gerenciar seu e-mail e sua agenda do Outlook.

O mod conecta uma ou mais contas da Microsoft por meio do Microsoft Graph e fornece ferramentas de e-mail e
agenda para os assistentes do Everywhere.

## Recursos

- **Gerenciamento de contas** — conecte qualquer número de contas da Microsoft, uma das quais é a conta padrão
  (usada quando uma chamada de ferramenta não especifica uma conta).

- **Ferramentas de e-mail** — listar pastas, listar e pesquisar mensagens, ler mensagens, enviar e-mails, marcar
  como lida/não lida, definir categorias e importância e excluir (mover para *Itens Excluídos*; recuperável,
  **nunca** excluída permanentemente).
- **Ferramentas de agenda** — listar eventos por intervalo de tempo, ler eventos, criar/modificar/excluir eventos.

- **Gerenciamento de permissões** — cada conta pode configurar independentemente seis capacidades:

  | Capacidade | Padrão |
  | :--- | :--- |
  | Ler agenda | Sempre permitir |
  | Escrever/modificar agenda | Perguntar sempre |
  | Ler e-mail | Sempre permitir |
  | Enviar e-mail | Perguntar sempre |
  | Escrever/modificar e-mail | Perguntar sempre |
  | Excluir e-mail | Perguntar sempre |


## Requisitos

- Host do Everywhere `1.0.0-canary` ou superior (API de mods `1.0.0`).

## Logon

O logon usa o fluxo de código de autorização OAuth 2.0 + PKCE, com o endpoint de autorização em
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`

- Contas pessoais da Microsoft: prontas para uso. A primeira página de consentimento mostra um aviso de
  publicador "não verificado", o que é esperado; confirme para continuar.

- Contas corporativas/escolares: como este aplicativo não concluiu a verificação de publicador da Microsoft, a
  maioria das organizações impede que os membros deem consentimento por conta própria e exibe "aprovação do
  administrador necessária". Para usá-lo, peça ao administrador de TI da sua organização para aprovar este aplicativo.

Escopos delegados solicitados: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` cobre leitura, modificação e exclusão de e-mail; `Calendars.ReadWrite` cobre leitura e gravação
da agenda. As políticas mais granulares da tabela acima são aplicadas pelo mod, não pelo token em si.

O retorno de chamada de autorização é recebido por um ouvinte temporário vinculado apenas ao endereço de loopback.
Tokens de acesso e de atualização são armazenados no repositório de credenciais do sistema por meio do
armazenamento de segredos do host e **não** são gravados no arquivo de configurações do mod.

## Divulgação de recursos e rede

- **Rede**: o mod faz solicitações HTTPS de saída para `login.microsoftonline.com` (logon e atualização de
  tokens) e `graph.microsoft.com` (dados de e-mail e agenda); abre o navegador do sistema durante o logon e
  vincula uma porta TCP de loopback em `localhost` apenas durante o logon.
- **Arquivos locais**: o mod lê e grava apenas `settings.json` em seu próprio diretório de dados; os tokens são
  armazenados no repositório de credenciais do sistema.
- **Sem telemetria**: além das solicitações à Microsoft listadas acima, o mod não coleta nem envia nada.

## Compilação

1. Copie `Everywhere.local.props.example` para `Everywhere.local.props` e aponte `EverywhereHost` para um
   diretório do Everywhere instalado que contenha `mod-host.json`.
2. Compile e empacote:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Importe o arquivo gerado
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` na página **Mods** do Everywhere.

## Licença

AGPL-3.0-only. Consulte [LICENSE](../../../LICENSE).
