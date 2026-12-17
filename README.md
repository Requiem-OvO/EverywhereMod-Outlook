<a id="readme-top"></a>

<p align="right"><strong>English</strong> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.es.md">Español</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.fr.md">Français</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="docs/i18n/readme/README.tr.md">Türkçe</a></p>

# Everywhere Outlook Mod

Let [Everywhere](https://github.com/Sylinko/Everywhere) manage your Outlook mail and calendar.

The mod connects one or more Microsoft accounts through Microsoft Graph and provides mail and calendar
tools for Everywhere assistants.

## Features

- **Account management** — connect any number of Microsoft accounts, one of which is the default account
  (used when a tool call does not specify an account).

- **Mail tools** — list folders, list and search messages, read messages, send mail, mark read/unread,
  set categories and importance, and delete (move to *Deleted Items*; recoverable, **never** permanently
  deleted).
- **Calendar tools** — list events by time range, read events, create/modify/delete events.

- **Permission management** — each account can independently configure six capabilities:

  | Capability | Default |
  | :--- | :--- |
  | Read calendar | Always allow |
  | Write / modify calendar | Ask every time |
  | Read mail | Always allow |
  | Send mail | Ask every time |
  | Write / modify mail | Ask every time |
  | Delete mail | Ask every time |


## Requirements

- Everywhere host `1.0.0-canary` or later (mod API `1.0.0`).

## Sign-in

Sign-in uses the OAuth 2.0 authorization code flow + PKCE, with the authorization endpoint at
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`

- Personal Microsoft accounts: ready to use. The first consent page shows an "unverified" publisher
  notice, which is expected; confirm it to continue.

- Work/school accounts: because this app has not completed Microsoft publisher verification, most
  organizations block members from consenting on their own and show "admin approval required".
  To use it, ask your organization's IT administrator to approve this app.

Requested delegated scopes: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` covers reading, modifying and deleting mail; `Calendars.ReadWrite` covers reading and
writing the calendar. The finer-grained policies in the table above are enforced by the mod, not by the
token itself.

The authorization callback is received by a temporary listener bound to the loopback address only.
Access tokens and refresh tokens are stored in the system credential store via the host secret store
and are **not** written to the mod settings file.

## Capability and network disclosure

- **Network**: the mod makes outbound HTTPS requests to `login.microsoftonline.com` (sign-in and token
  refresh) and `graph.microsoft.com` (mail and calendar data); it opens the system browser during
  sign-in and binds a loopback TCP port on `localhost` only for the duration of sign-in.
- **Local files**: the mod reads and writes only `settings.json` in its own data directory; tokens are
  stored in the system credential store.
- **No telemetry**: apart from the Microsoft requests listed above, the mod collects and sends nothing.

## Build

1. Copy `Everywhere.local.props.example` to `Everywhere.local.props` and point `EverywhereHost` at an
   installed Everywhere directory containing `mod-host.json`.
2. Build and package:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Import the generated
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` in Everywhere's **Mods** page.

## License

AGPL-3.0-only. See [LICENSE](LICENSE).

