# Outlook mod for Everywhere

Let Everywhere manage your Outlook mail and calendar.

The mod connects one or more Microsoft accounts through Microsoft Graph and exposes mail and calendar
tools to Everywhere assistants. Every capability is governed by a per-account three-state policy
(**Always allow** / **Ask every time** / **Always deny**) that is enforced inside the mod itself, so the
policy holds even when the host tool approval mode is *Full Access*.

## Features

- **Connected accounts** — connect any number of Microsoft accounts; one of them is the default used when
  a tool call does not name an account.
- **Permission management** — per account, six independently configurable capabilities:

  | Capability | Default |
  | :--- | :--- |
  | Read calendar | Always allow |
  | Write / modify calendar | Ask every time |
  | Read mail | Always allow |
  | Send mail | Ask every time |
  | Write / modify mail | Ask every time |
  | Delete mail | Ask every time |

- **Mail tools** — list folders, list and search messages, read a message, send mail, mark read/unread,
  set categories and importance, and delete (move to *Deleted Items*; messages stay recoverable and are
  never permanently removed).
- **Calendar tools** — list events in a time window, read an event, create, update and delete events.

## Requirements

- Everywhere host `1.0.0-canary` or later (mod API `1.0.0`).
- A Microsoft Entra ID app registration configured for **Mobile and desktop applications** with the
  redirect URI `http://localhost` (the mod binds a random loopback port during sign-in).

## Sign-in

Sign-in uses the OAuth 2.0 authorization code flow with PKCE against
`https://login.microsoftonline.com/common/oauth2/v2.0`, so both work/school and personal Microsoft
accounts are supported.

Requested delegated scopes: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` covers reading, modifying and deleting mail; `Calendars.ReadWrite` covers reading and
writing the calendar. The finer-grained policies above are enforced by the mod, not by the token.

The authorization redirect is received by a short-lived listener bound to the loopback interface only.
Access and refresh tokens are stored in the operating system credential store through the host secret
store and are never written to the mod settings file.

## Capability and network disclosure

- **Network**: the mod performs outbound HTTPS requests to `login.microsoftonline.com` (sign-in and token
  refresh) and `graph.microsoft.com` (mail and calendar data). It opens the system browser during
  sign-in and binds a loopback TCP port on `localhost` for the duration of the sign-in only.
- **Local files**: the mod reads and writes only `settings.json` inside its own data directory. Tokens go
  to the operating system credential store.
- **No telemetry**: the mod collects nothing and sends nothing other than the Microsoft Graph and
  Microsoft identity platform requests listed above.

## Build

1. Copy `Everywhere.local.props.example` to `Everywhere.local.props` and point `EverywhereHost` at an
   installed Everywhere directory containing `mod-host.json`.
2. Build and package:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Import the generated `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` in
   **Mods** in Everywhere.

## License

AGPL-3.0-only. See [LICENSE](LICENSE).