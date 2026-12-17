<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <strong>Deutsch</strong> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Everywhere Outlook-Modul

Verwalten Sie Ihre Outlook-E-Mails und Ihren Kalender mit [Everywhere](https://github.com/Sylinko/Everywhere).

Das Modul verbindet ein oder mehrere Microsoft-Konten über Microsoft Graph und stellt Everywhere-Assistenten
Werkzeuge für E-Mails und Kalender bereit.

## Funktionen

- **Kontoverwaltung** — verbinden Sie beliebig viele Microsoft-Konten; eines davon ist das Standardkonto
  (wird verwendet, wenn ein Werkzeugaufruf kein Konto angibt).

- **E-Mail-Werkzeuge** — Ordner auflisten, Nachrichten auflisten und durchsuchen, Nachrichten lesen, E-Mails
  senden, als gelesen/ungelesen markieren, Kategorien und Wichtigkeit festlegen und löschen (verschieben in
  *Gelöschte Elemente*; wiederherstellbar, **niemals** endgültig gelöscht).
- **Kalenderwerkzeuge** — Termine nach Zeitraum auflisten, Termine lesen, Termine erstellen/ändern/löschen.

- **Berechtigungsverwaltung** — für jedes Konto lassen sich sechs Fähigkeiten unabhängig konfigurieren:

  | Fähigkeit | Standard |
  | :--- | :--- |
  | Kalender lesen | Immer erlauben |
  | Kalender schreiben/ändern | Jedes Mal fragen |
  | E-Mails lesen | Immer erlauben |
  | E-Mails senden | Jedes Mal fragen |
  | E-Mails schreiben/ändern | Jedes Mal fragen |
  | E-Mails löschen | Jedes Mal fragen |


## Anforderungen

- Everywhere-Host `1.0.0-canary` oder neuer (Mod-API `1.0.0`).

## Anmeldung

Die Anmeldung verwendet den OAuth 2.0-Autorisierungscodefluss + PKCE mit dem Autorisierungsendpunkt unter
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`

- Persönliche Microsoft-Konten: sofort nutzbar. Die erste Zustimmungsseite zeigt einen Hinweis auf einen
  „nicht überprüften“ Herausgeber. Das ist erwartet; bestätigen Sie ihn, um fortzufahren.

- Geschäfts-/Schulkonten: Da diese App die Microsoft-Herausgeberüberprüfung nicht abgeschlossen hat, blockieren
  die meisten Organisationen die eigenständige Zustimmung von Mitgliedern und zeigen „Administratorgenehmigung
  erforderlich“ an. Bitten Sie die IT-Administration Ihrer Organisation, diese App zu genehmigen.

Angeforderte delegierte Bereiche: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` umfasst das Lesen, Ändern und Löschen von E-Mails; `Calendars.ReadWrite` umfasst das Lesen und
Schreiben des Kalenders. Die feineren Richtlinien in der obigen Tabelle werden vom Modul durchgesetzt, nicht
durch das Token selbst.

Der Autorisierungs-Callback wird von einem temporären Listener empfangen, der nur an die Loopback-Adresse
gebunden ist. Zugriffstoken und Aktualisierungstoken werden über den geheimen Speicher des Hosts im
Systemanmeldeinformationsspeicher abgelegt und **nicht** in die Einstellungsdatei des Moduls geschrieben.

## Funktions- und Netzwerkoffenlegung

- **Netzwerk**: Das Modul sendet ausgehende HTTPS-Anfragen an `login.microsoftonline.com` (Anmeldung und
  Token-Aktualisierung) und `graph.microsoft.com` (E-Mail- und Kalenderdaten); während der Anmeldung öffnet es
  den Systembrowser und bindet nur für die Dauer der Anmeldung einen Loopback-TCP-Port auf `localhost`.
- **Lokale Dateien**: Das Modul liest und schreibt nur `settings.json` in seinem eigenen Datenverzeichnis;
  Token werden im Systemanmeldeinformationsspeicher abgelegt.
- **Keine Telemetrie**: Abgesehen von den oben genannten Microsoft-Anfragen erfasst und sendet das Modul nichts.

## Erstellen

1. Kopieren Sie `Everywhere.local.props.example` nach `Everywhere.local.props` und richten Sie
   `EverywhereHost` auf ein installiertes Everywhere-Verzeichnis mit `mod-host.json`.
2. Erstellen und paketieren:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Importieren Sie die erzeugte
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` auf der Seite **Mods** von Everywhere.

## Lizenz

AGPL-3.0-only. Siehe [LICENSE](../../../LICENSE).
