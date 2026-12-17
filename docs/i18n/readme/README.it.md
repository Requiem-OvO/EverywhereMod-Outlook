<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <strong>Italiano</strong> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Mod Outlook per Everywhere

Lascia che [Everywhere](https://github.com/Sylinko/Everywhere) gestisca la tua posta e il tuo calendario Outlook.

Il mod connette uno o più account Microsoft tramite Microsoft Graph e fornisce agli assistenti di Everywhere
strumenti per la posta e il calendario.

## Funzionalità

- **Gestione account** — connetti qualsiasi numero di account Microsoft, uno dei quali è l'account predefinito
  (usato quando una chiamata a uno strumento non specifica un account).

- **Strumenti per la posta** — elenco delle cartelle, elenco e ricerca dei messaggi, lettura dei messaggi, invio
  di posta, contrassegno come letto/non letto, impostazione di categorie e importanza ed eliminazione (sposta in
  *Posta eliminata*; recuperabile, **mai** eliminata definitivamente).
- **Strumenti per il calendario** — elenco degli eventi per intervallo di tempo, lettura degli eventi, creazione/modifica/eliminazione degli eventi.

- **Gestione delle autorizzazioni** — ogni account può configurare in modo indipendente sei capacità:

  | Capacità | Predefinito |
  | :--- | :--- |
  | Leggi calendario | Consenti sempre |
  | Scrivi/modifica calendario | Chiedi ogni volta |
  | Leggi posta | Consenti sempre |
  | Invia posta | Chiedi ogni volta |
  | Scrivi/modifica posta | Chiedi ogni volta |
  | Elimina posta | Chiedi ogni volta |


## Requisiti

- Host Everywhere `1.0.0-canary` o successivo (API dei mod `1.0.0`).

## Accesso

L'accesso usa il flusso del codice di autorizzazione OAuth 2.0 + PKCE, con l'endpoint di autorizzazione
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`

- Account Microsoft personali: pronti all'uso. La prima pagina di consenso mostra un avviso di autore "non
  verificato", che è normale; confermalo per continuare.

- Account aziendali o scolastici: poiché questa app non ha completato la verifica dell'autore Microsoft, la
  maggior parte delle organizzazioni impedisce ai membri di acconsentire da soli e mostra "è richiesta
  l'approvazione dell'amministratore". Per utilizzarla, chiedi all'amministratore IT della tua organizzazione
  di approvare questa app.

Ambiti delegati richiesti: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` copre lettura, modifica ed eliminazione della posta; `Calendars.ReadWrite` copre lettura e
scrittura del calendario. I criteri più granulari della tabella precedente sono applicati dal mod, non dal token
stesso.

Il callback di autorizzazione viene ricevuto da un listener temporaneo associato solo all'indirizzo di loopback.
I token di accesso e di aggiornamento sono archiviati nell'archivio credenziali di sistema tramite l'archivio
dei segreti dell'host e **non** vengono scritti nel file di impostazioni del mod.

## Divulgazione di capacità e rete

- **Rete**: il mod effettua richieste HTTPS in uscita verso `login.microsoftonline.com` (accesso e aggiornamento
  dei token) e `graph.microsoft.com` (dati di posta e calendario); apre il browser di sistema durante l'accesso
  e associa una porta TCP di loopback su `localhost` solo per la durata dell'accesso.
- **File locali**: il mod legge e scrive solo `settings.json` nella propria cartella dati; i token sono archiviati
  nell'archivio credenziali di sistema.
- **Nessuna telemetria**: a parte le richieste a Microsoft elencate sopra, il mod non raccoglie né invia nulla.

## Compilazione

1. Copia `Everywhere.local.props.example` in `Everywhere.local.props` e punta `EverywhereHost` su una cartella
   Everywhere installata contenente `mod-host.json`.
2. Compila e crea il pacchetto:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Importa il file generato
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` nella pagina **Mods** di Everywhere.

## Licenza

AGPL-3.0-only. Vedi [LICENSE](../../../LICENSE).
