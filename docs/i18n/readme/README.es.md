<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <strong>Español</strong> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Mod de Outlook para Everywhere

Deja que [Everywhere](https://github.com/Sylinko/Everywhere) gestione tu correo y tu calendario de Outlook.

El mod conecta una o varias cuentas de Microsoft a través de Microsoft Graph y proporciona herramientas de
correo y calendario para los asistentes de Everywhere.

## Características

- **Gestión de cuentas** — conecta cualquier número de cuentas de Microsoft; una de ellas es la cuenta
  predeterminada (se usa cuando una llamada a una herramienta no especifica una cuenta).

- **Herramientas de correo** — listar carpetas, listar y buscar mensajes, leer mensajes, enviar correo, marcar
  como leído/no leído, definir categorías e importancia y eliminar (mover a *Elementos eliminados*;
  recuperable, **nunca** se elimina de forma permanente).
- **Herramientas de calendario** — listar eventos por intervalo de tiempo, leer eventos, crear/modificar/eliminar eventos.

- **Gestión de permisos** — cada cuenta puede configurar de forma independiente seis capacidades:

  | Capacidad | Valor predeterminado |
  | :--- | :--- |
  | Leer calendario | Permitir siempre |
  | Escribir/modificar calendario | Preguntar cada vez |
  | Leer correo | Permitir siempre |
  | Enviar correo | Preguntar cada vez |
  | Escribir/modificar correo | Preguntar cada vez |
  | Eliminar correo | Preguntar cada vez |


## Requisitos

- Host de Everywhere `1.0.0-canary` o posterior (API de mods `1.0.0`).

## Inicio de sesión

El inicio de sesión usa el flujo de código de autorización de OAuth 2.0 + PKCE, con el punto de conexión de autorización en
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`

- Cuentas personales de Microsoft: listas para usar. La primera página de consentimiento muestra un aviso de
  publicador "no verificado", que es lo esperado; confírmalo para continuar.

- Cuentas de trabajo o escuela: como esta aplicación no ha completado la verificación de publicador de Microsoft,
  la mayoría de las organizaciones bloquean que los miembros den su consentimiento por su cuenta y muestran
  "se requiere aprobación del administrador". Para usarla, pide al administrador de TI de tu organización que
  apruebe esta aplicación.

Ámbitos delegados solicitados: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` cubre la lectura, modificación y eliminación del correo; `Calendars.ReadWrite` cubre la lectura
y escritura del calendario. Las políticas más detalladas de la tabla anterior las aplica el mod, no el token en sí.

La devolución de llamada de autorización la recibe un receptor temporal vinculado solo a la dirección de bucle
invertido. Los tokens de acceso y de actualización se guardan en el almacén de credenciales del sistema a través
del almacén de secretos del host y **no** se escriben en el archivo de configuración del mod.

## Divulgación de capacidades y red

- **Red**: el mod realiza solicitudes HTTPS salientes a `login.microsoftonline.com` (inicio de sesión y
  actualización de tokens) y `graph.microsoft.com` (datos de correo y calendario); abre el navegador del sistema
  durante el inicio de sesión y vincula un puerto TCP de bucle invertido en `localhost` solo mientras dura el inicio de sesión.
- **Archivos locales**: el mod solo lee y escribe `settings.json` en su propio directorio de datos; los tokens se
  guardan en el almacén de credenciales del sistema.
- **Sin telemetría**: aparte de las solicitudes a Microsoft indicadas anteriormente, el mod no recopila ni envía nada.

## Compilación

1. Copia `Everywhere.local.props.example` a `Everywhere.local.props` y apunta `EverywhereHost` a un directorio
   de Everywhere instalado que contenga `mod-host.json`.
2. Compila y empaqueta:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Importa el archivo generado
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` en la página **Mods** de Everywhere.

## Licencia

AGPL-3.0-only. Consulta [LICENSE](../../../LICENSE).
