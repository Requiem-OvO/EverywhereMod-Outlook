<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <strong>繁體中文</strong> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Everywhere Outlook 模組

讓 [Everywhere](https://github.com/Sylinko/Everywhere) 管理你的 Outlook 郵件與行事曆。

模組透過 Microsoft Graph 連接一個或多個 Microsoft 帳戶，並為 Everywhere 助手提供郵件與行事曆工具。


## 功能

- **帳戶管理** —— 可連接任意多個 Microsoft 帳戶，其中一個為預設帳戶（工具呼叫未指定帳戶時使用）。

- **郵件工具** —— 列出資料夾、列出與搜尋郵件、讀取郵件、傳送郵件、標記已讀/未讀、設定分類與重要性、
  刪除（移至「已刪除郵件」，可復原，**不會**永久刪除）。
- **行事曆工具** —— 依時間範圍列出行程、讀取行程、建立/修改/刪除行程。

- **權限管理** —— 每個帳戶可獨立設定六項能力：

  | 能力 | 預設值 |
  | :--- | :--- |
  | 讀取行事曆 | 始終允許 |
  | 寫入/修改行事曆 | 每次詢問 |
  | 讀取郵件 | 始終允許 |
  | 傳送郵件 | 每次詢問 |
  | 寫入/修改郵件 | 每次詢問 |
  | 刪除郵件 | 每次詢問 |


## 環境需求

- Everywhere 宿主 `1.0.0-canary` 及以上（模組 API `1.0.0`）。

## 登入

登入使用 OAuth 2.0 授權碼流程 + PKCE，授權端點為
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`

- 個人 Microsoft 帳戶：可直接使用。首次授權時頁面會顯示「未驗證」的發行者提示，這是正常現象，確認後即可繼續。

- 公司/學校帳戶：由於本應用程式尚未完成 Microsoft 發行者驗證，大多數組織會阻止成員自行授權，並顯示「需要系統管理員核准」。如需使用，請聯絡你所在組織的 IT 系統管理員核准此應用程式。

要求的委派權限：`offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`。
`Mail.ReadWrite` 涵蓋郵件的讀取/修改/刪除，`Calendars.ReadWrite` 涵蓋行事曆的讀取/寫入；
上表中更細緻的原則由模組端強制執行，而非權杖本身。

授權回呼由一個僅繫結迴路位址的暫存接聽程式接收。存取權杖與重新整理權杖透過宿主金鑰儲存區存放在系統認證管理員中，
**不會**寫入模組設定檔。

## 能力與網路揭露

- **網路**：模組會向 `login.microsoftonline.com`（登入與重新整理權杖）和 `graph.microsoft.com`
  （郵件與行事曆資料）發起對外 HTTPS 要求；登入期間會開啟系統瀏覽器，並僅在登入期間於 `localhost` 繫結一個迴路 TCP 連接埠。
- **本機檔案**：模組只讀寫自身資料目錄下的 `settings.json`；權杖存放在系統認證管理員中。
- **無遙測**：除上述 Microsoft 要求外，模組不收集也不傳送任何資料。

## 建置

1. 將 `Everywhere.local.props.example` 複製為 `Everywhere.local.props`，並把 `EverywhereHost` 指向包含
   `mod-host.json` 的 Everywhere 安裝目錄。
2. 建置並封裝：

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. 在 Everywhere 的 **模組** 頁面匯入產生的
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip`。

## 授權

AGPL-3.0-only，見 [LICENSE](../../../LICENSE)。
