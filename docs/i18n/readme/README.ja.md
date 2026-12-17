<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <strong>日本語</strong> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Everywhere Outlook Mod

[Everywhere](https://github.com/Sylinko/Everywhere) で Outlook のメールと予定表を管理します。

このモジュールは Microsoft Graph を介して 1 つ以上の Microsoft アカウントを接続し、Everywhere のアシスタントに
メールと予定表のツールを提供します。

## 機能

- **アカウント管理** — 任意の数の Microsoft アカウントを接続できます。そのうち 1 つが既定のアカウントです
  (ツール呼び出しでアカウントを指定しない場合に使用されます)。

- **メール ツール** — フォルダーの一覧表示、メッセージの一覧表示と検索、メッセージの読み取り、メールの送信、
  既読/未読の設定、分類と重要度の設定、削除 (*削除済みアイテム* へ移動。復元可能で、**決して**完全には
  削除されません)。
- **予定表ツール** — 期間による予定の一覧表示、予定の読み取り、予定の作成/変更/削除。

- **権限管理** — アカウントごとに 6 つの機能を個別に設定できます:

  | 機能 | 既定値 |
  | :--- | :--- |
  | 予定表の読み取り | 常に許可 |
  | 予定表の書き込み/変更 | 毎回確認 |
  | メールの読み取り | 常に許可 |
  | メールの送信 | 毎回確認 |
  | メールの書き込み/変更 | 毎回確認 |
  | メールの削除 | 毎回確認 |


## 要件

- Everywhere ホスト `1.0.0-canary` 以降 (モジュール API `1.0.0`)。

## サインイン

サインインには OAuth 2.0 認証コード フロー + PKCE を使用し、認証エンドポイントは
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize` です

- 個人用 Microsoft アカウント: すぐに使用できます。最初の同意ページに「未検証」の公開元の注意が表示されますが、
  これは想定どおりです。確認して続行してください。

- 職場/学校アカウント: このアプリは Microsoft の公開元検証を完了していないため、ほとんどの組織ではメンバー
  自身による同意がブロックされ、「管理者の承認が必要」と表示されます。使用するには、所属組織の IT 管理者に
  このアプリの承認を依頼してください。

要求する委任されたスコープ: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`。
`Mail.ReadWrite` はメールの読み取り、変更、削除をカバーし、`Calendars.ReadWrite` は予定表の読み取りと書き込みを
カバーします。上記の表のより細かいポリシーは、トークン自体ではなくモジュール側で適用されます。

認証コールバックは、ループバック アドレスにのみバインドされた一時的なリスナーで受信されます。アクセス
トークンと更新トークンは、ホストのシークレット ストアを通じてシステムの資格情報ストアに保存され、モジュールの
設定ファイルには**書き込まれません**。

## 機能とネットワークの開示

- **ネットワーク**: モジュールは `login.microsoftonline.com` (サインインとトークンの更新) および
  `graph.microsoft.com` (メールと予定表のデータ) へ HTTPS リクエストを送信します。サインイン中はシステムの
  ブラウザーを開き、サインインの間だけ `localhost` にループバック TCP ポートをバインドします。
- **ローカル ファイル**: モジュールが読み書きするのは自身のデータ ディレクトリ内の `settings.json` のみです。
  トークンはシステムの資格情報ストアに保存されます。
- **テレメトリなし**: 上記の Microsoft へのリクエストを除き、モジュールは何も収集または送信しません。

## ビルド

1. `Everywhere.local.props.example` を `Everywhere.local.props` にコピーし、`EverywhereHost` を
   `mod-host.json` を含む Everywhere のインストール ディレクトリに向けます。
2. ビルドしてパッケージ化します:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. 生成された
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` を Everywhere の **Mods** ページでインポートします。

## ライセンス

AGPL-3.0-only。詳細は [LICENSE](../../../LICENSE) を参照してください。
