<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <strong>한국어</strong> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <a href="README.tr.md">Türkçe</a></p>

# Everywhere Outlook 모드

[Everywhere](https://github.com/Sylinko/Everywhere)에서 Outlook 메일과 일정을 관리하세요.

이 모드는 Microsoft Graph를 통해 하나 이상의 Microsoft 계정을 연결하고 Everywhere 어시스턴트에 메일 및 일정
도구를 제공합니다.

## 기능

- **계정 관리** — 원하는 만큼 Microsoft 계정을 연결할 수 있으며, 그중 하나가 기본 계정입니다
  (도구 호출에서 계정을 지정하지 않으면 사용됨).

- **메일 도구** — 폴더 나열, 메시지 나열 및 검색, 메시지 읽기, 메일 보내기, 읽음/읽지 않음 표시, 범주 및
  중요도 설정, 삭제(*지운 편지함*으로 이동, 복구 가능하며 **절대** 영구 삭제되지 않음).
- **일정 도구** — 기간별 일정 나열, 일정 읽기, 일정 만들기/수정/삭제.

- **권한 관리** — 각 계정은 여섯 가지 기능을 독립적으로 구성할 수 있습니다:

  | 기능 | 기본값 |
  | :--- | :--- |
  | 일정 읽기 | 항상 허용 |
  | 일정 쓰기/수정 | 매번 확인 |
  | 메일 읽기 | 항상 허용 |
  | 메일 보내기 | 매번 확인 |
  | 메일 쓰기/수정 | 매번 확인 |
  | 메일 삭제 | 매번 확인 |


## 요구 사항

- Everywhere 호스트 `1.0.0-canary` 이상(모드 API `1.0.0`).

## 로그인

로그인은 OAuth 2.0 권한 부여 코드 흐름 + PKCE를 사용하며, 권한 부여 엔드포인트는
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize`입니다

- 개인 Microsoft 계정: 바로 사용할 수 있습니다. 첫 동의 페이지에 "확인되지 않은" 게시자 안내가 표시되며,
  이는 정상입니다. 확인하고 계속하세요.

- 회사/학교 계정: 이 앱은 Microsoft 게시자 확인을 완료하지 않았기 때문에 대부분의 조직에서 구성원의 자체 동의를
  차단하고 "관리자 승인 필요"라고 표시합니다. 사용하려면 조직의 IT 관리자에게 이 앱을 승인해 달라고 요청하세요.

요청하는 위임된 범위: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite`는 메일 읽기, 수정, 삭제를 포함하며 `Calendars.ReadWrite`는 일정 읽기 및 쓰기를 포함합니다.
위 표의 세부 정책은 토큰 자체가 아니라 모드에서 적용합니다.

권한 부여 콜백은 루프백 주소에만 바인딩된 임시 수신기가 받습니다. 액세스 토큰과 새로 고침 토큰은 호스트
비밀 저장소를 통해 시스템 자격 증명 저장소에 보관되며 모드 설정 파일에는 **기록되지 않습니다**.

## 기능 및 네트워크 공개

- **네트워크**: 모드는 `login.microsoftonline.com`(로그인 및 토큰 갱신)과 `graph.microsoft.com`(메일 및 일정
  데이터)으로 HTTPS 요청을 보냅니다. 로그인 중에는 시스템 브라우저를 열고 로그인하는 동안에만 `localhost`에
  루프백 TCP 포트를 바인딩합니다.
- **로컬 파일**: 모드는 자체 데이터 디렉터리의 `settings.json`만 읽고 씁니다. 토큰은 시스템 자격 증명 저장소에
  보관됩니다.
- **텔레메트리 없음**: 위에 나열된 Microsoft 요청 외에 모드는 아무것도 수집하거나 전송하지 않습니다.

## 빌드

1. `Everywhere.local.props.example`을 `Everywhere.local.props`로 복사하고 `EverywhereHost`를
   `mod-host.json`이 있는 Everywhere 설치 디렉터리로 지정합니다.
2. 빌드 및 패키지:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. 생성된
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip`을 Everywhere의 **Mods** 페이지에서 가져옵니다.

## 라이선스

AGPL-3.0-only. [LICENSE](../../../LICENSE) 참조.
