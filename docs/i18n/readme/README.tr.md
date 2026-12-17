<a id="readme-top"></a>

<p align="right"><a href="../../../README.md">English</a> &nbsp;|&nbsp; <a href="README.zh-hans.md">简体中文</a> &nbsp;|&nbsp; <a href="README.zh-hant.md">繁體中文</a> &nbsp;|&nbsp; <a href="README.zh-hant-hk.md">繁體中文（香港）</a> &nbsp;|&nbsp; <a href="README.ja.md">日本語</a> &nbsp;|&nbsp; <a href="README.ko.md">한국어</a> &nbsp;|&nbsp; <a href="README.de.md">Deutsch</a> &nbsp;|&nbsp; <a href="README.es.md">Español</a> &nbsp;|&nbsp; <a href="README.fr.md">Français</a> &nbsp;|&nbsp; <a href="README.it.md">Italiano</a> &nbsp;|&nbsp; <a href="README.pt-br.md">Português (Brasil)</a> &nbsp;|&nbsp; <a href="README.ru.md">Русский</a> &nbsp;|&nbsp; <strong>Türkçe</strong></p>

# Everywhere Outlook Modu

[Everywhere](https://github.com/Sylinko/Everywhere)'in Outlook e-postanızı ve takviminizi yönetmesine izin verin.

Mod, Microsoft Graph aracılığıyla bir veya daha fazla Microsoft hesabını bağlar ve Everywhere asistanları için
posta ve takvim araçları sağlar.

## Özellikler

- **Hesap yönetimi** — istediğiniz sayıda Microsoft hesabı bağlayın; bunlardan biri varsayılan hesaptır
  (bir araç çağrısı hesap belirtmediğinde kullanılır).

- **Posta araçları** — klasörleri listeleme, iletileri listeleme ve arama, iletileri okuma, posta gönderme,
  okundu/okunmadı olarak işaretleme, kategori ve önem ayarlama ve silme (*Silinmiş Öğeler* klasörüne taşıma;
  kurtarılabilir, **asla** kalıcı olarak silinmez).
- **Takvim araçları** — etkinlikleri zaman aralığına göre listeleme, etkinlikleri okuma, etkinlik oluşturma/değiştirme/silme.

- **İzin yönetimi** — her hesap altı yeteneği bağımsız olarak yapılandırabilir:

  | Yetenek | Varsayılan |
  | :--- | :--- |
  | Takvimi okuma | Her zaman izin ver |
  | Takvimi yazma/değiştirme | Her seferinde sor |
  | Postayı okuma | Her zaman izin ver |
  | Posta gönderme | Her seferinde sor |
  | Postayı yazma/değiştirme | Her seferinde sor |
  | Posta silme | Her seferinde sor |


## Gereksinimler

- Everywhere ana bilgisayarı `1.0.0-canary` veya üzeri (mod API'si `1.0.0`).

## Oturum açma

Oturum açma, yetkilendirme uç noktası
`https://login.microsoftonline.com/common/oauth2/v2.0/authorize` olan OAuth 2.0 yetkilendirme kodu akışı + PKCE kullanır

- Kişisel Microsoft hesapları: kullanıma hazırdır. İlk izin sayfasında "doğrulanmamış" yayımcı uyarısı görünür;
  bu beklenen bir durumdur, devam etmek için onaylayın.

- İş/okul hesapları: bu uygulama Microsoft yayımcı doğrulamasını tamamlamadığından çoğu kuruluş üyelerin kendi
  başına izin vermesini engeller ve "yönetici onayı gerekli" gösterir. Kullanmak için kuruluşunuzun BT yöneticisinden
  bu uygulamayı onaylamasını isteyin.

İstenen temsilci kapsamları: `offline_access Mail.ReadWrite Mail.Send Calendars.ReadWrite User.Read`.
`Mail.ReadWrite` postayı okuma, değiştirme ve silmeyi; `Calendars.ReadWrite` takvimi okuma ve yazmayı kapsar.
Yukarıdaki tablodaki daha ayrıntılı ilkeler belirteç tarafından değil, mod tarafından uygulanır.

Yetkilendirme geri çağrısı yalnızca geri döngü adresine bağlanan geçici bir dinleyici tarafından alınır. Erişim
ve yenileme belirteçleri, ana bilgisayarın gizli dizi deposu aracılığıyla sistem kimlik bilgileri deposunda
saklanır ve modun ayar dosyasına **yazılmaz**.

## Yetenek ve ağ açıklaması

- **Ağ**: mod, `login.microsoftonline.com` (oturum açma ve belirteç yenileme) ve `graph.microsoft.com` (posta ve
  takvim verileri) adreslerine giden HTTPS istekleri yapar; oturum açma sırasında sistem tarayıcısını açar ve
  yalnızca oturum açma süresince `localhost` üzerinde bir geri döngü TCP bağlantı noktası bağlar.
- **Yerel dosyalar**: mod yalnızca kendi veri dizinindeki `settings.json` dosyasını okur ve yazar; belirteçler
  sistem kimlik bilgileri deposunda saklanır.
- **Telemetri yok**: yukarıda listelenen Microsoft istekleri dışında mod hiçbir şey toplamaz veya göndermez.

## Derleme

1. `Everywhere.local.props.example` dosyasını `Everywhere.local.props` olarak kopyalayın ve `EverywhereHost`
   değerini `mod-host.json` içeren kurulu bir Everywhere dizinine yönlendirin.
2. Derleyin ve paketleyin:

   ```powershell
   dotnet build -c Release -t:EverywherePack
   ```

3. Oluşturulan
   `bin/Release/net11.0/io.github.requiem-ovo.outlook-1.0.0.zip` dosyasını Everywhere'in **Mods** sayfasında içe aktarın.

## Lisans

AGPL-3.0-only. Bkz. [LICENSE](../../../LICENSE).
