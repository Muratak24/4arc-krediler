# Ödeme Planı Script'i

Ödeme planı Excel'inden, kredinin taksit planını yeniden yazan SQL script'i üreten küçük bir web uygulaması.
Retina'daki **Kredi → Ödeme Planı Script'i** ekranının (`/loan/payment-plan-script`) bağımsız hâlidir. Aynı Excel ve
aynı talep no için ürettiği script Retina'nınkiyle karakter karakter aynıdır.

- Uygulama **hiçbir veritabanına bağlanmaz**, hiçbir kayıt yapmaz. Yalnız metin üretir; script'i çalıştırmak
  kullanıcının işidir.
- Üretilen script tek transaction içinde çalışır. Kredi (şube kodu + referans no) bulunamazsa hiçbir değişiklik
  yapmadan hata verip durur. Hata olursa her şey geri alınır.
- Script'teki kullanıcı kodu `BATCH_` + talep no olur (örn. `BATCH_AB-1234567`).
- Script'in başına, üreten Windows kullanıcısı ve tarih yorum satırı olarak eklenir:

  ```sql
  -- Üreten: DOMAIN\kullanici
  -- Tarih: 2026-11-27 14:30:00
  ```

## Kullanım

1. **Örnek Excel'i İndir** ile şablonu alın. İkinci sayfa (**Açıklamalar**) her hücrenin ve kolonun kuralını anlatır.
2. Kendi ödeme planınızı ilk sayfaya yazın.
3. Excel'i seçin, **Talep No**'yu girin (harf, rakam ve tire; en fazla 20 karakter, örn. `AB-1234567`),
   **Script Üret**'e basın.
4. Özeti ve varsa uyarıları kontrol edin. Script'i **Kopyala** ya da **.sql olarak indir** ile alın.

Uyarılar (sıra numarası atlıyor, faiz formülü tutmuyor, Evet/Hayır ile tutar çelişiyor) script üretimini durdurmaz;
Excel'deki değerler olduğu gibi yazılır. Hatalar (eksik zorunlu alan, okunamayan tarih ya da sayı) durdurur ve satır
numarasıyla gösterilir.

## Excel formatı

Yalnız `.xlsx`, en fazla 10 MB. Yalnız **ilk sayfa** okunur.

| Hücre / satır | İçerik |
|---|---|
| B1 | Şube kodu (zorunlu, tam sayı) |
| B2 | Referans no (zorunlu, tam sayı) |
| B3 | Müşteri numarası (isteğe bağlı; yalnız ekranda gösterilir, script'e girmez) |
| 6. satır | Başlık satırı (boş olamaz) |
| 7. satırdan itibaren | Her satır bir taksit; **ilk boş satırda okuma biter** |

Taksit kolonları (zorunlular **kalın**):

| Kolon | Alan | Kural |
|---|---|---|
| **A** | Sıra | 1'den başlayıp birer artar, tekrar edemez |
| **B** | Dönem Başlangıç Tarihi | `gg.aa.yyyy` metin ya da Excel tarihi |
| **C** | Dönem Bitiş Tarihi | aynı |
| **D** | Ödeme Tarihi | aynı; son taksitin ödeme tarihi kredinin vadesi olur |
| E | Tahakkuk Tarihi | okunmaz |
| **F** | Faiz Gün Sayısı | olduğu gibi yazılır |
| **G** | Kalan Anapara | |
| **H** | Ödemesi Gereken Anapara | yoksa 0 |
| **I** | Ödenmesi Gereken Faiz | yoksa 0 |
| J | Ödemesi Gereken BSMV | boşsa 0 |
| K | KdvAmount | okunmaz |
| L | Ödemesi Gereken KKDF | boşsa 0 |
| M | Toplam Ödeme Tutarı | okunmaz |
| N | Endeks Faiz Oranı | boşsa 0 |
| O | Spread Faiz Oranı (%) | boşsa 0 |
| P | SpreadAdjustment | okunmaz |
| **Q** | Faiz Oranı | yıllık, yüzde olarak (36 = %36) |
| R | Endeks Oran Tarihi | boşsa script'e `NULL` |
| **S** | Hesaplanan Faiz | kalan anapara × oran × gün / 36000 ile tutmazsa uyarı; toplamı kredinin toplam faizi |
| T | Hesaplanan BSMV Tutarı | boşsa 0 |
| U | Hesaplanan KKDF Tutarı | boşsa 0 |
| V | Taksit Tutar Güncellendi mi? | Evet / Hayır / boş |
| **W** | Taksit Ödendi mi? | Evet / Hayır |
| **X** | Anapara Ödemesi Yapılacak mı? | Evet / Hayır |
| **Y** | Faiz | faiz ödemesi yapılacak mı: Evet / Hayır |
| Z–AD | Ödenen tarih, gecikme kalemleri | okunmaz |

Tutarlar iki haneye yuvarlanır (yarım yukarı). Sayılar Excel sayısı ya da metin olabilir (`1.234,56` ve `1,234.56`
ikisi de okunur). Evet/Hayır yerine `E`/`H`, `1`/`0`, `true`/`false` da kabul edilir.

## Lokalde çalıştırma

Gerekenler: Windows, [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0).

```powershell
dotnet run --project src/PaymentPlanScript
```

Uygulama http://localhost:5208 adresinde açılır. Windows oturumunuzla otomatik girilir (tarayıcı kullanıcı adı ve
parola isterse Windows hesabınızınkini girin).

Testler:

```powershell
dotnet test
```

`tests/PaymentPlanScript.Tests/Fixtures/` altındaki her `<ad>__<TalepNo>.xlsx` dosyası, yanındaki
`<ad>__<TalepNo>.sql` dosyasıyla (Retina'nın aynı girdiyle ürettiği script) bayt bayt karşılaştırılır. Yeni bir
referans eklemek için Retina'daki ekrana Excel'i yükleyip script'i indirin ve iki dosyayı bu adlarla oraya koyun.
**Gerçek müşteri verisi içeren dosya repoya konmaz.**

## Erişim kısıtlama

Anonim erişim yoktur; herkes Windows hesabıyla girer. Yalnız belirli kişilerin girmesi için sunucudaki yayın
klasöründe `appsettings.Production.json` oluşturun:

```json
{
  "PaymentPlanScript": {
    "AllowedUsers": [ "DOMAIN\\ahmet.yilmaz", "DOMAIN\\ayse.kaya" ]
  }
}
```

Liste boşsa (varsayılan) domain'deki herkes girer. Doluysa yalnız listedekiler girer (büyük/küçük harf duyarsız),
diğerleri "Yetkiniz yok" sayfası görür. Bu dosya projede olmadığı için `deploy.ps1` onu ezmez.
`appsettings.json`'u sunucuda değiştirmeyin; her güncellemede üzerine yazılır.

## IIS kurulumu

Aşağıdaki komutlar **yönetici** PowerShell'inde çalıştırılır.

### 1. IIS ve Windows Authentication

Windows Server:

```powershell
Install-WindowsFeature Web-Server, Web-Windows-Auth -IncludeManagementTools
```

Windows 10/11:

```powershell
Enable-WindowsOptionalFeature -Online -FeatureName IIS-WebServerRole, IIS-WebServer, IIS-WindowsAuthentication, IIS-ManagementConsole -All
```

### 2. .NET 8 Hosting Bundle

https://dotnet.microsoft.com/download/dotnet/8.0 sayfasından **ASP.NET Core Runtime 8.x → Windows → Hosting Bundle**
indirilip kurulur. IIS'ten **sonra** kurulmalıdır (önce kurulduysa yeniden kurun). Ardından:

```powershell
net stop was /y
net start w3svc
```

Kodu sunucuda derleyecekseniz (`deploy.ps1` öyle yapar) .NET 8 SDK ve Git de kurulu olmalı.

### 3. Uygulamayı ilk kez yayınlama

```powershell
git clone https://github.com/Muratak24/4arc-krediler.git C:\src\4arc-krediler
cd C:\src\4arc-krediler
.\deploy.ps1                       # varsayılan hedef: C:\inetpub\PaymentPlanScript
```

### 4. Uygulama havuzu ve site

```powershell
Import-Module WebAdministration

New-WebAppPool -Name "PaymentPlanScript"
Set-ItemProperty IIS:\AppPools\PaymentPlanScript -Name managedRuntimeVersion -Value ""   # "No Managed Code"

New-Website -Name "PaymentPlanScript" -Port 8080 -PhysicalPath "C:\inetpub\PaymentPlanScript" -ApplicationPool "PaymentPlanScript"
```

IIS Yöneticisi'nden yapmak için: **Uygulama Havuzları → Ekle**, ".NET CLR sürümü" = **Yönetilen Kod Yok**;
**Siteler → Web Sitesi Ekle**, bağlantı noktası 8080, fiziksel yol `C:\inetpub\PaymentPlanScript`.

### 5. Kimlik doğrulama: Anonymous kapalı, Windows açık

```powershell
Set-WebConfigurationProperty -PSPath IIS:\ -Location "PaymentPlanScript" -Filter "system.webServer/security/authentication/anonymousAuthentication" -Name enabled -Value $false
Set-WebConfigurationProperty -PSPath IIS:\ -Location "PaymentPlanScript" -Filter "system.webServer/security/authentication/windowsAuthentication" -Name enabled -Value $true
```

IIS Yöneticisi'nde: site → **Kimlik Doğrulama** → *Anonim Kimlik Doğrulaması* **Devre Dışı**,
*Windows Kimlik Doğrulaması* **Etkin**. (Bu ayarlar sunucu düzeyinde kilitli olduğu için `web.config`'e konmadı.)

### 6. Güvenlik duvarı

```powershell
New-NetFirewallRule -DisplayName "PaymentPlanScript (TCP 8080)" -Direction Inbound -Protocol TCP -LocalPort 8080 -Action Allow
```

### 7. Erişim

Ağdaki bilgisayarlardan: **http://MAKINE-ADI:8080**

Tarayıcı parola sorarsa siteyi yerel intranet bölgesine ekleyin (Internet Seçenekleri → Güvenlik → Yerel intranet →
Siteler); Edge ve Chrome bu ayarı kullanır ve Windows oturumuyla sormadan girer.

## Güncelleme

Sunucuda, reponun klasöründe:

```powershell
.\deploy.ps1
# farklı bir klasöre yayın:
.\deploy.ps1 -TargetPath D:\Sites\PaymentPlanScript
```

Script sırasıyla `git pull` yapar, hedef klasöre `app_offline.htm` koyar (uygulama "güncelleniyor" sayfası gösterir
ve dosyaları bırakır), `dotnet publish -c Release` ile yayınlar ve `app_offline.htm`'i siler. Yayın başarısız olsa
da `app_offline.htm` silinir ve script hata koduyla biter.

## Sorun giderme

| Belirti | Neden / çözüm |
|---|---|
| HTTP 500.19 | Hosting Bundle kurulu değil ya da IIS'ten önce kuruldu; yeniden kurun |
| HTTP 500.30 / 500.31 | .NET 8 çalışma zamanı yok; Hosting Bundle'ı kurun |
| Sürekli parola soruyor | Site intranet bölgesinde değil (yukarıya bakın) ya da Windows Authentication kapalı |
| "Yetkiniz yok" | Kullanıcı `AllowedUsers` listesinde değil |
| Ayrıntılı hata logu | `web.config`'te `stdoutLogEnabled="true"` yapın, yayın klasöründe `logs` klasörü açın |

## Proje yapısı

```
src/PaymentPlanScript/            .NET 8 Razor Pages uygulaması
  Pages/Index.cshtml              ekran
  Services/PaymentPlanScriptService.cs    Retina'daki servisin taşınmış hâli (hesap, uyarı, script modeli)
  Services/Excel/                 Excel okuma (DocumentFormat.OpenXml; Retina'nın veri ayıklama kuralları)
  Services/Script/                script şablonunun işlenmesi
  Templates/payment-plan-script.sql.tpl   script şablonu (Retina'dakinin bayt bayt aynısı, CRLF)
  web.config                      IIS (in-process, Windows auth token)
tests/PaymentPlanScript.Tests/    xUnit testleri
deploy.ps1                        güncelleme / yayın
```

Excel kütüphanesi `DocumentFormat.OpenXml` (Microsoft, MIT lisansı); ücretli lisans gerektirmez.
