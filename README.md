# İş Çalıştırma Script'leri

Tekrar eden iş çalıştırma paketlerini Excel'den SQL script'i olarak üreten küçük bir web uygulaması. Ekran sekmelere
ayrılır:

| Sekme | Script | Girdi |
|---|---|---|
| **Krediler** | Ödeme Planı: kredinin taksit planını yeniden yazar | Ödeme planı Excel'i (aşağıda) |
| **YTS** | KMH Faiz Oranı Değişikliği: KMH hesaplarının borç faiz oranını değiştirir | İş biriminin hesap listesi ([aşağıda](#yts--kmh-faiz-oranı-değişikliği)) |

Ödeme planı, Retina'daki **Kredi → Ödeme Planı Script'i** ekranının (`/loan/payment-plan-script`) bağımsız hâlidir.
Aynı Excel ve aynı talep no için ürettiği script Retina'nınkiyle karakter karakter aynıdır.

- Uygulama **hiçbir veritabanına bağlanmaz**, hiçbir kayıt yapmaz. Yalnız metin üretir; script'i çalıştırmak
  kullanıcının işidir.
- Üretilen script tek transaction içinde çalışır. Kredi (şube kodu + referans no) bulunamazsa hiçbir değişiklik
  yapmadan hata verip durur. Hata olursa her şey geri alınır.
- Script'teki kullanıcı kodu `BATCH_` + talep no olur (örn. `BATCH_AB-1234567`).
- Script'in başına, üreten kullanıcı ve tarih yorum satırı olarak eklenir:

  ```sql
  -- Üreten: DOMAIN\kullanici
  -- Tarih: 2026-11-27 14:30:00
  ```

  Uygulama giriş istemez. Kullanıcı adı yalnız IIS'te Windows Authentication açıksa bilinir; kapalıysa
  `-- Üreten: (bilinmiyor)` yazılır.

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

## YTS → KMH Faiz Oranı Değişikliği

İş biriminin gönderdiği hesap listesinden script üretir. Script'in
gövdesi prod'da daha önce elle çalıştırılan KMH faiz düzeltme iş çalıştırma script'inin aynısıdır:

1. `@LIST` tablosuna hesaplar ve yeni oranlar yazılır (1000 satırda bir yeni `INSERT`; SQL Server sınırı).
2. `COR.ACCOUNT_HISTORY`'ye `AMENDMENT_TYPE = 'F'` tarihçesi (eski oran → yeni oran); UPDATE'lerden **önce** yazılır.
3. `COR.ACCOUNT.DEBIT_INTEREST_RATE` ve `COR.ACCOUNT_DETAIL.DEBIT_INTEREST_RATE_IRR` yeni orana güncellenir.

Prod script'ine göre eklenenler: listedeki bir hesap `COR.ACCOUNT` ya da `COR.ACCOUNT_DETAIL`'da yoksa script hiçbir
değişiklik yapmadan durur; her adımda etkilenen satır sayısı hesap sayısıyla karşılaştırılır, tutmazsa her şey geri
alınır; tüm adımlar tek transaction'dadır. Kullanıcı kodu her yerde `BATCH_` + talep no olur.

Excel formatı (yalnız ilk sayfa okunur):

| Hücre / kolon | İçerik |
|---|---|
| 1. satır | Başlık. A1 `ŞUBE`, B1 `HESAP NO`, C1 `EK NO`, E1 `FAİZ ORANI` olmalı (büyük/küçük harf, boşluk, Türkçe karakter farkı önemsiz); kolonlar kaymışsa dosya reddedilir |
| 2. satırdan itibaren | Her satır bir hesap; **ilk boş satırda okuma biter** |
| **A** | Şube kodu |
| **B** | Hesap no |
| **C** | Ek no |
| D, F ve sonrası | Okunmaz (limit, müşteri adı, ürün…) |
| **E** | Yeni yıllık faiz oranı, yüzde olarak (41.88); iki haneye yuvarlanır |

Hatalar (boş/okunamayan değer, 0 ya da negatif oran, aynı hesap iki kez) durdurur. Uyarılar (Excel'de gizli/filtrelenmiş
satır script'e girdi, oran iki haneden fazla ondalıklı, oran %100'ün üstünde) durdurmaz.

## Lokalde çalıştırma

Gerekenler: Windows, [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0).

```powershell
dotnet run --project src/PaymentPlanScript
```

Uygulama http://localhost:5208 adresinde açılır; giriş istemez.

Testler:

```powershell
dotnet test
```

`tests/PaymentPlanScript.Tests/Fixtures/` altındaki her `<ad>__<TalepNo>.xlsx` dosyası, yanındaki
`<ad>__<TalepNo>.sql` dosyasıyla (Retina'nın aynı girdiyle ürettiği script) bayt bayt karşılaştırılır. Yeni bir
referans eklemek için Retina'daki ekrana Excel'i yükleyip script'i indirin ve iki dosyayı bu adlarla oraya koyun.
**Gerçek müşteri verisi içeren dosya repoya konmaz.**

## Erişim

Uygulama giriş istemez; adrese ulaşabilen herkes açabilir. Erişimi ağ düzeyinde (güvenlik duvarı kuralı) sınırlayın.

`appsettings.json`'daki `AllowedUsers` listesi şu an **uygulanmaz** (giriş zorunluluğu kaldırıldı).
`appsettings.json`'u sunucuda değiştirmeyin; her güncellemede üzerine yazılır.

## IIS kurulumu

Aşağıdaki komutlar **yönetici** PowerShell'inde çalıştırılır.

### 1. IIS

(Windows Authentication özelliği isteğe bağlıdır; yalnız script başlığında kullanıcı adı görünsün isteniyorsa gerekir.)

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

### 5. Kimlik doğrulama: Anonymous açık

```powershell
Set-WebConfigurationProperty -PSPath IIS:\ -Location "PaymentPlanScript" -Filter "system.webServer/security/authentication/anonymousAuthentication" -Name enabled -Value $true
Set-WebConfigurationProperty -PSPath IIS:\ -Location "PaymentPlanScript" -Filter "system.webServer/security/authentication/windowsAuthentication" -Name enabled -Value $false
```

IIS Yöneticisi'nde: site → **Kimlik Doğrulama** → *Anonim Kimlik Doğrulaması* **Etkin**,
*Windows Kimlik Doğrulaması* **Devre Dışı**. (Bu ayarlar sunucu düzeyinde kilitli olduğu için `web.config`'e konmadı.)
Script başlığında kullanıcı adı görünsün isterseniz *Windows Kimlik Doğrulaması*'nı da **Etkin** yapabilirsiniz;
anonim erişim yine açık kalır.

### 6. Güvenlik duvarı

```powershell
New-NetFirewallRule -DisplayName "PaymentPlanScript (TCP 8080)" -Direction Inbound -Protocol TCP -LocalPort 8080 -Action Allow
```

### 7. Erişim

Ağdaki bilgisayarlardan: **http://MAKINE-ADI:8080**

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
| HTTP 401 / parola soruyor | IIS'te *Anonim Kimlik Doğrulaması* kapalı; açın (5. adım) |
| Ayrıntılı hata logu | `web.config`'te `stdoutLogEnabled="true"` yapın, yayın klasöründe `logs` klasörü açın |

## Proje yapısı

```
src/PaymentPlanScript/            .NET 8 Razor Pages uygulaması
  Pages/Index.cshtml              Krediler sekmesi (ödeme planı)
  Pages/Yts.cshtml                YTS sekmesi (KMH faiz oranı değişikliği)
  Pages/Shared/_ScriptTabs.cshtml sekmeler
  Services/PaymentPlanScriptService.cs    Retina'daki servisin taşınmış hâli (hesap, uyarı, script modeli)
  Services/Kmh/                   KMH listesi okuma, doğrulama, örnek Excel, script modeli
  Services/ScriptInputs.cs        ortak dosya ve talep no kontrolleri
  Services/Excel/                 Excel okuma (DocumentFormat.OpenXml; Retina'nın veri ayıklama kuralları)
  Services/Script/                script şablonlarının işlenmesi
  Templates/payment-plan-script.sql.tpl   ödeme planı şablonu (Retina'dakinin bayt bayt aynısı, CRLF)
  Templates/kmh-interest-rate-script.sql.tpl   KMH faiz oranı şablonu (CRLF)
  web.config                      IIS (in-process, Windows auth token)
tests/PaymentPlanScript.Tests/    xUnit testleri
deploy.ps1                        güncelleme / yayın
```

Excel kütüphanesi `DocumentFormat.OpenXml` (Microsoft, MIT lisansı); ücretli lisans gerektirmez.
