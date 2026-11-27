<#
.SYNOPSIS
    PaymentPlanScript uygulamasını günceller ve IIS klasörüne yayınlar.

.DESCRIPTION
    1. git pull ile son kodu alır.
    2. Hedef klasöre app_offline.htm koyar (IIS uygulamayı durdurur, dosyalar kilitlenmez).
    3. dotnet publish -c Release ile hedef klasöre yayınlar.
    4. app_offline.htm'i siler (uygulama ilk istekte yeniden açılır).
    Yayın başarısız olsa da app_offline.htm silinir; script hata koduyla biter.

.PARAMETER TargetPath
    Yayın klasörü. Varsayılan: C:\inetpub\PaymentPlanScript

.EXAMPLE
    .\deploy.ps1
    .\deploy.ps1 -TargetPath D:\Sites\PaymentPlanScript
#>
[CmdletBinding()]
param(
    [string]$TargetPath = "C:\inetpub\PaymentPlanScript"
)

$ErrorActionPreference = "Stop"
$repoRoot = $PSScriptRoot
$project = Join-Path $repoRoot "src\PaymentPlanScript\PaymentPlanScript.csproj"
$offline = Join-Path $TargetPath "app_offline.htm"

function Invoke-Native {
    param([string]$Description, [scriptblock]$Command)
    Write-Host "==> $Description" -ForegroundColor Cyan
    & $Command
    if ($LASTEXITCODE -ne 0) {
        throw "$Description başarısız (çıkış kodu $LASTEXITCODE)."
    }
}

Push-Location $repoRoot
try {
    Invoke-Native "git pull" { git pull --ff-only }

    if (-not (Test-Path $TargetPath)) {
        New-Item -ItemType Directory -Path $TargetPath | Out-Null
    }

    Write-Host "==> app_offline.htm oluşturuluyor: $offline" -ForegroundColor Cyan
    $html = '<!DOCTYPE html><html lang="tr"><head><meta charset="utf-8"><title>Güncelleniyor</title></head>' +
        '<body style="font-family:sans-serif;padding:2rem"><h1>Uygulama güncelleniyor</h1>' +
        '<p>Birkaç saniye sonra sayfayı yenileyin.</p></body></html>'
    [System.IO.File]::WriteAllText($offline, $html, [System.Text.UTF8Encoding]::new($false))

    # IIS'in uygulamayı kapatıp dosyaları bırakması için kısa bekleme.
    Start-Sleep -Seconds 3

    try {
        Invoke-Native "dotnet publish -c Release -o $TargetPath" {
            dotnet publish $project -c Release -o $TargetPath --nologo
        }
    }
    finally {
        if (Test-Path $offline) {
            Remove-Item $offline -Force
            Write-Host "==> app_offline.htm silindi" -ForegroundColor Cyan
        }
    }

    Write-Host "Yayın tamamlandı: $TargetPath" -ForegroundColor Green
}
finally {
    Pop-Location
}
