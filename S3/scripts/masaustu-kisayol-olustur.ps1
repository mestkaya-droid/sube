# Tokat S3 Büro Analiz ve Raporlama — masaüstü ve proje klasörü kısayolu
# Kullanım: powershell -ExecutionPolicy Bypass -File scripts\masaustu-kisayol-olustur.ps1

$ErrorActionPreference = "Stop"
$projeKok = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path

$batYolu = Join-Path $projeKok "Programi-Baslat.bat"
$ikonYolu = Join-Path $projeKok "assets\kisayol-simgesi.ico"
$kisayolAdi = "Tokat S3 Büro Analiz ve Raporlama.lnk"

if (-not (Test-Path $batYolu)) {
    Write-Error "Programi-Baslat.bat bulunamadi: $batYolu"
}

$pngYolu = Join-Path $projeKok "assets\kisayol-simgesi.png"
if (Test-Path $pngYolu) {
    & (Join-Path $PSScriptRoot "ikon-olustur.ps1") -PngPath $pngYolu -IcoPath $ikonYolu
} elseif (-not (Test-Path $ikonYolu)) {
    Write-Warning "Simge dosyasi yok: $ikonYolu (varsayilan simge kullanilacak)"
    $ikonYolu = $batYolu
}

$ikonYolu = (Resolve-Path $ikonYolu).Path

function New-TokatKisayol {
    param([string]$HedefDosya)
    $WshShell = New-Object -ComObject WScript.Shell
    $kisayol = $WshShell.CreateShortcut($HedefDosya)
    $kisayol.TargetPath = $batYolu
    $kisayol.WorkingDirectory = $projeKok
    $kisayol.IconLocation = "$ikonYolu,0"
    $kisayol.Description = "Tokat S3 Büro Analiz ve Raporlama - http://localhost:5121/"
    $kisayol.WindowStyle = 1
    $kisayol.Save()
}

$hedefler = New-Object System.Collections.Generic.List[string]

$masaustuKlasik = [Environment]::GetFolderPath("Desktop")
$hedefler.Add((Join-Path $masaustuKlasik $kisayolAdi))

$oneDriveMasaustu = Join-Path $env:USERPROFILE "OneDrive\Desktop"
if ((Test-Path $oneDriveMasaustu) -and ($oneDriveMasaustu -ne $masaustuKlasik)) {
    $hedefler.Add((Join-Path $oneDriveMasaustu $kisayolAdi))
}

$hedefler.Add((Join-Path $projeKok $kisayolAdi))

Write-Host ""
Write-Host "Kisayollar olusturuluyor..." -ForegroundColor Cyan
foreach ($yol in ($hedefler | Select-Object -Unique)) {
    $klasor = Split-Path $yol -Parent
    if (-not (Test-Path $klasor)) {
        Write-Warning "Atlandi (klasor yok): $yol"
        continue
    }
    New-TokatKisayol -HedefDosya $yol
    Write-Host "  OK  $yol" -ForegroundColor Green
}

Write-Host ""
Write-Host "Proje klasoru: $projeKok" -ForegroundColor Yellow
Write-Host "Tarayici adresi: http://localhost:5121/" -ForegroundColor Cyan
Write-Host ""
Write-Host "Not: Windows bazen masaustunu OneDrive ile birlestirir." -ForegroundColor DarkGray
Write-Host "     Yukaridaki yollardan birinde kisayolu gormelisiniz." -ForegroundColor DarkGray
