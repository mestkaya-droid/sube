@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul 2>&1
title Tokat S3 Büro - Surum Guncelle (Ana PC)

echo.
echo ================================================================
echo   Tokat S3 Büro Analiz ve Raporlama — Surum Guncelleme Araci
echo ================================================================
echo.

cd /d "%~dp0.."

:: Mevcut surumu package.json'dan oku
for /f "tokens=2 delims=:," %%v in ('findstr /r "\"version\"" package.json') do (
  set "MEVCUT_SURUM_HAM=%%v"
)
set "MEVCUT_SURUM=!MEVCUT_SURUM_HAM: =!"
set "MEVCUT_SURUM=!MEVCUT_SURUM:"=!"

echo Mevcut surum: !MEVCUT_SURUM!
echo.

:: Kullanicidan yeni surum al
set /p YENI_SURUM="Yeni surum numarasi girin (orn. 1.0.62): "
if "!YENI_SURUM!"=="" (
  echo Surum numarasi girilmedi. Cikiliyor.
  pause
  exit /b 1
)

:: Basit dogrulama: nokta icermeli
echo !YENI_SURUM! | findstr /r "^[0-9][0-9]*\.[0-9][0-9]*\.[0-9][0-9]*$" >nul
if errorlevel 1 (
  echo HATA: Gecersiz surum formati. X.Y.Z formatinda olmali (orn. 1.0.62)
  pause
  exit /b 1
)

echo.
echo Surum guncelleniyor: !MEVCUT_SURUM! --^> !YENI_SURUM!
echo.

:: package.json guncelle (PowerShell ile JSON guvenceli degisim)
echo [1/3] package.json guncelleniyor...
powershell -NoProfile -Command ^
  "$f='package.json'; $c=Get-Content $f -Raw -Encoding UTF8; $c=$c -replace '\"version\"\s*:\s*\"[^\"]+\"', ('\"version\": \"!YENI_SURUM!\"'); [System.IO.File]::WriteAllText($f, $c, (New-Object System.Text.UTF8Encoding($false)))"
if errorlevel 1 (
  echo HATA: package.json guncellenemedi!
  pause
  exit /b 1
)
echo     TAMAM.

:: uygulamaSurumu.js guncelle
echo [2/3] src\uygulamaSurumu.js guncelleniyor...
set "BUGUN="
for /f "tokens=2 delims==" %%d in ('wmic os get LocalDateTime /value 2^>nul') do set "DATETIME=%%d"
if defined DATETIME (
  set "GUN=!DATETIME:~6,2!"
  set "AY=!DATETIME:~4,2!"
  set "YIL=!DATETIME:~0,4!"
  set "BUGUN=!GUN!.!AY!.!YIL!"
) else (
  set "BUGUN=%DATE:~0,2%.%DATE:~3,2%.%DATE:~6,4%"
)

powershell -NoProfile -Command ^
  "$f='src\\uygulamaSurumu.js'; $c=Get-Content $f -Raw -Encoding UTF8; $c=$c -replace 'surum:\s*\"[^\"]+\"', 'surum: \"!YENI_SURUM!\"'; $c=$c -replace 'tarih:\s*\"[^\"]+\"', 'tarih: \"!BUGUN!\"'; [System.IO.File]::WriteAllText($f, $c, (New-Object System.Text.UTF8Encoding($false)))"
if errorlevel 1 (
  echo HATA: uygulamaSurumu.js guncellenemedi!
  pause
  exit /b 1
)
echo     TAMAM.

:: Programi-Baslat.bat icindeki surum mesajini da guncelle
echo [3/3] Programi-Baslat.bat guncelleniyor...
powershell -NoProfile -Command ^
  "$f='Programi-Baslat.bat'; $c=Get-Content $f -Raw -Encoding UTF8; $c=$c -replace '\(Surum [^\)]+\)', '(Surum !YENI_SURUM!)'; [System.IO.File]::WriteAllText($f, $c, (New-Object System.Text.UTF8Encoding($false)))"
echo     TAMAM.

echo.
echo ================================================================
echo   Surum !YENI_SURUM! basariyla guncellendi!
echo   Tarih: !BUGUN!
echo.
echo   Yapilacaklar:
echo   1. Programi-Baslat.bat'i yeniden calistirin (sunucu yeniden
echo      basladiginda istemciler yeni surumu gorecek)
echo   2. Istemciler "Guncelle-Ve-Baslat.bat" ile dosyalari ceksin
echo      Tarayici: http://localhost:5121/
echo ================================================================
echo.
pause
