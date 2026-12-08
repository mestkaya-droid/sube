@echo off
title Tokat S3 Buro - GELISTIRICI MODU

echo.
echo  ============================================================
echo       Tokat S3 Buro Analiz ve Raporlama Programi
echo       GELISTIRICI MODU - localhost:5121
echo  ============================================================
echo.

cd /d "%~dp0"

:: Node.js kontrolu
where node >nul 2>&1
if errorlevel 1 (
    echo  [HATA] Node.js bulunamadi! Lutfen Node.js kurun.
    echo  https://nodejs.org
    pause
    exit /b 1
)

:: Eski veya asili kalmis port 5121 surecini temizle
for /f "tokens=5" %%a in ('netstat -aon ^| findstr :5121 ^| findstr LISTENING') do (
    taskkill /F /PID %%a >nul 2>&1
)

:: node_modules kontrolu
if not exist "node_modules\" (
    echo  [BILGI] Bagimliliklar yukleniyor, lutfen bekleyin...
    call npm install
    echo.
)

echo  [BILGI] Gelistirici sunucusu baslatiliyor...
echo  [ADRES] http://localhost:5121
echo  Kapatmak icin bu pencereyi kapatin veya Ctrl+C'ye basin.
echo.

:: Tarayiciyi baslat
start http://localhost:5121

:: Vite'i baslatir
call node node_modules\vite\bin\vite.js --port 5121 --strictPort
pause
