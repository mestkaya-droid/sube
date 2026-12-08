@echo off
title Tokat S3 Buro - AG MODU (10.137.15.201)

echo.
echo  ============================================================
echo       Tokat S3 Buro Analiz ve Raporlama Programi
echo       AG MODU - 10.137.15.201:5121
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

:: S3 Yerel Sistem (Ollama) modelleri ve servisi
if exist "%~dp0models\manifests" (
    set "OLLAMA_MODELS=%~dp0models"
    echo  [YEREL SISTEM] S3/models aktif.
) else if exist "%~dp0.ollama\models\manifests" (
    set "OLLAMA_MODELS=%~dp0.ollama\models"
    echo  [YEREL SISTEM] S3/.ollama aktif.
)
tasklist /fi "imagename eq ollama.exe" 2>nul | findstr /i "ollama.exe" >nul
if %errorlevel% neq 0 (
    if exist "%~dp0ollama\ollama.exe" (
        start "" /min "%~dp0ollama\ollama.exe" serve
    ) else if exist "%LOCALAPPDATA%\Programs\Ollama\ollama.exe" (
        start "" /min "%LOCALAPPDATA%\Programs\Ollama\ollama.exe" serve
    )
)

:: Derlenmis surum (dist) yoksa derle
if not exist "dist\index.html" (
    echo  [BILGI] Uygulama derleniyor, lutfen bekleyin...
    call node node_modules\vite\bin\vite.js build
)

echo  [BILGI] Sunucu baslatiliyor...
echo  [ADRES] http://localhost:5121 veya http://10.137.15.201:5121
echo  Kapatmak icin bu pencereyi kapatin veya Ctrl+C'ye basin.
echo.

:: Tarayiciyi baslat
start http://localhost:5121

:: Derlenmis surumu sunar (hizli, kilitlenme yapmaz)
call node node_modules\vite\bin\vite.js preview --port 5121 --strictPort
pause
