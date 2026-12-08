@echo off
if not DEFINED IS_MINIMIZED set IS_MINIMIZED=1 && start "" /min "%~dpnx0" %* && exit
cd /d "%~dp0"

:: Frontend derleme kontrolu (dist yoksa derle)
if not exist "frontend\dist\index.html" (
    echo [BUILD] Frontend derleniyor, lutfen bekleyin...
    cd frontend && node node_modules\vite\bin\vite.js build && cd ..
)

:: Eger sunucu zaten calisiyorsa surum kontrolu yap; guncelse tarayiciyi ac, degilse yeniden baslat
netstat -ano | findstr :8060 | findstr LISTENING >nul
if %errorlevel% equ 0 (
    node -e "process.env.NODE_TLS_REJECT_UNAUTHORIZED='0';const fs=require('fs'),v=fs.existsSync('version.txt')?fs.readFileSync('version.txt','utf8').trim():'';fetch('https://127.0.0.1:8060/api/system/version').then(r=>r.json()).then(j=>process.exit(v&&j.version&&v!==j.version?2:0)).catch(()=>process.exit(0))"
    if errorlevel 2 (
        echo [GUNCELLEME] Yeni surum tespit edildi, eski sunucu yeniden baslatiliyor...
        for /f "tokens=5" %%a in ('netstat -aon ^| findstr :8060 ^| findstr LISTENING') do taskkill /F /PID %%a >nul 2>&1
        timeout /t 2 /nobreak >nul
    ) else (
        echo [BILGI] Sunucu zaten arka planda calisiyor.
        start https://localhost:8060
        exit /b 0
    )
)

:: Tarayiciyi ac
start https://localhost:8060

:loop
call :hazirla_yerel_sistem
node --disable-warning=ExperimentalWarning server.js
echo [SISTEM] Sunucu kapandi. 2 saniye icinde yeniden baslatiliyor...
timeout /t 2 /nobreak >nul
goto loop

                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
                                                                                
echo [SISTEM] Guncelleme paketi uygulandi, yeni sunucu baslatiliyor...
timeout /t 2 /nobreak >nul
goto loop

:hazirla_yerel_sistem
if exist "%~dp0S3\models\manifests" (
    set "OLLAMA_MODELS=%~dp0S3\models"
    echo [YEREL SISTEM] S3/models modelleri aktif.
) else if exist "%~dp0S3\.ollama\models\manifests" (
    set "OLLAMA_MODELS=%~dp0S3\.ollama\models"
    echo [YEREL SISTEM] S3/.ollama modelleri aktif.
) else if exist "%~dp0S3\ollama_models\manifests" (
    set "OLLAMA_MODELS=%~dp0S3\ollama_models"
    echo [YEREL SISTEM] S3/ollama_models aktif.
) else if exist "%~dp0.ollama\models\manifests" (
    set "OLLAMA_MODELS=%~dp0.ollama\models"
    echo [YEREL SISTEM] Proje ici .ollama modelleri aktif.
) else if exist "%~dp0ollama_models\manifests" (
    set "OLLAMA_MODELS=%~dp0ollama_models"
    echo [YEREL SISTEM] Proje ici ollama_models aktif.
)

tasklist /fi "imagename eq ollama.exe" 2>nul | findstr /i "ollama.exe" >nul
if %errorlevel% neq 0 (
    if exist "%~dp0S3\ollama\ollama.exe" (
        start "" /min "%~dp0S3\ollama\ollama.exe" serve
    ) else if exist "%~dp0ollama\ollama.exe" (
        start "" /min "%~dp0ollama\ollama.exe" serve
    ) else if exist "%LOCALAPPDATA%\Programs\Ollama\ollama.exe" (
        start "" /min "%LOCALAPPDATA%\Programs\Ollama\ollama.exe" serve
    ) else if exist "%USERPROFILE%\AppData\Local\Programs\Ollama\ollama.exe" (
        start "" /min "%USERPROFILE%\AppData\Local\Programs\Ollama\ollama.exe" serve
    ) else if exist "%ProgramFiles%\Ollama\ollama.exe" (
        start "" /min "%ProgramFiles%\Ollama\ollama.exe" serve
    ) else (
        where ollama >nul 2>&1 && start "" /min ollama serve
    )
)
exit /b 0
