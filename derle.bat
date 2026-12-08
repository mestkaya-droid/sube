@echo off
cd /d "%~dp0"
echo ===================================================
echo [DERLEME] Frontend yeniden derleniyor...
echo ===================================================
cd frontend && node node_modules\vite\bin\vite.js build && cd ..
if %errorlevel% neq 0 (
    echo [HATA] Derleme basarisiz oldu!
    pause
    exit /b 1
)
echo ===================================================
echo [BASARILI] Frontend derlemesi tamamlandi!
echo ===================================================
pause
