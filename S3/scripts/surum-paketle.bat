@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul 2>&1
title Tokat TEKOP - Surum Paketle

cd /d "%~dp0.."
echo Proje derleniyor ve paketleniyor...
echo.

call npm run paketle

if errorlevel 1 (
  echo.
  echo HATA: Paketleme işlemi başarısız oldu!
  pause
  exit /b 1
)

echo.
pause
