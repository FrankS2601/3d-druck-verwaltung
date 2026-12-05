@echo off
chcp 65001 >nul
title 3D-Druck-Verwaltung - Update
cd /d "%~dp0"
if not exist "%~dp0Update.ps1" (
  echo.
  echo  Bitte die ZIP-Datei zuerst entpacken:
  echo  Rechtsklick auf die ZIP-Datei - "Alle extrahieren..." - dann Update.bat im entpackten Ordner starten.
  echo.
  pause
  exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Update.ps1"
echo.
pause
