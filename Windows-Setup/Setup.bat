@echo off
chcp 65001 >nul
title 3D-Druck-Verwaltung - Installation
cd /d "%~dp0"
if not exist "%~dp0setup\installieren.ps1" (
  echo.
  echo  Bitte die ZIP-Datei zuerst entpacken:
  echo  Rechtsklick auf die ZIP-Datei - "Alle extrahieren..." - dann Setup.bat im entpackten Ordner starten.
  echo.
  pause
  exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0setup\installieren.ps1"
echo.
pause
