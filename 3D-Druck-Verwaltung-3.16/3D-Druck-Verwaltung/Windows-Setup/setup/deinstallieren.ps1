#  3D-Druck-Verwaltung – Deinstallation
$AppName   = '3D-Druck-Verwaltung'
$Ziel      = Join-Path $env:LOCALAPPDATA "Programs\$AppName"
$Daten     = Join-Path ([Environment]::GetFolderPath('MyDocuments')) $AppName
$StartMenu = Join-Path ([Environment]::GetFolderPath('Programs')) $AppName
$Desktop   = [Environment]::GetFolderPath('Desktop')

Write-Host ""
Write-Host "  $AppName deinstallieren" -ForegroundColor White
Write-Host ""
$ok = Read-Host "  Programm wirklich entfernen? (j/N)"
if ($ok -notmatch '^[jJyY]') { exit 0 }

Get-Process pythonw -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$Ziel*" } | Stop-Process -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path $Desktop "$AppName.lnk") -Force -ErrorAction SilentlyContinue
Remove-Item (Join-Path ([Environment]::GetFolderPath('Startup')) "$AppName Server.lnk") -Force -ErrorAction SilentlyContinue
Remove-Item $StartMenu -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$AppName" -Recurse -Force -ErrorAction SilentlyContinue

Write-Host ""
Write-Host "  Deine Daten (Kunden, Rechnungen, PDFs, Sicherungen) liegen in:" -ForegroundColor Yellow
Write-Host "  $Daten"
$DatenPC = Join-Path $env:LOCALAPPDATA "$AppName\Daten"
if (Test-Path $DatenPC) { Write-Host "  $DatenPC   (ohne Raspberry Pi)" }
$weg = Read-Host "  Diese Daten AUCH löschen? Das kann nicht rückgängig gemacht werden! (j/N)"
if ($weg -match '^[jJyY]') {
    Remove-Item $Daten -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item (Join-Path $env:LOCALAPPDATA $AppName) -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item (Join-Path $env:APPDATA "$AppName\einzelplatz.json") -Force -ErrorAction SilentlyContinue
    Write-Host "  Daten gelöscht."
} else {
    Write-Host "  Daten bleiben erhalten."
}

# Programmordner zuletzt entfernen (dieses Skript liegt selbst darin)
Set-Location $env:TEMP
Start-Process cmd.exe -ArgumentList "/c timeout /t 2 /nobreak >nul & rmdir /s /q `"$Ziel`"" -WindowStyle Hidden
Write-Host ""
Write-Host "  Fertig – $AppName wurde entfernt." -ForegroundColor Green
Start-Sleep -Seconds 3
