#  3D-Druck-Verwaltung – Installationsprogramm
#  Wird über Setup.bat gestartet. Benötigt keine Administratorrechte.
#  -Automatisch: vom Programm selbst gestartet (Update vom Raspberry Pi) – keine Rückfragen, danach Programm starten.
param([switch]$Automatisch)

$ErrorActionPreference = 'Continue'   # Fehler werden gezielt über -ErrorAction Stop / Exitcodes geprüft
$AppName   = '3D-Druck-Verwaltung'
$Version   = '3.14'
$Quelle    = Split-Path -Parent $MyInvocation.MyCommand.Path
$Ziel      = Join-Path $env:LOCALAPPDATA "Programs\$AppName"
$Daten     = Join-Path ([Environment]::GetFolderPath('MyDocuments')) $AppName
$StartMenu = Join-Path ([Environment]::GetFolderPath('Programs')) $AppName
$Desktop   = [Environment]::GetFolderPath('Desktop')

$Host.UI.RawUI.WindowTitle = "$AppName – Installation"

function Schritt($nr, $text) { Write-Host ""; Write-Host "[$nr/5] $text" -ForegroundColor Cyan }
function Ok($text)          { Write-Host "      $text" -ForegroundColor Green }
function Info($text)        { Write-Host "      $text" }
function Abbruch($text) {
    Write-Host ""
    Write-Host "  FEHLER: $text" -ForegroundColor Red
    Write-Host ""
    if ($Automatisch) { Read-Host "  Enter drücken zum Schließen" | Out-Null }
    exit 1
}

Write-Host ""
Write-Host "  =============================================" -ForegroundColor DarkCyan
Write-Host "     $AppName $Version – Installation" -ForegroundColor White
Write-Host "  =============================================" -ForegroundColor DarkCyan
Write-Host "  Ziel:  $Ziel"
Write-Host "  Daten: $Daten  (bleiben bei Updates erhalten)"

if (-not (Test-Path (Join-Path $Quelle 'programm\druckverwaltung.pyw'))) {
    Abbruch "Programmdateien nicht gefunden. Bitte die ZIP-Datei zuerst komplett entpacken (Rechtsklick > Alle extrahieren) und Setup.bat aus dem entpackten Ordner starten."
}

# ------------------------------------------------------------------ Python
function Finde-Python {
    $kandidaten = New-Object System.Collections.Generic.List[string]
    if (Get-Command py -ErrorAction SilentlyContinue) {
        try {
            $p = & py -3 -c "import sys; print(sys.executable)" 2>$null
            if ($LASTEXITCODE -eq 0 -and $p) { $kandidaten.Add($p.Trim()) }
        } catch {}
    }
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source -notlike '*\WindowsApps\*') { $kandidaten.Add($cmd.Source) }
    Get-ChildItem "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe", "$env:ProgramFiles\Python3*\python.exe" -ErrorAction SilentlyContinue |
        Sort-Object FullName -Descending | ForEach-Object { $kandidaten.Add($_.FullName) }
    foreach ($k in $kandidaten) {
        if (-not (Test-Path $k)) { continue }
        try {
            & $k -c "import sys, tkinter, venv; assert sys.version_info >= (3, 9)" 2>$null
            if ($LASTEXITCODE -eq 0) { return $k }
        } catch {}
    }
    return $null
}

Schritt 1 'Python suchen'
$Python = Finde-Python
if (-not $Python) {
    Info 'Python wurde nicht gefunden – es wird jetzt installiert (ca. 30 MB) ...'
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        & winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements
        $env:Path = [Environment]::GetEnvironmentVariable('Path', 'User') + ';' + [Environment]::GetEnvironmentVariable('Path', 'Machine')
        $Python = Finde-Python
    }
    if (-not $Python) {
        Write-Host ""
        Write-Host "  Python konnte nicht automatisch installiert werden." -ForegroundColor Yellow
        Write-Host "  Bitte so vorgehen:"
        Write-Host "   1. Auf der sich öffnenden Seite Python herunterladen und starten."
        Write-Host "   2. Im ersten Fenster unten den Haken bei 'Add python.exe to PATH' setzen."
        Write-Host "   3. 'Install Now' klicken."
        Write-Host "   4. Danach Setup.bat noch einmal starten."
        Start-Process 'https://www.python.org/downloads/windows/'
        exit 1
    }
}
$PyVersion = (& $Python --version) 2>&1
Ok "Gefunden: $PyVersion"

# ------------------------------------------------------------------ Dateien
Schritt 2 'Programm kopieren'
try {
    Get-Process pythonw -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$Ziel*" } | Stop-Process -Force
} catch {}
try {
    New-Item -ItemType Directory -Force -Path $Ziel -ErrorAction Stop | Out-Null
    Copy-Item (Join-Path $Quelle 'programm\*') $Ziel -Recurse -Force -ErrorAction Stop
    Copy-Item (Join-Path $Quelle 'deinstallieren.ps1') $Ziel -Force -ErrorAction Stop
} catch { Abbruch "Dateien konnten nicht kopiert werden (läuft das Programm noch?): $($_.Exception.Message)" }
$Anleitung = Join-Path (Split-Path $Quelle -Parent) 'Anleitung.pdf'
if (Test-Path $Anleitung) { Copy-Item $Anleitung $Ziel -Force }
Get-ChildItem $Ziel -Recurse -File | Unblock-File -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force -Path $Daten | Out-Null
Ok "Kopiert nach $Ziel"

# ------------------------------------------------------------------ Umgebung
Schritt 3 'Programmumgebung einrichten (PDF- und Excel-Modul laden, Internet nötig)'
$Venv = Join-Path $Ziel 'venv'
$VenvPy = Join-Path $Venv 'Scripts\python.exe'
if (-not (Test-Path $VenvPy)) {
    & $Python -m venv $Venv
    if ($LASTEXITCODE -ne 0) { Abbruch 'Die Programmumgebung konnte nicht erstellt werden.' }
}
& $VenvPy -m pip install --disable-pip-version-check --quiet --upgrade reportlab openpyxl
if ($LASTEXITCODE -ne 0) { Abbruch 'Die Module (reportlab, openpyxl) konnten nicht geladen werden. Besteht eine Internetverbindung?' }
& $VenvPy -c "import reportlab, openpyxl, tkinter, sqlite3" 2>$null
if ($LASTEXITCODE -ne 0) { Abbruch 'Die Installation ist unvollständig (reportlab/openpyxl/tkinter fehlt).' }
Ok 'Fertig'

# ------------------------------------------------------------------ Verknüpfungen
Schritt 4 'Verknüpfungen anlegen'
$PyW  = Join-Path $Venv 'Scripts\pythonw.exe'
$Main = Join-Path $Ziel 'druckverwaltung.pyw'
$Icon = Join-Path $Ziel 'app.ico'
$sh = New-Object -ComObject WScript.Shell
function Neue-Verknuepfung($pfad, $ziel, $argumente, $icon, $beschreibung) {
    $l = $sh.CreateShortcut($pfad)
    $l.TargetPath = $ziel
    $l.Arguments = $argumente
    $l.WorkingDirectory = $Ziel
    if ($icon) { $l.IconLocation = $icon }
    $l.Description = $beschreibung
    $l.Save()
}
New-Item -ItemType Directory -Force -Path $StartMenu | Out-Null
Neue-Verknuepfung (Join-Path $Desktop "$AppName.lnk") $PyW "`"$Main`"" $Icon 'Kunden, Material und Rechnungen'
Neue-Verknuepfung (Join-Path $StartMenu "$AppName.lnk") $PyW "`"$Main`"" $Icon 'Kunden, Material und Rechnungen'
if (Test-Path (Join-Path $Ziel 'Anleitung.pdf')) {
    Neue-Verknuepfung (Join-Path $StartMenu 'Anleitung.lnk') (Join-Path $Ziel 'Anleitung.pdf') '' $null 'Anleitung'
}
Neue-Verknuepfung (Join-Path $StartMenu 'Datenordner.lnk') $Daten '' $null 'Datenbank, Rechnungs-PDFs und Sicherungen'
$Uninst = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $Ziel 'deinstallieren.ps1')`""
Neue-Verknuepfung (Join-Path $StartMenu "$AppName deinstallieren.lnk") 'powershell.exe' "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $Ziel 'deinstallieren.ps1')`"" $null 'Programm entfernen'
Ok 'Desktop und Startmenü'

# ------------------------------------------------------------------ Registrierung (Apps & Features)
Schritt 5 'In Windows registrieren'
$Reg = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\$AppName"
New-Item -Path $Reg -Force | Out-Null
$werte = @{
    DisplayName = $AppName; DisplayVersion = $Version; Publisher = '3D-Druck-Verwaltung (Open Source)'
    DisplayIcon = $Icon; InstallLocation = $Ziel; UninstallString = $Uninst
}
foreach ($k in $werte.Keys) { New-ItemProperty -Path $Reg -Name $k -Value $werte[$k] -PropertyType String -Force | Out-Null }
New-ItemProperty -Path $Reg -Name NoModify -Value 1 -PropertyType DWord -Force | Out-Null
New-ItemProperty -Path $Reg -Name NoRepair -Value 1 -PropertyType DWord -Force | Out-Null
Ok 'Erscheint unter Einstellungen > Apps (zum Deinstallieren)'

Write-Host ""
Write-Host "  Installation abgeschlossen!" -ForegroundColor Green
Write-Host "  Start über das Symbol '$AppName' auf dem Desktop."
Write-Host ""
if ($Automatisch) {
    Write-Host "  Programm wird neu gestartet …"
    Start-Process $PyW -ArgumentList "`"$Main`"" -WorkingDirectory $Ziel
    Start-Sleep -Seconds 2
    exit 0
}
$antwort = Read-Host "  Programm jetzt starten? (J/n)"
if ($antwort -eq '' -or $antwort -match '^[jJyY]') { Start-Process $PyW -ArgumentList "`"$Main`"" -WorkingDirectory $Ziel }
exit 0
