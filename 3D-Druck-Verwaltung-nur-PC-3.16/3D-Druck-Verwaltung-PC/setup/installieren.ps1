#  3D-Druck-Verwaltung – Installationsprogramm
#  Wird über Setup.bat gestartet. Benötigt keine Administratorrechte.
#  -Automatisch: vom Programm selbst gestartet (Update vom Raspberry Pi) – keine Rückfragen, danach Programm starten.
param([switch]$Automatisch)

$ErrorActionPreference = 'Continue'   # Fehler werden gezielt über -ErrorAction Stop / Exitcodes geprüft
$AppName   = '3D-Druck-Verwaltung'
$Version   = '3.16'
$Quelle    = Split-Path -Parent $MyInvocation.MyCommand.Path
$Ziel      = Join-Path $env:LOCALAPPDATA "Programs\$AppName"
$Daten     = Join-Path ([Environment]::GetFolderPath('MyDocuments')) $AppName
$StartMenu = Join-Path ([Environment]::GetFolderPath('Programs')) $AppName
$Desktop   = [Environment]::GetFolderPath('Desktop')

$Host.UI.RawUI.WindowTitle = "$AppName – Installation"

function Schritt($nr, $text) { Write-Host ""; Write-Host "[$nr/6] $text" -ForegroundColor Cyan }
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
& $VenvPy -m pip install --disable-pip-version-check --quiet --upgrade reportlab openpyxl pypdfium2
if ($LASTEXITCODE -ne 0) { Abbruch 'Die Module (reportlab, openpyxl, pypdfium2) konnten nicht geladen werden. Besteht eine Internetverbindung?' }
& $VenvPy -c "import reportlab, openpyxl, tkinter, sqlite3" 2>$null
if ($LASTEXITCODE -ne 0) { Abbruch 'Die Installation ist unvollständig (reportlab/openpyxl/tkinter fehlt).' }
Ok 'Fertig'

# ------------------------------------------------------------------ Datenablage: Raspberry Pi oder dieser PC
Schritt 4 'Datenablage'
$PyW  = Join-Path $Venv 'Scripts\pythonw.exe'
$EzDatei = Join-Path $env:APPDATA "$AppName\einzelplatz.json"
$ServerQuelle = Join-Path $Quelle 'server\server.py'
$Einzelplatz = $false
$ImNetz = $false
if (Test-Path $EzDatei) {
    $Einzelplatz = $true                       # bisherige Wahl beibehalten
    try { $ImNetz = [bool]((Get-Content $EzDatei -Raw | ConvertFrom-Json).im_netz) } catch {}
} elseif (Test-Path (Join-Path $Quelle 'nur-pc')) {
    # Paket „nur PC“: ohne Raspberry Pi, keine Auswahl
    $Einzelplatz = $true
    if (-not $Automatisch) {
        $n = Read-Host "      Sollen iPad oder Handy im Heimnetz darauf zugreifen können? (j/N)"
        $ImNetz = ($n -match '^[jJyY]')
    }
} elseif (-not $Automatisch -and (Test-Path $ServerQuelle)) {
    Write-Host "      Wo sollen die Daten liegen?"
    Write-Host "       [1] Auf einem Raspberry Pi im Heimnetz (mehrere PCs, iPad, Drucker-Anzeige am Pi)"
    Write-Host "       [2] Alles auf diesem PC – ohne Raspberry Pi"
    $w = Read-Host "      Auswahl (1/2, Enter = 1)"
    if ($w.Trim() -eq '2') {
        $Einzelplatz = $true
        $n = Read-Host "      Sollen iPad oder Handy im Heimnetz darauf zugreifen können? (j/N)"
        $ImNetz = ($n -match '^[jJyY]')
    }
}
if ($Einzelplatz) {
    if (-not (Test-Path $ServerQuelle)) { Abbruch 'Der Serverteil fehlt im Paket (Ordner setup\server).' }
    $ServerZiel = Join-Path $Ziel 'server'
    # Daten bewusst NICHT im Dokumente-Ordner: der liegt oft in OneDrive, und eine laufende Datenbank darf nicht
    # synchronisiert werden. Gesichert wird täglich als Kopie in den OneDrive-Ordner.
    $DatenPC = Join-Path $env:LOCALAPPDATA "$AppName\Daten"
    try {
        New-Item -ItemType Directory -Force -Path $ServerZiel, $DatenPC -ErrorAction Stop | Out-Null
        Copy-Item (Join-Path $Quelle 'server\*') $ServerZiel -Recurse -Force -ErrorAction Stop
    } catch { Abbruch "Serverteil konnte nicht kopiert werden: $($_.Exception.Message)" }
    Get-ChildItem $ServerZiel -Recurse -File | Unblock-File -ErrorAction SilentlyContinue
    $ServerPy = Join-Path $ServerZiel 'server.py'
    & $VenvPy $ServerPy --daten $DatenPC --hat-konto 2>$null
    if ($LASTEXITCODE -ne 0) {
        if ($Automatisch) { Abbruch 'Es gibt noch kein Inhaber-Konto. Bitte Setup.bat einmal von Hand ausführen.' }
        Write-Host ""
        Write-Host "      Lege jetzt DEIN Konto als Inhaber an (Benutzername, Anzeigename, Passwort mit mind. 8 Zeichen):" -ForegroundColor Yellow
        & $VenvPy $ServerPy --daten $DatenPC --konto
        if ($LASTEXITCODE -ne 0) { Abbruch 'Das Inhaber-Konto konnte nicht angelegt werden.' }
    }
    $cfg = [ordered]@{ python = $PyW; server = $ServerPy; daten = $DatenPC; port = 8080; im_netz = $ImNetz }
    New-Item -ItemType Directory -Force -Path (Split-Path $EzDatei -Parent) | Out-Null
    [IO.File]::WriteAllText($EzDatei, ($cfg | ConvertTo-Json), (New-Object System.Text.UTF8Encoding $false))
    # Eine gespeicherte Verbindung zu einem Raspberry Pi passt nicht mehr – beiseitelegen
    $Verb = Join-Path $env:APPDATA "$AppName\verbindung.json"
    if (Test-Path $Verb) {
        try {
            $s = (Get-Content $Verb -Raw | ConvertFrom-Json).server
            if ($s -and $s -notmatch '127\.0\.0\.1|localhost') { Move-Item $Verb ($Verb + '.raspberry-pi') -Force }
        } catch {}
    }
    Ok "Alles auf diesem PC. Daten: $DatenPC"
    Ok "Tägliche Sicherung in den OneDrive-Ordner (Unterordner $AppName)."
    if ($ImNetz) { Info "iPad/Handy: http://<IP dieses PCs>:8080 – Windows fragt beim ersten Start, ob Python ins Netz darf: 'Private Netzwerke' erlauben." }
} else {
    Ok 'Daten auf dem Raspberry Pi (Anleitung, Kapitel 2).'
}

# ------------------------------------------------------------------ Verknüpfungen
Schritt 5 'Verknüpfungen anlegen'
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
if ($Einzelplatz) {
    # Server beim Anmelden an Windows unsichtbar starten (iPad und tägliche Sicherung auch ohne geöffnetes Programm)
    $SArg = "`"$ServerPy`" --einzelplatz --daten `"$DatenPC`"" + $(if ($ImNetz) { ' --im-netz' } else { '' })
    Neue-Verknuepfung (Join-Path ([Environment]::GetFolderPath('Startup')) "$AppName Server.lnk") $PyW $SArg $null 'Datenteil der 3D-Druck-Verwaltung'
    Neue-Verknuepfung (Join-Path $StartMenu 'Programmdaten (ohne Pi).lnk') $DatenPC '' $null 'Datenbank, Belege, Rechnungsarchiv'
    Start-Process $PyW -ArgumentList $SArg -WorkingDirectory $Ziel -WindowStyle Hidden
}
Ok 'Desktop und Startmenü'

# ------------------------------------------------------------------ Registrierung (Apps & Features)
Schritt 6 'In Windows registrieren'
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
