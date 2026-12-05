#  3D-Druck-Verwaltung – Update für Raspberry Pi UND PC in einem Rutsch
#  Wird über Update.bat gestartet. Ablauf:
#   1. Adresse und Benutzer des Pi bestimmen (aus dem Programm übernommen, sonst druckpi.local / pi)
#   2. Beim ersten Mal einen SSH-Schlüssel einrichten (danach kein Passwort mehr nötig)
#   3. Ordner „Raspberry-Pi“ auf den Pi kopieren und dort installieren.sh ausführen
#   4. Prüfen, ob der Pi mit der neuen Version läuft
#   5. Das PC-Programm aktualisieren (Windows-Setup\setup\installieren.ps1)

$ErrorActionPreference = 'Continue'
$AppName = '3D-Druck-Verwaltung'
$Quelle  = Split-Path -Parent $MyInvocation.MyCommand.Path
$PiOrdner = Join-Path $Quelle 'Raspberry-Pi'
$Setup   = Join-Path $Quelle 'Windows-Setup\setup\installieren.ps1'
$WinOrdner = Join-Path $Quelle 'Windows-Setup'
$Konfig  = Join-Path $env:APPDATA $AppName
$Host.UI.RawUI.WindowTitle = "$AppName – Update"

function Schritt($nr, $text) { Write-Host ""; Write-Host "[$nr/5] $text" -ForegroundColor Cyan }
function Ok($text)          { Write-Host "      $text" -ForegroundColor Green }
function Info($text)        { Write-Host "      $text" }
function Abbruch($text) {
    Write-Host ""
    Write-Host "  FEHLER: $text" -ForegroundColor Red
    Write-Host ""
    exit 1
}

Write-Host ""
Write-Host "  =============================================" -ForegroundColor DarkCyan
Write-Host "     $AppName – Update (Pi und PC)" -ForegroundColor White
Write-Host "  =============================================" -ForegroundColor DarkCyan

if (-not (Test-Path (Join-Path $PiOrdner 'installieren.sh')) -or -not (Test-Path $Setup)) {
    Abbruch "Dateien nicht gefunden. Bitte die ZIP-Datei komplett entpacken und Update.bat aus dem entpackten Ordner starten."
}
foreach ($befehl in 'ssh', 'scp', 'ssh-keygen') {
    if (-not (Get-Command $befehl -ErrorAction SilentlyContinue)) {
        Abbruch "Das Programm '$befehl' fehlt. Windows-Einstellungen > System > Optionale Features > 'OpenSSH-Client' hinzufügen, dann Update.bat erneut starten."
    }
}
$Neu = ''
$m = Select-String -Path (Join-Path $PiOrdner 'druckserver\server.py') -Pattern '^VERSION = "([^"]+)"' | Select-Object -First 1
if ($m) { $Neu = $m.Matches[0].Groups[1].Value }
Info "Neue Version: $Neu"

# ------------------------------------------------------------------ 1. Adresse
Schritt 1 "Raspberry Pi finden"
$PiHost = 'druckpi.local'
$PiUser = 'pi'
$UpdateKonfig = Join-Path $Konfig 'update.json'
try {
    $v = Get-Content (Join-Path $Konfig 'verbindung.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($v.server) { $PiHost = ([uri]$v.server).Host }
} catch { }
try {
    $u = Get-Content $UpdateKonfig -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($u.host) { $PiHost = $u.host }
    if ($u.user) { $PiUser = $u.user }
} catch { }
$e = Read-Host "      Adresse des Pi [$PiHost] (Enter = übernehmen)"
if ($e.Trim()) { $PiHost = $e.Trim() }
$e = Read-Host "      Benutzername auf dem Pi [$PiUser] (Enter = übernehmen)"
if ($e.Trim()) { $PiUser = $e.Trim() }
if ($PiHost -notmatch '^[A-Za-z0-9.\-:]+$' -or $PiUser -notmatch '^[a-z_][a-z0-9_\-]*$') { Abbruch "Adresse oder Benutzername ungültig." }
New-Item -ItemType Directory -Force -Path $Konfig | Out-Null
@{ host = $PiHost; user = $PiUser } | ConvertTo-Json | Set-Content -Path $UpdateKonfig -Encoding UTF8
$Ziel = "$PiUser@$PiHost"
# ------------------------------------------------------------------ Pi schon aktuell?
# Läuft auf dem Pi schon diese Version (z. B. weil Update.bat am anderen PC gestartet wurde),
# wird der Pi übersprungen – dann braucht es weder SSH noch Passwort.
$PiAktuell = $false
$PiVersion = ''
try {
    $s = Invoke-RestMethod -Uri "http://${PiHost}:8080/api/status" -TimeoutSec 5 -UseBasicParsing
    if ($s.version) { $PiVersion = "$($s.version)" }
} catch { }
if ($Neu -and $PiVersion -eq $Neu) {
    Write-Host ""
    Ok "Der Pi läuft schon mit Version $PiVersion – er muss nicht aktualisiert werden."
    $e = Read-Host "      Pi trotzdem neu installieren? (j = ja, Enter = überspringen)"
    if ($e.Trim().ToLower() -notin @('j', 'ja')) { $PiAktuell = $true; Info "Pi übersprungen – weiter mit dem PC-Programm." }
} elseif ($PiVersion) {
    Info "Der Pi läuft mit Version $PiVersion – er wird auf $Neu aktualisiert."
}

if (-not $PiAktuell) {
    # ------------------------------------------------------------------ 2. Schlüssel
    Schritt 2 "Anmeldung am Pi (SSH-Schlüssel)"
    # Eigener Schlüssel nur für den Pi – so stört kein vorhandener Schlüssel (z. B. einer mit Passwort).
    $SshDir = Join-Path $env:USERPROFILE '.ssh'
    $Key = Join-Path $SshDir 'druckpi_ed25519'
    if (-not (Test-Path $Key)) {
        New-Item -ItemType Directory -Force -Path $SshDir | Out-Null
        & ssh-keygen -q -t ed25519 -f $Key -N '""' -C "$env:USERNAME@$env:COMPUTERNAME (3D-Druck-Verwaltung)"
        if (-not (Test-Path $Key)) { Abbruch "Der SSH-Schlüssel konnte nicht erstellt werden." }
        Ok "Schlüssel erstellt."
    }
    $SshOpt = @('-o', 'StrictHostKeyChecking=accept-new', '-o', 'ConnectTimeout=10', '-o', 'IdentitiesOnly=yes', '-i', $Key)

    $script:TestText = ''
    function PiTest {
        $out = & ssh @SshOpt -o BatchMode=yes $Ziel "true" 2>&1
        $code = $LASTEXITCODE
        $script:TestText = (($out | ForEach-Object { "$_" }) -join "`n").Trim()
        return ($code -eq 0)
    }

    if (-not (PiTest)) {
        if ($script:TestText -match 'Could not resolve|timed out|No route|Connection refused|Network is unreachable') {
            Write-Host "      $($script:TestText)" -ForegroundColor DarkGray
            Abbruch "Der Pi ist unter '$PiHost' nicht erreichbar. Ist er an und im Netz? Sonst beim nächsten Start die IP-Adresse eingeben (steht in der FRITZ!Box)."
        }
        if ($script:TestText -match 'HOST IDENTIFICATION HAS CHANGED|Host key verification failed') {
            Abbruch "Der Pi wurde neu aufgesetzt und hat eine neue Kennung. Einmal in PowerShell eingeben:  ssh-keygen -R $PiHost   – dann Update.bat erneut starten."
        }
        Info "Einmalig: Schlüssel auf den Pi übertragen. Bitte gleich das PASSWORT DES PI eingeben"
        Info "(beim Tippen erscheinen keine Zeichen – das ist normal)."
        # Schlüssel als Text übergeben, nicht per Pipe: PowerShell setzt sonst ein unsichtbares BOM-Zeichen
        # vor die Zeile, und der Pi erkennt sie nicht. Nur Typ + Schlüssel, damit nichts zu quoten ist.
        $teile = ((Get-Content "$Key.pub" -Raw) -replace '^﻿', '').Trim() -split '\s+'
        if ($teile.Count -lt 2 -or $teile[0] -ne 'ssh-ed25519' -or $teile[1] -notmatch '^[A-Za-z0-9+/=]+$') {
            Abbruch "Die Schlüsseldatei $Key.pub ist beschädigt. Bitte löschen und Update.bat erneut starten."
        }
        $Zeile = $teile[0] + ' ' + $teile[1] + ' druckverwaltung-update'
        $Befehl = 'chmod go-w ~ && mkdir -p ~/.ssh && chmod 700 ~/.ssh && touch ~/.ssh/authorized_keys && ' +
                  'sed -i ''s/^\xEF\xBB\xBF//;s/\r$//'' ~/.ssh/authorized_keys && ' +
                  '(grep -qF ''' + $teile[1] + ''' ~/.ssh/authorized_keys || echo ''' + $Zeile + ''' >> ~/.ssh/authorized_keys) && ' +
                  'chmod 600 ~/.ssh/authorized_keys'
        & ssh @SshOpt -o PubkeyAuthentication=no $Ziel $Befehl
        if ($LASTEXITCODE -ne 0) {
            Abbruch "Anmeldung mit Passwort hat nicht geklappt. Stimmen Benutzername ('$PiUser') und Passwort des Pi?"
        }
        if (-not (PiTest)) {
            if ($script:TestText -match 'bad permissions|UNPROTECTED PRIVATE KEY') {
                # Windows-Rechte der Schlüsseldatei reparieren und noch einmal versuchen
                & icacls "$Key" /inheritance:r /grant:r "$($env:USERNAME):F" | Out-Null
            }
            if (-not (PiTest)) {
                Write-Host ""
                Write-Host "      Meldung von ssh:" -ForegroundColor DarkGray
                Write-Host "      $($script:TestText)" -ForegroundColor DarkGray
                Abbruch "Der Schlüssel wurde übertragen, wird vom Pi aber nicht angenommen. Bitte die graue Meldung oben abfotografieren."
            }
        }
    }
    Ok "Verbunden mit $Ziel – ab jetzt ohne Passwort."

    # ------------------------------------------------------------------ 3. Pi aktualisieren
    Schritt 3 "Raspberry Pi aktualisieren"
    & ssh @SshOpt $Ziel "rm -rf ~/Raspberry-Pi.neu ~/Windows-Setup.neu"
    & scp @SshOpt -q -r "$PiOrdner" "${Ziel}:Raspberry-Pi.neu"
    if ($LASTEXITCODE -ne 0) { Abbruch "Kopieren auf den Pi hat nicht geklappt." }
    # Windows-Programm mitschicken: der Pi bietet es den anderen PCs beim Programmstart als Update an
    & scp @SshOpt -q -r "$WinOrdner" "${Ziel}:Windows-Setup.neu"
    if ($LASTEXITCODE -ne 0) { Info "Hinweis: Windows-Programm konnte nicht auf den Pi kopiert werden – andere PCs bekommen es dann nicht automatisch." }
    Ok "Dateien kopiert. Installation läuft (dauert 1–3 Minuten) …"
    & ssh @SshOpt -t $Ziel "rm -rf ~/Raspberry-Pi && mv ~/Raspberry-Pi.neu ~/Raspberry-Pi && (test ! -d ~/Windows-Setup.neu || (rm -rf ~/Windows-Setup && mv ~/Windows-Setup.neu ~/Windows-Setup)) && sudo bash ~/Raspberry-Pi/installieren.sh"
    if ($LASTEXITCODE -ne 0) { Abbruch "Die Installation auf dem Pi hat einen Fehler gemeldet (siehe oben)." }

    # ------------------------------------------------------------------ 4. Prüfen
    Schritt 4 "Prüfen, ob der Pi läuft"
    $laeuft = ''
    for ($i = 0; $i -lt 12 -and -not $laeuft; $i++) {
        try {
            $s = Invoke-RestMethod -Uri "http://${PiHost}:8080/api/status" -TimeoutSec 5 -UseBasicParsing
            if ($s.version) { $laeuft = $s.version }
        } catch { Start-Sleep -Seconds 5 }
    }
    if (-not $laeuft) { Info "Der Pi antwortet noch nicht – bitte in einer Minute im Browser prüfen." }
    elseif ($Neu -and $laeuft -ne $Neu) { Info "Der Pi meldet Version $laeuft (erwartet $Neu) – bitte die Meldungen oben prüfen." }
    else { Ok "Der Pi läuft mit Version $laeuft." }
}

# ------------------------------------------------------------------ 5. PC
Schritt 5 "PC-Programm aktualisieren"
& $Setup
