#!/bin/bash
# 3D-Druck-Verwaltung – Update einspielen, das der Inhaber in der Web-App / im PC-Programm hochgeladen hat.
#
# Läuft als root über den Systemdienst druckverwaltung-update.service. Der startet, sobald der Server die Datei
# <Daten>/Update/auftrag.json ablegt (druckverwaltung-update.path). Ablauf:
#   Paket sicher auspacken und prüfen → Datenbank sichern → altes Programm aufheben → installieren.sh ausführen
#   → prüfen, ob der Server mit der neuen Version antwortet → sonst altes Programm zurück.
# Danach liegt das Windows-Programm als windows.zip bereit; die PCs holen es sich beim nächsten Start selbst.
#
# Alles steht in einer Funktion, damit bash das Skript komplett einliest, bevor es (durch installieren.sh)
# durch eine neue Fassung ersetzt wird.

haupt() {
    set -uo pipefail
    local NUTZER="${DV_NUTZER:?}" DATEN="${DRUCKVERWALTUNG_DATEN:?}" PROG="${DRUCKVERWALTUNG_PROG:-/opt/druckverwaltung}"
    local PORT="${DV_PORT:-8080}"
    local U="$DATEN/Update"
    local HEIM; HEIM="$(getent passwd "$NUTZER" | cut -d: -f6)"
    [ -f "$U/auftrag.json" ] || exit 0
    mv -f "$U/auftrag.json" "$U/auftrag.laeuft"          # sonst startet der Pfad-Auslöser gleich wieder
    exec >>"$U/update.log" 2>&1
    echo; echo "===== $(date '+%F %T') Update startet ====="

    status() {   # status <zustand> <meldung> [version]
        python3 -I - "$U" "$1" "$2" "${3:-}" <<'PY'
import json, os, sys, time
u, zustand, meldung, version = sys.argv[1:5]
d = dict(zustand=zustand, meldung=meldung, seit=time.time())
if version:
    d["version"] = version
open(os.path.join(u, "status.json.teil"), "w", encoding="utf-8").write(json.dumps(d))
os.replace(os.path.join(u, "status.json.teil"), os.path.join(u, "status.json"))
PY
        chown "$NUTZER":"$NUTZER" "$U/status.json" 2>/dev/null || true
        echo "[$1] $2"
    }
    server_version() {
        python3 -I -c "import json,urllib.request;print(json.load(urllib.request.urlopen('http://127.0.0.1:$PORT/api/status',timeout=4))['version'])" 2>/dev/null
    }

    local ARBEIT; ARBEIT="$(mktemp -d /var/tmp/dv-update.XXXXXX)"
    trap "rm -rf '$ARBEIT'; rm -f '$U/paket.zip' '$U/auftrag.laeuft'" EXIT   # Werte jetzt einsetzen (lokale Variablen)
    status laeuft "Update wird ausgepackt und geprüft …"

    # 1. Auspacken – nur normale Dateien, keine Verknüpfungen, keine Pfade außerhalb des Arbeitsordners
    local WURZEL
    if ! WURZEL="$(python3 -I - "$U/paket.zip" "$ARBEIT" <<'PY'
import os, stat, sys, zipfile
paket, ziel = sys.argv[1], os.path.realpath(sys.argv[2])
z = zipfile.ZipFile(paket)
for i in z.infolist():
    n = i.filename.replace("\\", "/")
    if n.startswith("/") or ".." in n.split("/") or stat.S_ISLNK(i.external_attr >> 16):
        sys.exit("ungültiger Eintrag im Paket: " + n)
    p = os.path.realpath(os.path.join(ziel, n))
    if not p.startswith(ziel + os.sep):
        sys.exit("ungültiger Pfad im Paket: " + n)
    if n.endswith("/"):
        os.makedirs(p, exist_ok=True)
        continue
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with z.open(i) as q, open(p, "wb") as w:
        while True:
            b = q.read(1 << 20)
            if not b:
                break
            w.write(b)
for wurzel, ordner, dateien in os.walk(ziel):
    if "installieren.sh" in dateien and os.path.basename(wurzel) == "Raspberry-Pi" \
            and os.path.isfile(os.path.join(wurzel, "druckserver", "server.py")):
        print(os.path.dirname(wurzel))
        break
else:
    sys.exit("Ordner Raspberry-Pi mit installieren.sh fehlt")
PY
)"; then
        status fehler "Das Paket ist beschädigt oder unvollständig – nichts geändert."
        return 1
    fi
    local NEU ALT
    NEU="$(grep -m1 -oP '^VERSION = "\K[\d.]+' "$WURZEL/Raspberry-Pi/druckserver/server.py" || true)"
    ALT="$(grep -m1 -oP '^VERSION = "\K[\d.]+' "$PROG/server.py" 2>/dev/null || echo "?")"
    [ -n "$NEU" ] || { status fehler "Im Paket fehlt die Versionsnummer – nichts geändert."; return 1; }
    echo "alt: $ALT  neu: $NEU"

    # 2. Datenbank sichern
    status laeuft "Datenbank wird gesichert …" "$NEU"
    mkdir -p "$DATEN/Sicherungen"
    local SICH="$DATEN/Sicherungen/vor_update_${ALT}_$(date +%F_%H-%M).db"
    if [ -f "$DATEN/daten.db" ]; then
        sqlite3 "$DATEN/daten.db" ".backup '$SICH'" || { status fehler "Die Datenbank ließ sich nicht sichern – Update abgebrochen, nichts geändert."; return 1; }
        chown "$NUTZER":"$NUTZER" "$SICH"
    fi

    # 3. Altes Programm aufheben (für den Rückweg)
    rm -rf "$PROG.vorher"
    cp -a "$PROG" "$PROG.vorher"

    # 4. Installieren (ohne Rückfragen)
    status laeuft "Version $NEU wird installiert – der Server ist kurz nicht erreichbar …" "$NEU"
    chown -R "$NUTZER":"$NUTZER" "$ARBEIT"
    local OK=0
    if SUDO_USER="$NUTZER" DV_UNBEAUFSICHTIGT=1 bash "$WURZEL/Raspberry-Pi/installieren.sh" </dev/null; then
        local i
        for i in $(seq 1 30); do
            [ "$(server_version)" = "$NEU" ] && { OK=1; break; }
            sleep 2
        done
    fi

    if [ "$OK" != 1 ]; then
        echo "Neue Version antwortet nicht – zurück auf $ALT"
        systemctl stop druckverwaltung 2>/dev/null || true
        rm -rf "$PROG"
        mv "$PROG.vorher" "$PROG"
        systemctl start druckverwaltung 2>/dev/null || true
        sleep 3
        status fehler "Version $NEU ließ sich nicht starten. Die alte Version $ALT läuft wieder, die Daten sind unverändert (Sicherung: $(basename "$SICH")). Details: Update/update.log" "$NEU"
        return 1
    fi
    rm -rf "$PROG.vorher"

    # 5. Ordner ~/Raspberry-Pi auffrischen (für wiederherstellen.sh & Co.) und Windows-Paket für die PCs ablegen
    if [ -n "$HEIM" ] && [ -d "$HEIM" ]; then
        rm -rf "$HEIM/Raspberry-Pi.neu"
        cp -r "$WURZEL/Raspberry-Pi" "$HEIM/Raspberry-Pi.neu" && chown -R "$NUTZER":"$NUTZER" "$HEIM/Raspberry-Pi.neu" \
            && rm -rf "$HEIM/Raspberry-Pi" && mv "$HEIM/Raspberry-Pi.neu" "$HEIM/Raspberry-Pi"
    fi
    if [ -f "$WURZEL/Windows-Setup/setup/programm/druckverwaltung.pyw" ]; then
        local WV
        WV="$(grep -m1 -oP "^\\\$Version\s*=\s*'\K[\d.]+" "$WURZEL/Windows-Setup/setup/installieren.ps1" || echo "$NEU")"
        (cd "$WURZEL" && python3 -I -m zipfile -c "$U/windows.zip.teil" Windows-Setup) \
            && mv -f "$U/windows.zip.teil" "$U/windows.zip" && echo "$WV" > "$U/windows_version.txt"
        chown "$NUTZER":"$NUTZER" "$U/windows.zip" "$U/windows_version.txt" 2>/dev/null || true
    fi
    status ok "Version $NEU ist installiert. Die PCs bieten das Update beim nächsten Programmstart an." "$NEU"
    echo "===== $(date '+%F %T') fertig ====="
    return 0
}

haupt "$@"
exit $?
