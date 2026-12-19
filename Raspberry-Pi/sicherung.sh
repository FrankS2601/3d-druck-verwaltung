#!/bin/bash
# Tägliche Sicherung der 3D-Druck-Verwaltung
#  - Datenbank:  Sicherungen/JJJJ/MM-Monat/daten_JJJJ-MM-TT.db   (365 Tage aufbewahrt)
#  - Belege-Archiv (Rechnungen, Angebote, Stornos, Mahnungen, E-Rechnungen):
#                Rechnungen/JJJJ/MM-Monat/...                     (nie automatisch gelöscht)
#  - Belege zu Ausgaben: Belege/JJJJ/MM-Monat/...                 (nie automatisch gelöscht)
# jeweils auf dem Pi und in OneDrive (über rclone).
# Das Ergebnis steht in sicherung_status.json – die Programme zeigen bei Problemen eine Warnung.
set -uo pipefail

DATEN="${DRUCKVERWALTUNG_DATEN:?DRUCKVERWALTUNG_DATEN fehlt}"
PROG="${DRUCKVERWALTUNG_PROG:-/opt/druckverwaltung}"
ZIEL="${RCLONE_ZIEL:-onedrive:3D-Druck-Verwaltung}"
TAGE=365
MONATE=(Januar Februar März April Mai Juni Juli August September Oktober November Dezember)
STATUS="$DATEN/sicherung_status.json"

ergebnis() {  # ergebnis <ok:true|false> <Meldung>
    local meldung="${2//\"/\'}"
    printf '{"ok": %s, "zeit": "%s", "zeitstempel": %s, "meldung": "%s"}\n' "$1" "$(date '+%d.%m.%Y %H:%M')" "$(date +%s)" "$meldung" > "$STATUS.tmp"
    if [ "$1" = "true" ]; then
        mv "$STATUS.tmp" "$STATUS"
        date '+%d.%m.%Y %H:%M' > "$DATEN/letzte_onedrive_sicherung.txt"
    else
        # Bei Fehlern den Zeitpunkt der letzten ERFOLGREICHEN Sicherung behalten
        python3 - "$STATUS" "$STATUS.tmp" <<'PY'
import json, sys
alt, neu = sys.argv[1], sys.argv[2]
d = json.load(open(neu, encoding="utf-8"))
try:
    a = json.load(open(alt, encoding="utf-8"))
    if a.get("ok"):
        d["letzte_erfolgreiche"] = a.get("zeit")
        d["zeitstempel_erfolgreich"] = a.get("zeitstempel")
    else:
        d["letzte_erfolgreiche"] = a.get("letzte_erfolgreiche")
        d["zeitstempel_erfolgreich"] = a.get("zeitstempel_erfolgreich")
except Exception:
    pass
json.dump(d, open(alt, "w", encoding="utf-8"), ensure_ascii=False)
PY
        rm -f "$STATUS.tmp"
        echo "FEHLER: $2" >&2
        exit 1
    fi
}

MONAT_NR=$(date +%m)
UNTERORDNER="$(date +%Y)/${MONAT_NR}-${MONATE[$((10#$MONAT_NR - 1))]}"
LOKAL="$DATEN/Sicherungen"
mkdir -p "$LOKAL/$UNTERORDNER" || ergebnis false "Sicherungsordner konnte nicht angelegt werden"

# 1. Datenbank sichern (konsistente Kopie, auch während der Server läuft)
DATEI="$LOKAL/$UNTERORDNER/daten_$(date +%F).db"
sqlite3 "$DATEN/daten.db" ".backup '$DATEI'" || ergebnis false "Datenbank konnte nicht kopiert werden"
[ "$(sqlite3 "$DATEI" 'PRAGMA integrity_check;')" = "ok" ] || ergebnis false "Die Sicherungskopie ist beschädigt"
find "$LOKAL" -name 'daten_*.db' -mtime +$TAGE -delete
find "$LOKAL" -mindepth 1 -type d -empty -delete

# 2. fehlende PDFs verschickter Belege ins Archiv
python3 "$PROG/server.py" --archivieren || ergebnis false "Belege konnten nicht archiviert werden"

if ! rclone listremotes 2>/dev/null | grep -q '^onedrive:$'; then
    ergebnis false "OneDrive ist noch nicht eingerichtet (onedrive-einrichten.sh) – nur lokale Sicherung erstellt"
fi

# Schutz nach einer Neuinstallation: Eine frisch installierte, noch leere Datenbank (keine Kunden,
# Rechnungen, Angebote, Ausgaben, kein Firmenname) darf die echten Sicherungen in OneDrive weder
# überschreiben (gleiches Datum) noch als „neueste“ vor ihnen stehen. Dann wird nur die Datenbank
# nicht hochgeladen – vorher wiederherstellen.sh komplett ausführen.
DB_HOCHLADEN=1
LEER=$(sqlite3 "$DATEI" "SELECT (SELECT count(*) FROM kunden)+(SELECT count(*) FROM rechnungen)+(SELECT count(*) FROM angebote)
    +(SELECT count(*) FROM ausgaben)+(SELECT count(*) FROM einstellungen WHERE schluessel='firma' AND trim(coalesce(wert,''))<>'');" 2>/dev/null || echo 1)
if [ "$LEER" = "0" ] && [ -n "$(rclone lsf -R "$ZIEL/Sicherungen" --include 'daten_*.db' --files-only 2>/dev/null | head -n1)" ]; then
    DB_HOCHLADEN=0
    rm -f "$DATEI"
    find "$LOKAL" -mindepth 1 -type d -empty -delete
    echo "HINWEIS: Die Datenbank ist noch leer (frisch installiert), in OneDrive liegen aber schon Sicherungen." >&2
    echo "         Sie werden nicht überschrieben. Zum Zurückholen:  sudo bash ~/Raspberry-Pi/wiederherstellen.sh komplett" >&2
fi

# 3. nach OneDrive kopieren (kopiert nur Neues, löscht dort nichts)
#    Bis zu 4 Versuche im Abstand von 10 Minuten – nachts trennt z. B. die FRITZ!Box kurz die Internetverbindung.
nach_onedrive() {
    { [ "$DB_HOCHLADEN" = "0" ] || rclone copy "$LOKAL" "$ZIEL/Sicherungen" --include 'daten_*.db' --log-level ERROR; } &&
    { [ ! -d "$DATEN/Rechnungsarchiv" ] || rclone copy "$DATEN/Rechnungsarchiv" "$ZIEL/Rechnungen" --include '*.{pdf,xml}' --ignore-existing --log-level ERROR; } &&
    { [ ! -d "$DATEN/Belege" ] || rclone copy "$DATEN/Belege" "$ZIEL/Belege" --log-level ERROR; } &&
    { [ ! -d "$DATEN/Auftragsdateien" ] || rclone sync "$DATEN/Auftragsdateien" "$ZIEL/Auftragsdateien" --log-level ERROR; }   # sync: gelöschte (z. B. anonymisierte Kunden) auch in OneDrive weg
}
VERSUCHE="${SICHERUNG_VERSUCHE:-4}"
GEKLAPPT=0
for VERSUCH in $(seq 1 "$VERSUCHE"); do
    if FEHLER=$(nach_onedrive 2>&1); then
        GEKLAPPT=1
        break
    fi
    echo "Versuch $VERSUCH/$VERSUCHE fehlgeschlagen: $FEHLER" >&2
    [ "$VERSUCH" -lt "$VERSUCHE" ] && sleep "${SICHERUNG_PAUSE:-600}"
done
if [ "$GEKLAPPT" != "1" ]; then
    # verständlicher Hinweis zu den häufigsten Ursachen, danach die (gekürzte) Originalmeldung
    if echo "$FEHLER" | grep -qiE "dial tcp|lookup|no such host|network is unreachable|timeout"; then
        HINWEIS="Keine Internetverbindung zu OneDrive."
    elif echo "$FEHLER" | grep -qiE "couldn.t fetch token|invalid_grant|reconnect|unauthenticated"; then
        HINWEIS="OneDrive-Anmeldung abgelaufen – onedrive-einrichten.sh erneut ausführen."
    else
        HINWEIS="Kopieren nach OneDrive fehlgeschlagen."
    fi
    ergebnis false "$HINWEIS ($VERSUCHE Versuche) – $(echo "$FEHLER" | grep -v '^[[:space:]]*$' | tail -1 | sed -E 's/^[0-9\/ :]+ (CRITICAL|ERROR) *: *//' | cut -c1-300)"
fi

# Datenbank-Sicherungen in OneDrive nach 365 Tagen löschen – Rechnungen und Belege NIE
rclone delete "$ZIEL/Sicherungen" --min-age ${TAGE}d --include 'daten_*.db' --log-level ERROR || true
rclone rmdirs "$ZIEL/Sicherungen" --leave-root --log-level ERROR || true

if [ "$DB_HOCHLADEN" = "0" ]; then
    ergebnis true "Datenbank noch leer (Neuinstallation) – Sicherungen in OneDrive nicht überschrieben"
    echo "Rechnungen und Belege abgeglichen; die Datenbank-Sicherungen in OneDrive bleiben unverändert."
    exit 0
fi
ergebnis true "Sicherung nach OneDrive: $UNTERORDNER/$(basename "$DATEI")"
echo "Sicherung nach OneDrive kopiert: $UNTERORDNER/$(basename "$DATEI")"
