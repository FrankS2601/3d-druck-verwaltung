#!/bin/bash
# Eine Sicherung zurückspielen.
# Aufruf: sudo bash wiederherstellen.sh onedrive    Datenbank-Sicherung aus OneDrive wählen (fehlende Belege/PDFs auf Wunsch ergänzen)
#    oder sudo bash wiederherstellen.sh komplett    nach Totalausfall / neuem Pi: Datenbank UND alle Belege und Rechnungs-PDFs aus OneDrive
#    oder sudo bash wiederherstellen.sh /pfad/zur/datei.db   eine heruntergeladene Sicherung
# Vorher wird der aktuelle Stand gesichert; vorhandene Belege/PDFs werden nie überschrieben (nur fehlende ergänzt).
set -euo pipefail
[ "$(id -u)" -eq 0 ] || { echo "Bitte mit sudo starten."; exit 1; }
NUTZER="${SUDO_USER:?Bitte als normaler Benutzer mit sudo starten}"
HEIM="$(getent passwd "$NUTZER" | cut -d: -f6)"
DATEN="${DRUCKVERWALTUNG_DATEN:-$HEIM/druckverwaltung-daten}"
ZIEL="${RCLONE_ZIEL:-onedrive:3D-Druck-Verwaltung}"
QUELLE="${1:-}"
[ -n "$QUELLE" ] || { echo "Aufruf: sudo bash wiederherstellen.sh <onedrive | komplett | datei.db>"; exit 1; }

DATEIEN="nein"            # Belege und Rechnungs-PDFs aus OneDrive ergänzen?
if [ "$QUELLE" = "komplett" ]; then
    DATEIEN="ja"
    QUELLE="onedrive"
fi

onedrive_pruefen() {
    sudo -u "$NUTZER" rclone listremotes 2>/dev/null | grep -q '^onedrive:$' || {
        echo "OneDrive ist auf diesem Pi noch nicht eingerichtet."
        echo "Zuerst:  bash ~/Raspberry-Pi/onedrive-einrichten.sh   – dann diesen Befehl noch einmal."
        exit 1; }
}

if [ "$QUELLE" = "onedrive" ]; then
    onedrive_pruefen
    echo "Sicherungen in OneDrive (neueste oben):"
    mapfile -t LISTE < <(sudo -u "$NUTZER" rclone lsf -R --files-only "$ZIEL/Sicherungen" --include 'daten_*.db' \
                         | awk -F/ '{print $NF "\t" $0}' | sort -r | cut -f2 | head -40)
    [ ${#LISTE[@]} -gt 0 ] || { echo "Keine Sicherungen gefunden."; exit 1; }
    for i in "${!LISTE[@]}"; do echo "  $((i+1))) ${LISTE[$i]}"; done
    read -r -p "Nummer wählen [1 = neueste]: " N
    N="${N:-1}"
    [[ "$N" =~ ^[0-9]+$ ]] && [ "$N" -ge 1 ] && [ "$N" -le ${#LISTE[@]} ] || { echo "Ungültige Nummer."; exit 1; }
    DATEI="${LISTE[$((N-1))]}"
    TMP="$(mktemp -d)"
    chown "$NUTZER" "$TMP"
    QUELLE="$TMP/$(basename "$DATEI")"
    echo "Lade $DATEI …"
    sudo -u "$NUTZER" rclone copyto "$ZIEL/Sicherungen/$DATEI" "$QUELLE"
    if [ "$DATEIEN" = "nein" ]; then
        read -r -p "Fehlende Belege und Rechnungs-PDFs aus OneDrive ergänzen? Vorhandene bleiben unverändert. (J/n) " A
        [[ "$A" =~ ^[nN] ]] || DATEIEN="ja"
    fi
fi
[ -f "$QUELLE" ] || { echo "Datei nicht gefunden: $QUELLE"; exit 1; }
[ "$(sqlite3 "$QUELLE" 'PRAGMA integrity_check;')" = "ok" ] || { echo "Die Sicherung ist beschädigt."; exit 1; }

read -r -p "Aktuelle Daten durch '$(basename "$QUELLE")' ersetzen? (j/N) " OK
[[ "$OK" =~ ^[jJyY]$ ]] || { echo "Abgebrochen – nichts geändert."; exit 0; }
systemctl stop druckverwaltung
mkdir -p "$DATEN/Sicherungen"
[ -f "$DATEN/daten.db" ] && cp "$DATEN/daten.db" "$DATEN/Sicherungen/vor_wiederherstellung_$(date +%F_%H-%M).db"
rm -f "$DATEN/daten.db-wal" "$DATEN/daten.db-shm"
cp "$QUELLE" "$DATEN/daten.db"
chown "$NUTZER":"$NUTZER" "$DATEN" "$DATEN/daten.db"

if [ "$DATEIEN" = "ja" ]; then
    echo "Hole Rechnungs-PDFs und Belege aus OneDrive (nur fehlende – das kann etwas dauern) …"
    for paar in "Rechnungen:Rechnungsarchiv" "Belege:Belege" "Auftragsdateien:Auftragsdateien"; do
        von="${paar%%:*}"; nach="${paar##*:}"
        mkdir -p "$DATEN/$nach"
        chown "$NUTZER":"$NUTZER" "$DATEN/$nach"
        if sudo -u "$NUTZER" rclone lsf "$ZIEL/$von" >/dev/null 2>&1; then
            sudo -u "$NUTZER" rclone copy "$ZIEL/$von" "$DATEN/$nach" --ignore-existing --log-level ERROR
            echo "  $nach: $(find "$DATEN/$nach" -type f | wc -l) Dateien vorhanden"
        else
            echo "  $von: in OneDrive nicht gefunden – übersprungen"
        fi
    done
    chown -R "$NUTZER":"$NUTZER" "$DATEN/Rechnungsarchiv" "$DATEN/Belege" "$DATEN/Auftragsdateien" 2>/dev/null || true
fi

systemctl start druckverwaltung
echo
echo "Wiederhergestellt. Der bisherige Stand liegt zur Sicherheit in $DATEN/Sicherungen/."
if [ "$DATEIEN" = "ja" ]; then
    echo "Hinweis nach einem neuen Pi: Drucker (Einstellungen → Drucker) neu eintragen – die Zugangscodes werden"
    echo "absichtlich nicht gesichert. Neues Zertifikat: am PC einfach neu anmelden (das Programm holt es nach Rückfrage),"
    echo "am iPad das alte Profil löschen und das neue laden (Anleitung Kapitel 25). Anmelden mit deinen ALTEN Passwörtern."
fi
