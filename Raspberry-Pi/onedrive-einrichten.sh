#!/bin/bash
# OneDrive für die tägliche Sicherung verbinden (einmalig).
# Aufruf OHNE sudo:  bash onedrive-einrichten.sh
set -uo pipefail
GRUEN='\033[1;32m'; GELB='\033[1;33m'; ROT='\033[1;31m'; NORMAL='\033[0m'

if [ "$(id -u)" -eq 0 ]; then echo -e "${ROT}Bitte OHNE sudo starten:  bash onedrive-einrichten.sh${NORMAL}"; exit 1; fi

# Ältere rclone-Versionen (z. B. 1.60 aus Raspberry Pi OS) können bei OneDrive nicht mehr hochladen ("Unauthenticated")
RV=$(rclone version 2>/dev/null | head -1 | sed -nE 's/^rclone v([0-9]+)\.([0-9]+).*/\1 \2/p')
read -r RMAJ RMIN <<< "${RV:-0 0}"
if [ "$RMAJ" -lt 1 ] || { [ "$RMAJ" -eq 1 ] && [ "$RMIN" -lt 65 ]; }; then
    echo -e "${GELB}rclone ist zu alt oder fehlt – das aktuelle wird jetzt installiert (ggf. Pi-Passwort eingeben).${NORMAL}"
    sudo apt-get remove -y -qq rclone >/dev/null 2>&1
    curl -fsSL https://rclone.org/install.sh | sudo bash >/dev/null
    rclone version | head -1
fi

cat <<'TEXT'

  OneDrive mit dem Raspberry Pi verbinden
  =======================================

  VORHER am Windows-PC (einmalig):
    1. PowerShell öffnen und eingeben:   winget install Rclone.Rclone
    2. PowerShell schließen, neu öffnen und eingeben:   rclone authorize "onedrive"
    3. Im Browser mit deinem Microsoft-Konto anmelden und "Zugriff erlauben".
    4. In der PowerShell erscheint ein langer Text zwischen
          Paste the following into your remote machine --->
          <---End paste
       Diesen Text (beginnt mit { und endet mit }) markieren und kopieren.

  Gleich fragt rclone hier einige Dinge. Antworte so:
    - "n/s/q>"  (oder "e/n/d/r/c/s/q>")  ->  n   (neues Ziel)
    - name>                      ->  onedrive
    - Storage>                   ->  onedrive
    - client_id> / client_secret> ->  einfach Enter
    - region>                    ->  1   (global)
    - Edit advanced config?      ->  n
    - Use web browser / auto config? ->  n
    - config_token>              ->  den kopierten Text vom PC einfügen, Enter
    - config_type>               ->  einfach Enter   (= 1, OneDrive Personal)
    - config_driveid>            ->  die Nummer bei  "OneDrive (personal)"
                                     (NICHT einfach Enter – die erste Zeile ist oft ein interner Bereich)
    - Drive OK?                  ->  y
    - Keep this remote?          ->  y
    - zum Schluss                ->  q   (beenden)

TEXT
read -r -p "Bereit? Enter drücken zum Starten ... " _
rclone config

echo ""
if ! rclone listremotes | grep -q '^onedrive:$'; then
    echo -e "${ROT}Es gibt noch kein Ziel namens 'onedrive'. Bitte das Skript erneut starten.${NORMAL}"
    exit 1
fi
echo "Teste den Zugriff auf OneDrive (lesen und schreiben) ..."
TEST="onedrive:3D-Druck-Verwaltung/verbindungstest.txt"
if rclone mkdir "onedrive:3D-Druck-Verwaltung/Sicherungen" && rclone mkdir "onedrive:3D-Druck-Verwaltung/Rechnungen" && rclone mkdir "onedrive:3D-Druck-Verwaltung/Belege" \
   && echo "Test $(date)" | rclone rcat "$TEST" && rclone deletefile "$TEST"; then
    echo -e "${GRUEN}OneDrive ist verbunden.${NORMAL} Erste Sicherung wird jetzt erstellt ..."
    if SICHERUNG_VERSUCHE=1 DRUCKVERWALTUNG_DATEN="$HOME/druckverwaltung-daten" /opt/druckverwaltung/sicherung.sh; then
        echo -e "${GRUEN}Fertig!${NORMAL} In deinem OneDrive liegt jetzt der Ordner '3D-Druck-Verwaltung' mit 'Sicherungen', 'Rechnungen' und 'Belege'."
        echo "Ab jetzt wird jede Nacht um ca. 2:30 Uhr automatisch gesichert."
    else
        echo -e "${GELB}Die Sicherung hat nicht geklappt (Meldung siehe oben).${NORMAL}"
        echo "Wurde installieren.sh schon ausgeführt? Sonst die Meldung oben prüfen (Anleitung Kapitel 12)."
    fi
else
    echo -e "${ROT}Zugriff auf OneDrive fehlgeschlagen (Meldung siehe oben).${NORMAL}"
    echo "Neu versuchen:  rclone config delete onedrive   und dann dieses Skript erneut starten."
    exit 1
fi
