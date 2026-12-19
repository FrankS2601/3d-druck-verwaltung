#!/bin/bash
# 3D-Druck-Verwaltung – Installation auf dem Raspberry Pi
# Aufruf:  sudo bash installieren.sh
# Erneut ausführen = Update (Daten und Passwort bleiben erhalten).
set -euo pipefail

GRUEN='\033[1;32m'; BLAU='\033[1;36m'; ROT='\033[1;31m'; NORMAL='\033[0m'
schritt() { echo -e "\n${BLAU}==> $1${NORMAL}"; }
fehler()  { echo -e "\n${ROT}FEHLER: $1${NORMAL}\n"; exit 1; }

[ "$(id -u)" -eq 0 ] || fehler "Bitte mit sudo starten:  sudo bash installieren.sh"
NUTZER="${SUDO_USER:-}"
[ -n "$NUTZER" ] && [ "$NUTZER" != "root" ] || fehler "Bitte als normaler Benutzer mit sudo starten (nicht als root)."
HEIM="$(getent passwd "$NUTZER" | cut -d: -f6)"
QUELLE="$(cd "$(dirname "$0")" && pwd)"
PROG=/opt/druckverwaltung
DATEN="$HEIM/druckverwaltung-daten"
PORT=8080
HTTPS_PORT=8443

[ -f "$QUELLE/druckserver/server.py" ] || fehler "druckserver/server.py nicht gefunden. Bitte den kompletten Ordner kopieren."

echo -e "${GRUEN}3D-Druck-Verwaltung – Server-Installation${NORMAL}"
echo "Benutzer: $NUTZER   Programm: $PROG   Daten: $DATEN"

schritt "1/5 Pakete installieren (dauert beim ersten Mal ein paar Minuten)"
# DV_UNBEAUFSICHTIGT=1: Aufruf durch das Selbst-Update (ohne Bildschirm, ohne Rückfragen)
UNBEAUFSICHTIGT="${DV_UNBEAUFSICHTIGT:-}"
PAKETE="python3 python3-reportlab fonts-liberation sqlite3 avahi-daemon poppler-utils openssl unattended-upgrades curl unzip"
APT_LOG="$(mktemp)"
if ! apt-get update -qq 2>"$APT_LOG"; then
    if grep -qiE "clearsigned|could not be parsed|Hash Sum mismatch|nicht analysiert" "$APT_LOG"; then
        # 3.27: beschädigte Paketlisten (z. B. nach Stromausfall oder Umzug) neu laden statt abzubrechen
        echo "Paketlisten sind beschädigt – werden neu geladen …"
        find /var/lib/apt/lists -maxdepth 1 -type f ! -name lock -delete 2>/dev/null || true
        apt-get update -qq || echo "Hinweis: Paketliste nicht aktualisiert (kein Internet?) – vorhandene Pakete werden verwendet."
    else
        echo "Hinweis: Paketliste nicht aktualisiert (kein Internet?) – vorhandene Pakete werden verwendet."
    fi
fi
rm -f "$APT_LOG"
FEHLT=""
for p in $PAKETE; do dpkg -s "$p" >/dev/null 2>&1 || FEHLT="$FEHLT $p"; done
if [ -n "$FEHLT" ]; then
    # shellcheck disable=SC2086
    DEBIAN_FRONTEND=noninteractive apt-get install -y -qq $FEHLT >/dev/null \
        || fehler "Pakete konnten nicht installiert werden:$FEHLT (Internetverbindung?)."
else
    echo "Alle nötigen Pakete sind schon installiert."
fi
# rclone direkt vom Hersteller: die Version aus Raspberry Pi OS (1.60) kann bei OneDrive nicht mehr hochladen
rclone_aktuell() {
    local v; v=$(rclone version 2>/dev/null | head -1 | sed -nE 's/^rclone v([0-9]+)\.([0-9]+).*/\1 \2/p')
    read -r MA MI <<< "${v:-0 0}"
    [ "$MA" -gt 1 ] || { [ "$MA" -eq 1 ] && [ "$MI" -ge 65 ]; }
}
if ! rclone_aktuell; then
    apt-get remove -y -qq rclone >/dev/null 2>&1 || true
    curl -fsSL https://rclone.org/install.sh | bash >/dev/null 2>&1 || true
    rclone_aktuell || fehler "rclone konnte nicht installiert werden (Internetverbindung?)."
fi
echo "rclone: $(rclone version | head -1)"
# Sicherheitsupdates für das Betriebssystem automatisch einspielen
cat > /etc/apt/apt.conf.d/20auto-upgrades <<'EOF'
APT::Periodic::Update-Package-Lists "1";
APT::Periodic::Unattended-Upgrade "1";
APT::Periodic::AutocleanInterval "7";
EOF
echo "Automatische Sicherheitsupdates: eingeschaltet."
python3 -c "import reportlab, sqlite3" || fehler "reportlab konnte nicht installiert werden."

schritt "2/5 Programm kopieren"
systemctl stop druckverwaltung 2>/dev/null || true
mkdir -p "$PROG"
rm -rf "$PROG/web"
cp -r "$QUELLE/druckserver/." "$PROG/"
cp "$QUELLE/sicherung.sh" "$QUELLE/zertifikat-erstellen.sh" "$QUELLE/bildschirm.sh" "$QUELLE/anzeige-start.sh" "$QUELLE/anzeige-einrichten.sh" "$QUELLE/ssd-umzug.sh" "$QUELLE/wiederherstellen.sh" "$QUELLE/passwort-aendern.sh" "$PROG/"
chmod 755 "$PROG"/*.sh
mkdir -p "$DATEN"
bash "$PROG/zertifikat-erstellen.sh" "$DATEN/tls" > /tmp/dv_zertifikat.txt
chown -R "$NUTZER":"$NUTZER" "$DATEN"
chmod 700 "$DATEN"

schritt "3/5 Inhaber-Konto"
if sudo -u "$NUTZER" env DRUCKVERWALTUNG_DATEN="$DATEN" python3 "$PROG/server.py" --hat-konto; then
    echo "Ein Inhaber-Konto ist vorhanden. (Ein bisheriges gemeinsames Passwort wurde zum Konto „inhaber“.)"
    echo "Weitere Benutzer legst du im Programm unter Einstellungen an."
else
    [ -z "$UNBEAUFSICHTIGT" ] || fehler "Es gibt noch kein Inhaber-Konto – bitte einmal von Hand installieren (sudo bash installieren.sh)."
    echo "Lege jetzt DEIN Konto als Inhaber an. Weitere Benutzer (Mitarbeiter, Steuerberatung) legst du später im Programm an."
    until sudo -u "$NUTZER" env DRUCKVERWALTUNG_DATEN="$DATEN" python3 "$PROG/server.py" --konto; do
        echo "Bitte noch einmal."
    done
fi

schritt "4/5 Dienst einrichten (startet automatisch beim Einschalten)"
cat > /etc/systemd/system/druckverwaltung.service <<EOF
[Unit]
Description=3D-Druck-Verwaltung (Server für PC und iPad)
After=network-online.target
Wants=network-online.target

[Service]
User=$NUTZER
Environment=DRUCKVERWALTUNG_DATEN=$DATEN
Environment=PYTHONUNBUFFERED=1
ExecStart=/usr/bin/python3 $PROG/server.py --port $PORT --https-port $HTTPS_PORT
Restart=always
RestartSec=3

[Install]
WantedBy=multi-user.target
EOF

cat > /etc/systemd/system/druckverwaltung-sicherung.service <<EOF
[Unit]
Description=3D-Druck-Verwaltung: tägliche Sicherung nach OneDrive
After=network-online.target
Wants=network-online.target

[Service]
Type=oneshot
User=$NUTZER
Environment=DRUCKVERWALTUNG_DATEN=$DATEN
Environment=DRUCKVERWALTUNG_PROG=$PROG
ExecStart=$PROG/sicherung.sh
EOF

cat > /etc/systemd/system/druckverwaltung-sicherung.timer <<EOF
[Unit]
Description=Tägliche Sicherung der 3D-Druck-Verwaltung

[Timer]
OnCalendar=*-*-* 02:30
RandomizedDelaySec=15min
Persistent=true

[Install]
WantedBy=timers.target
EOF

# rclone jede Woche aktualisieren (OneDrive ändert ab und zu seine Schnittstelle)
cat > /etc/systemd/system/druckverwaltung-rclone-update.service <<EOF
[Unit]
Description=rclone aktualisieren (für die OneDrive-Sicherung)
After=network-online.target
Wants=network-online.target

[Service]
Type=oneshot
ExecStart=/usr/bin/rclone selfupdate --stable
EOF
cat > /etc/systemd/system/druckverwaltung-rclone-update.timer <<EOF
[Unit]
Description=rclone wöchentlich aktualisieren

[Timer]
OnCalendar=Sun *-*-* 03:30
RandomizedDelaySec=30min
Persistent=true

[Install]
WantedBy=timers.target
EOF

# Selbst-Update: Der Inhaber lädt ein Update in der Web-App/im PC-Programm hoch; der Server legt es in
# $DATEN/Update ab und dieser getrennte Dienst (root) installiert es. Das Skript liegt root-eigen außerhalb
# der Daten, damit der Server es nicht verändern kann. Austausch per mv, weil es evtl. gerade selbst läuft.
mkdir -p /usr/local/lib/druckverwaltung
cp "$QUELLE/selbst-update.sh" /usr/local/lib/druckverwaltung/selbst-update.sh.neu
chown root:root /usr/local/lib/druckverwaltung/selbst-update.sh.neu
chmod 755 /usr/local/lib/druckverwaltung/selbst-update.sh.neu
mv -f /usr/local/lib/druckverwaltung/selbst-update.sh.neu /usr/local/lib/druckverwaltung/selbst-update.sh
mkdir -p "$DATEN/Update"
chown "$NUTZER":"$NUTZER" "$DATEN/Update"
cat > /etc/systemd/system/druckverwaltung-update.path <<EOF
[Unit]
Description=3D-Druck-Verwaltung: auf hochgeladene Updates warten

[Path]
PathExists=$DATEN/Update/auftrag.json
Unit=druckverwaltung-update.service

[Install]
WantedBy=multi-user.target
EOF
cat > /etc/systemd/system/druckverwaltung-update.service <<EOF
[Unit]
Description=3D-Druck-Verwaltung: hochgeladenes Update installieren

[Service]
Type=oneshot
Environment=DV_NUTZER=$NUTZER
Environment=DRUCKVERWALTUNG_DATEN=$DATEN
Environment=DRUCKVERWALTUNG_PROG=$PROG
Environment=DV_PORT=$PORT
ExecStart=/usr/local/lib/druckverwaltung/selbst-update.sh
TimeoutStartSec=30min
EOF
# Windows-Programm für die PCs bereitlegen, wenn es mitkopiert wurde (Update.bat legt es nach ~/Windows-Setup)
# (beim Selbst-Update macht das selbst-update.sh erst, wenn der neue Server läuft)
[ -n "$UNBEAUFSICHTIGT" ] || for W in "$QUELLE/../Windows-Setup" "$HEIM/Windows-Setup"; do
    if [ -f "$W/setup/programm/druckverwaltung.pyw" ]; then
        WV="$(sed -nE "s/^\\\$Version[[:space:]]*=[[:space:]]*'([0-9.]+)'.*/\1/p" "$W/setup/installieren.ps1" | head -1)"
        if [ -n "$WV" ]; then
            (cd "$W/.." && python3 -I -m zipfile -c "$DATEN/Update/windows.zip.teil" "$(basename "$W")") \
                && mv -f "$DATEN/Update/windows.zip.teil" "$DATEN/Update/windows.zip" \
                && echo "$WV" > "$DATEN/Update/windows_version.txt" \
                && chown "$NUTZER":"$NUTZER" "$DATEN/Update/windows.zip" "$DATEN/Update/windows_version.txt" \
                && echo "Windows-Programm $WV für die PCs bereitgelegt."
        fi
        break
    fi
done

systemctl daemon-reload
systemctl enable --now druckverwaltung-update.path >/dev/null
systemctl enable --now druckverwaltung.service >/dev/null
systemctl enable --now druckverwaltung-sicherung.timer >/dev/null
systemctl enable --now druckverwaltung-rclone-update.timer >/dev/null
sleep 2
systemctl is-active --quiet druckverwaltung || { journalctl -u druckverwaltung -n 20 --no-pager; fehler "Der Server startet nicht (Meldungen siehe oben)."; }

# Statusanzeige auf dem angeschlossenen Bildschirm (nur bei Raspberry Pi OS mit Desktop)
if command -v chromium-browser >/dev/null || command -v chromium >/dev/null; then
    schritt "Statusanzeige für den Bildschirm am Pi"
    DEBIAN_FRONTEND=noninteractive apt-get install -y -qq swayidle wlopm >/dev/null 2>&1 || true
    # 3.41: Hintergrundbeleuchtung des Touch-Displays für die Gruppe video schaltbar (Bildschirm aus, Touch bleibt an)
    echo 'SUBSYSTEM=="backlight", ACTION=="add", RUN+="/bin/sh -c '"'"'chgrp video /sys%p/bl_power /sys%p/brightness; chmod g+w /sys%p/bl_power /sys%p/brightness'"'"'"' \
        > /etc/udev/rules.d/99-druckanzeige-licht.rules
    udevadm control --reload 2>/dev/null; udevadm trigger --subsystem-match=backlight --action=add 2>/dev/null || true
    usermod -aG video "$NUTZER" 2>/dev/null || true
    ANZ="$HEIM/.config/autostart/druckanzeige.desktop"
    if [ -f "$ANZ" ]; then
        sudo -u "$NUTZER" env HOME="$HEIM" USER="$NUTZER" DRUCKVERWALTUNG_PROG="$PROG" bash "$PROG/anzeige-einrichten.sh" an >/dev/null
        echo "Statusanzeige ist eingeschaltet (aktualisiert)."
    elif [ -n "$UNBEAUFSICHTIGT" ]; then
        echo "Statusanzeige: unverändert (aus)."
    else
        read -r -p "Statusanzeige auf dem Bildschirm des Pi anzeigen? [J/n] " ANTWORT </dev/tty || ANTWORT="j"
        if [[ ! "$ANTWORT" =~ ^[nN] ]]; then
            sudo -u "$NUTZER" env HOME="$HEIM" USER="$NUTZER" DRUCKVERWALTUNG_PROG="$PROG" bash "$PROG/anzeige-einrichten.sh" an
        else
            echo "Übersprungen – später einschalten mit:  bash $PROG/anzeige-einrichten.sh an"
        fi
    fi
fi

schritt "5/5 Fertig"
IP="$(hostname -I | awk '{print $1}')"
echo -e "${GRUEN}Der Server läuft.${NORMAL}"
echo ""
echo "  Adresse für iPad (Safari) – verschlüsselt, nach Einrichtung des Zertifikats (Anleitung):"
echo "     https://$IP:$HTTPS_PORT      bzw. https://$(hostname).local:$HTTPS_PORT"
echo "  ohne Verschlüsselung (nur zum Einrichten):  http://$IP:$PORT"
echo ""
echo "  Im Windows-Programm als Adresse eintragen:  $IP   (oder $(hostname).local)"
echo ""
echo "  Fingerabdruck des Zertifikats (das Windows-Programm zeigt ihn beim ersten Verbinden zum Vergleich):"
echo "     $(tail -1 /tmp/dv_zertifikat.txt)"
echo ""
if findmnt -n -o SOURCE / | grep -q mmcblk; then
    echo -e "  ${ROT}Hinweis:${NORMAL} Der Pi startet von der SD-Karte. Für den Dauerbetrieb ist eine SSD zuverlässiger (Anleitung Kapitel 2)."
    echo ""
fi
if sudo -u "$NUTZER" rclone listremotes 2>/dev/null | grep -q '^onedrive:$'; then
    echo "  OneDrive-Sicherung: eingerichtet, läuft täglich um ca. 2:30 Uhr."
else
    echo -e "  ${ROT}Noch zu tun:${NORMAL} OneDrive-Sicherung einrichten mit"
    echo "     bash $QUELLE/onedrive-einrichten.sh      (ohne sudo!)"
fi
echo ""
