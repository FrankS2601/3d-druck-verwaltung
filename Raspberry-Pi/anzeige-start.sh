#!/bin/bash
# Startet die Statusanzeige im Vollbild (wird beim Anmelden am Desktop automatisch aufgerufen).
PROG="$(cd "$(dirname "$0")" && pwd)"
# Eigene Einstellungen (bleiben bei Updates erhalten), z. B.:
#   DRUCKANZEIGE_NACHT_AB=23:00   DRUCKANZEIGE_NACHT_BIS=06:30   DRUCKANZEIGE_LEERLAUF=300
KONF="$HOME/.config/druckanzeige.conf"
if [ -f "$KONF" ]; then set -a; . "$KONF"; set +a; fi
PORT="${DRUCKANZEIGE_PORT:-8080}"
URL="http://127.0.0.1:$PORT/anzeige"
LEERLAUF="${DRUCKANZEIGE_LEERLAUF:-600}"   # Sekunden ohne Berührung, bis der Bildschirm ausgeht

# warten, bis der Server läuft
for _ in $(seq 1 60); do
    python3 -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:$PORT/api/status', timeout=2)" 2>/dev/null && break
    sleep 2
done

# Bildschirmschoner des Desktops aus, eigene Steuerung an
if [ -n "${DISPLAY:-}" ] && command -v xset >/dev/null; then xset s off; xset -dpms; xset +dpms; xset dpms 0 0 "$LEERLAUF"; fi
if [ -n "${WAYLAND_DISPLAY:-}" ] && command -v swayidle >/dev/null; then
    pkill -u "$USER" -f "swayidle.*bildschirm.sh" 2>/dev/null
    swayidle -w timeout "$LEERLAUF" "$PROG/bildschirm.sh aus" resume "$PROG/bildschirm.sh an" &
fi
pkill -u "$USER" -f "bildschirm.sh nachtwache" 2>/dev/null
"$PROG/bildschirm.sh" nachtwache &

BROWSER="$(command -v chromium-browser || command -v chromium)"
# Wayland-Desktop (Raspberry Pi OS ab Bookworm/Trixie mit labwc): Chromium ausdrücklich im Wayland-Modus starten,
# sonst sucht es einen X-Server und beendet sich sofort ("Missing X server")
GRAFIK=""
[ -n "${WAYLAND_DISPLAY:-}" ] && GRAFIK="--ozone-platform=wayland"
[ -n "$BROWSER" ] || { echo "Chromium fehlt (sudo apt install chromium)"; exit 1; }
# eigenes Profil, damit Absturz-Hinweise und Passwort-Abfragen nicht stören
PROFIL="$HOME/.config/druckanzeige-browser"
mkdir -p "$PROFIL"
sed -i 's/"exited_cleanly":false/"exited_cleanly":true/; s/"exit_type":"[^"]*"/"exit_type":"Normal"/' "$PROFIL/Default/Preferences" 2>/dev/null
exec "$BROWSER" $GRAFIK --kiosk --user-data-dir="$PROFIL" --noerrdialogs --disable-infobars --no-first-run \
     --disable-session-crashed-bubble --disable-features=Translate,TranslateUI --password-store=basic \
     --check-for-update-interval=31536000 --overscroll-history-navigation=0 --disable-pinch "$URL"
