#!/bin/bash
# Statusanzeige auf dem Bildschirm des Pi ein- oder ausschalten (ohne sudo aufrufen).
#   bash anzeige-einrichten.sh an     – startet ab der nächsten Anmeldung automatisch
#   bash anzeige-einrichten.sh aus    – nicht mehr automatisch starten
PROG="${DRUCKVERWALTUNG_PROG:-/opt/druckverwaltung}"
DATEI="$HOME/.config/autostart/druckanzeige.desktop"
case "${1:-an}" in
    an)
        mkdir -p "$(dirname "$DATEI")"
        cat > "$DATEI" <<EOT
[Desktop Entry]
Type=Application
Name=Druckverwaltung Statusanzeige
Comment=3D-Druck-Verwaltung – Statusanzeige im Vollbild
Exec=$PROG/anzeige-start.sh
X-GNOME-Autostart-enabled=true
EOT
        echo "Statusanzeige eingeschaltet – startet beim nächsten Neustart (oder jetzt: $PROG/anzeige-start.sh &)."
        echo "Autostart-Eintrag: $DATEI"
        if ! grep -qs "^autologin-user=" /etc/lightdm/lightdm.conf; then
            echo "Hinweis: Damit sie nach dem Einschalten ohne Anmeldung erscheint, die automatische Anmeldung einschalten:"
            echo "         sudo raspi-config → System Options → Boot / Auto Login → Desktop Autologin"
        fi ;;
    aus)
        rm -f "$DATEI"
        pkill -u "$USER" -f "druckanzeige-browser" 2>/dev/null
        pkill -u "$USER" -f "bildschirm.sh nachtwache" 2>/dev/null
        pkill -u "$USER" -f "swayidle.*bildschirm.sh" 2>/dev/null
        "$PROG/bildschirm.sh" an 2>/dev/null
        echo "Statusanzeige ausgeschaltet." ;;
    *) echo "Aufruf: bash $0 an|aus"; exit 1 ;;
esac
