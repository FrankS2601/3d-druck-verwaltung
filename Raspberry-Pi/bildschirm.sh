#!/bin/bash
# Bildschirm der Statusanzeige ein-/ausschalten.
#   bildschirm.sh aus | an        – sofort
#   bildschirm.sh nachtwache      – läuft dauerhaft: um NACHT_AB aus, um NACHT_BIS wieder an
# Antippen weckt den Bildschirm jederzeit (über swayidle), nach 10 Minuten ohne Berührung geht er wieder aus.
NACHT_AB="${DRUCKANZEIGE_NACHT_AB:-22:00}"
NACHT_BIS="${DRUCKANZEIGE_NACHT_BIS:-07:00}"

schalten() {  # schalten on|off
    if [ -n "${WAYLAND_DISPLAY:-}" ]; then
        if command -v wlopm >/dev/null; then
            wlopm --"$1" '*' 2>/dev/null && return
        fi
        if command -v wlr-randr >/dev/null; then
            for out in $(wlr-randr 2>/dev/null | awk '/^[^ ]/{print $1}'); do
                wlr-randr --output "$out" --"$1" 2>/dev/null
            done
            return
        fi
    fi
    if [ -n "${DISPLAY:-}" ] && command -v xset >/dev/null; then
        [ "$1" = "off" ] && xset dpms force off || xset dpms force on
        return
    fi
    # Letzter Ausweg: Hintergrundbeleuchtung offizieller DSI-Displays
    for bl in /sys/class/backlight/*/bl_power; do
        [ -w "$bl" ] && { [ "$1" = "off" ] && echo 1 > "$bl" || echo 0 > "$bl"; }
    done
}

case "${1:-}" in
    aus) schalten off ;;
    an)  schalten on ;;
    nachtwache)
        zuletzt=""
        while true; do
            jetzt=$(date +%H:%M)
            if [[ "$NACHT_AB" > "$NACHT_BIS" ]]; then   # über Mitternacht, z. B. 22:00–07:00
                [[ "$jetzt" > "$NACHT_AB" || "$jetzt" == "$NACHT_AB" || "$jetzt" < "$NACHT_BIS" ]] && soll=aus || soll=an
            else
                [[ ( "$jetzt" > "$NACHT_AB" || "$jetzt" == "$NACHT_AB" ) && "$jetzt" < "$NACHT_BIS" ]] && soll=aus || soll=an
            fi
            # nur beim Wechsel schalten – so bleibt Antippen in der Nacht möglich
            if [ "$soll" != "$zuletzt" ]; then
                [ -n "$zuletzt" ] || [ "$soll" = "aus" ] && schalten "$([ "$soll" = aus ] && echo off || echo on)"
                zuletzt="$soll"
            fi
            sleep 30
        done ;;
    *) echo "Aufruf: $0 aus|an|nachtwache"; exit 1 ;;
esac
