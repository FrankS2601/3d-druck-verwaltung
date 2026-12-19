#!/bin/bash
# Bildschirm der Statusanzeige ein-/ausschalten.
#   bildschirm.sh aus | an        – sofort
#   bildschirm.sh nachtwache      – läuft dauerhaft: um NACHT_AB aus, um NACHT_BIS wieder an
#   bildschirm.sh leerlauf <sek>  – Abschalten nach so vielen Sekunden ohne Berührung (swayidle)
# Antippen weckt den Bildschirm jederzeit, nach 10 Minuten (nachts nach 30 Sekunden) ohne Berührung geht er wieder aus.
NACHT_AB="${DRUCKANZEIGE_NACHT_AB:-22:00}"
NACHT_BIS="${DRUCKANZEIGE_NACHT_BIS:-07:00}"

LEERLAUF="${DRUCKANZEIGE_LEERLAUF:-600}"
NACHT_LEERLAUF="${DRUCKANZEIGE_NACHT_LEERLAUF:-30}"   # nachts: nach Antippen so viele Sekunden an
ICH="$(cd "$(dirname "$0")" && pwd)/$(basename "$0")"

licht() {  # licht 0|1 – nur die Hintergrundbeleuchtung (0 = an, 1 = aus); Touch bleibt dabei aktiv
    local ok=1
    for bl in /sys/class/backlight/*/bl_power; do
        [ -w "$bl" ] && echo "$1" > "$bl" 2>/dev/null && ok=0
    done
    return $ok
}

merken() {  # 3.48: Zustand für die Statusanzeige merken – so weiß sie, dass ein Antippen nur geweckt hat
    echo "$1 $(date +%s.%N)" > /tmp/druckanzeige-licht.tmp 2>/dev/null && chmod 644 /tmp/druckanzeige-licht.tmp 2>/dev/null \
        && mv -f /tmp/druckanzeige-licht.tmp /tmp/druckanzeige-licht 2>/dev/null
}

schalten() {  # schalten on|off
    [ "$1" = "off" ] && merken aus || merken an
    # 3.41: beim offiziellen Touch-Display nur die Beleuchtung schalten – schaltet man den ganzen Bildschirm ab (wlopm/DPMS),
    # ist auch der Touch aus und Antippen weckt ihn nicht mehr
    if [ "$1" = "off" ]; then
        licht 1 && return
    else
        licht 0
        if [ -n "${WAYLAND_DISPLAY:-}" ] && command -v wlopm >/dev/null; then wlopm --on '*' 2>/dev/null; fi
    fi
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
    fi
}

leerlauf() {  # leerlauf <sekunden> – Bildschirm nach so vielen Sekunden ohne Berührung aus, Antippen weckt ihn
    [ -n "${WAYLAND_DISPLAY:-}" ] && command -v swayidle >/dev/null || return 0
    pkill -u "$USER" -x swayidle 2>/dev/null      # auch den Bildschirmschoner des Desktops (raspi-config) beenden
    sleep 0.3
    swayidle -w timeout "$1" "$ICH aus" resume "$ICH an" >/dev/null 2>&1 &
}

case "${1:-}" in
    aus) schalten off ;;
    an)  schalten on ;;
    leerlauf) leerlauf "${2:-$LEERLAUF}" ;;
    nachtwache)
        zuletzt=""
        while true; do
            jetzt=$(date +%H:%M)
            if [[ "$NACHT_AB" > "$NACHT_BIS" ]]; then   # über Mitternacht, z. B. 22:00–07:00
                [[ "$jetzt" > "$NACHT_AB" || "$jetzt" == "$NACHT_AB" || "$jetzt" < "$NACHT_BIS" ]] && soll=aus || soll=an
            else
                [[ ( "$jetzt" > "$NACHT_AB" || "$jetzt" == "$NACHT_AB" ) && "$jetzt" < "$NACHT_BIS" ]] && soll=aus || soll=an
            fi
            # nur beim Wechsel umschalten: nachts kurzer Leerlauf (Antippen weckt für 30 s), tagsüber normal
            if [ "$soll" != "$zuletzt" ]; then
                if [ "$soll" = "aus" ]; then
                    leerlauf "$NACHT_LEERLAUF"; schalten off
                else
                    leerlauf "$LEERLAUF"; [ -n "$zuletzt" ] && schalten on
                fi
                zuletzt="$soll"
            fi
            sleep 30
        done ;;
    *) echo "Aufruf: $0 aus|an|nachtwache|leerlauf <sek>"; exit 1 ;;
esac
