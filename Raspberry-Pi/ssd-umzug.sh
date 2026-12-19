#!/bin/bash
# 3D-Druck-Verwaltung – Umzug des Raspberry Pi auf eine SSD (automatisch)
#
#   sudo bash ssd-umzug.sh            Umzug: aktuelles Startlaufwerk (SD-Karte oder USB) auf die SSD kopieren
#   sudo bash ssd-umzug.sh --pruefen  nach dem Neustart: prüfen, ob alles von der SSD läuft
#   sudo bash ssd-umzug.sh --test     nur Schreibtest: taugen SSD und Adapter? (überschreibt Daten auf der SSD)
#
# Das bisherige Laufwerk wird dabei NICHT verändert und bleibt als Notfall-Kopie erhalten.
set -euo pipefail

ROT=$'\e[31m'; GRUEN=$'\e[32m'; GELB=$'\e[33m'; FETT=$'\e[1m'; AUS=$'\e[0m'
fehler() { echo "${ROT}FEHLER:${AUS} $*" >&2; exit 1; }
hinweis() { echo "${GELB}Hinweis:${AUS} $*"; }
ok() { echo "${GRUEN}✓${AUS} $*"; }
frage() { local a; read -r -p "$1 " a; echo "$a"; }

[ "$(id -u)" -eq 0 ] || fehler "Bitte mit sudo starten:  sudo bash $0"

DATEN="$(systemctl show druckverwaltung -p Environment 2>/dev/null | tr ' ' '\n' | sed -n 's/^DRUCKVERWALTUNG_DATEN=//p')"
CMDLINE=/boot/firmware/cmdline.txt; [ -f "$CMDLINE" ] || CMDLINE=/boot/cmdline.txt

DAUER_GB=8    # Dauertest: so viele GB am Stück schreiben

caches_leeren() { sync; blockdev --flushbufs "/dev/$1" 2>/dev/null || true; echo 3 > /proc/sys/vm/drop_caches; }

# Bekannte USB-Adapter, die mit dem schnellen UAS-Modus am Pi Daten verlieren können
adapter_pruefen() {
  local dev="$1" vid pid id
  vid="$(udevadm info -q property -n "/dev/$dev" 2>/dev/null | sed -n 's/^ID_VENDOR_ID=//p')"
  pid="$(udevadm info -q property -n "/dev/$dev" 2>/dev/null | sed -n 's/^ID_MODEL_ID=//p')"
  id="$vid:$pid"
  echo "USB-Adapter:              $id  ($(udevadm info -q property -n "/dev/$dev" 2>/dev/null | sed -n 's/^ID_VENDOR=//p' | head -1))"
  case "$id" in
    2109:0715|152d:0578|152d:1561)
      if grep -q "usb-storage.quirks=[^ ]*$id:u" "$CMDLINE"; then
        ok "Langsamer, sicherer Modus für diesen Adapter ist eingeschaltet."
      else
        hinweis "Dieser Adapter macht im schnellen UAS-Modus am Pi oft Probleme."
        if grep -q 'usb-storage.quirks=' "$CMDLINE"; then
          sed -i "s/usb-storage.quirks=\([^ ]*\)/usb-storage.quirks=\1,$id:u/" "$CMDLINE"
        else
          sed -i "1 s/\$/ usb-storage.quirks=$id:u/" "$CMDLINE"
        fi
        echo "${GELB}Sicherer Modus wurde eingetragen. Bitte jetzt:${AUS}"
        echo "  1. SSD abziehen   2. sudo reboot   3. nach dem Start SSD wieder einstecken und das Skript neu starten."
        exit 0
      fi ;;
  esac
}

# Schreibtest: 256 MB Zufallsdaten an 8 Stellen der SSD schreiben, direkt von der SSD zurücklesen, vergleichen
schreibtest() {
  local dev="$1" groesse_mb stellen=8 block=256 i off soll ist vorher neu fehlerhaft=0
  groesse_mb=$(( $(lsblk -bdno SIZE "/dev/$dev") / 1024 / 1024 ))
  [ "$groesse_mb" -gt $((block * 2)) ] || fehler "SSD zu klein für den Test."
  echo; echo "${FETT}Schreibtest auf /dev/$dev${AUS} (8 Stellen à 256 MB, dann $DAUER_GB GB am Stück – dauert 3–10 Minuten) …"
  for p in $(lsblk -lno NAME,MOUNTPOINT "/dev/$dev" | awk '$2!="" {print $1}'); do umount "/dev/$p" || true; done
  local TF=/dev/shm/ssd-schreibtest.bin
  head -c $((block * 1024 * 1024)) /dev/urandom > "$TF"
  soll="$(sha256sum < "$TF" | cut -d' ' -f1)"
  vorher="$(dmesg | wc -l)"
  for i in $(seq 0 $((stellen - 1))); do
    off=$(( (groesse_mb - block - 1) * i / (stellen - 1) ))
    printf '  Stelle %d/%d (bei %d GB) … ' $((i + 1)) "$stellen" $((off / 1024))
    if ! dd if="$TF" of="/dev/$dev" bs=1M seek="$off" oflag=direct conv=fsync status=none 2>/dev/null; then
      echo "${ROT}Schreiben fehlgeschlagen${AUS}"; fehlerhaft=1; break
    fi
    caches_leeren "$dev"
    ist="$(dd if="/dev/$dev" bs=1M skip="$off" count="$block" iflag=direct status=none 2>/dev/null | sha256sum | cut -d' ' -f1)"
    if [ "$ist" = "$soll" ]; then echo "${GRUEN}ok${AUS}"; else echo "${ROT}FALSCH zurückgelesen${AUS}"; fehlerhaft=1; fi
  done
  # Teil 2: Dauertest – mehrere GB am Stück, so wie beim echten Kopieren (kurze Stücke allein fallen oft nicht auf)
  if [ "$fehlerhaft" = 0 ]; then
    local n=$(( DAUER_GB * 1024 / block )) start sek
    [ $(( n * block )) -le $(( groesse_mb / 2 )) ] || n=$(( groesse_mb / 2 / block ))
    start=$(( groesse_mb / 4 / 4 * 4 ))                       # ab einem Viertel der SSD, auf 4 MB ausgerichtet
    echo "  Dauertest: $(( n * block / 1024 )) GB am Stück schreiben (Fortschritt in MB) …"
    sek=$SECONDS
    if ! timeout 1800 bash -c 'for i in $(seq 1 "$1"); do cat "$2"; done' _ "$n" "$TF" |
         timeout 1800 dd of="/dev/$dev" bs=4M seek=$(( start / 4 )) iflag=fullblock oflag=direct conv=fsync status=progress; then
      echo "${ROT}  Dauertest: Schreiben abgebrochen (SSD weggebrochen oder hängt)${AUS}"; fehlerhaft=1
    elif [ ! -b "/dev/$dev" ]; then
      echo "${ROT}  Dauertest: Die SSD ist während des Tests verschwunden${AUS}"; fehlerhaft=1
    else
      sek=$(( SECONDS - sek )); [ "$sek" -gt 0 ] || sek=1
      echo "  geschrieben mit ca. $(( n * block / sek )) MB/s – jetzt zurücklesen …"
      caches_leeren "$dev"
      for i in $(seq 0 $(( n - 1 ))); do
        ist="$(dd if="/dev/$dev" bs=1M skip=$(( start + i * block )) count="$block" iflag=direct status=none 2>/dev/null | sha256sum | cut -d' ' -f1)"
        if [ "$ist" != "$soll" ]; then
          echo "${ROT}  Dauertest: Block $(( i + 1 ))/$n FALSCH zurückgelesen (bei $(( (start + i * block) / 1024 )) GB)${AUS}"; fehlerhaft=1; break
        fi
        printf '.'
      done
      echo
      [ "$fehlerhaft" = 1 ] || echo "  Dauertest ${GRUEN}ok${AUS}"
    fi
  fi
  rm -f "$TF"
  neu="$(dmesg | tail -n +"$((vorher + 1))" | grep -Ei 'reset|I/O error|uas|offline|disconnect|blk_update_request|critical' || true)"
  if [ -n "$neu" ]; then
    echo "${ROT}Der Pi hat während des Tests USB-Fehler gemeldet:${AUS}"; echo "$neu" | tail -8 | sed 's/^/     /'
    fehlerhaft=1
  fi
  if [ "$fehlerhaft" = 1 ]; then
    echo
    echo "${ROT}${FETT}Schreibtest NICHT bestanden.${AUS} Auf diese SSD/diesen Adapter ist kein Verlass."
    echo "Tipp: andere SSD oder anderen Adapter probieren (z. B. Samsung T7 direkt am blauen USB-Anschluss)."
    return 1
  fi
  ok "Schreibtest bestanden – alle Daten kamen unverändert zurück, keine USB-Fehler."
}

ssd_finden() {
  QUELLE="$(findmnt -n -o SOURCE /)"
  STARTDISK="$(lsblk -no PKNAME "$QUELLE" | head -1)"
  [ -n "$STARTDISK" ] || fehler "Startlaufwerk nicht erkannt ($QUELLE)."
  echo "Der Pi läuft gerade von:  /dev/$STARTDISK  ($(lsblk -dno SIZE,MODEL "/dev/$STARTDISK" | xargs))"
  mapfile -t KANDIDATEN < <(lsblk -dn -o NAME,TYPE,TRAN | awk -v s="$STARTDISK" '$2=="disk" && $3=="usb" && $1!=s {print $1}')
  if [ "${#KANDIDATEN[@]}" -eq 0 ]; then
    fehler "Keine SSD gefunden. Bitte die SSD mit dem Adapter an einen blauen USB-Anschluss stecken und das Skript neu starten."
  elif [ "${#KANDIDATEN[@]}" -eq 1 ]; then
    ZIEL="${KANDIDATEN[0]}"
  else
    echo "Mehrere USB-Laufwerke gefunden:"
    for k in "${KANDIDATEN[@]}"; do echo "   $k   $(lsblk -dno SIZE,MODEL "/dev/$k" | xargs)"; done
    ZIEL="$(frage "Welches ist die SSD? Namen eingeben (z. B. sdb):")"
    printf '%s\n' "${KANDIDATEN[@]}" | grep -qx "$ZIEL" || fehler "„$ZIEL“ ist keines der angezeigten Laufwerke."
  fi
  [ "$ZIEL" != "$STARTDISK" ] || fehler "Die SSD darf nicht das Startlaufwerk sein."
  echo "Ziel (SSD):               /dev/$ZIEL  ($(lsblk -dno SIZE,MODEL "/dev/$ZIEL" | xargs))"
}

# ------------------------------------------------------------------ Nur Schreibtest
if [ "${1:-}" = "--test" ]; then
  echo "${FETT}Schreibtest für SSD und Adapter${AUS}"
  ssd_finden
  adapter_pruefen "$ZIEL"
  echo "${ROT}${FETT}ACHTUNG: Der Test überschreibt Teile von /dev/$ZIEL – was darauf ist, ist danach unbrauchbar.${AUS}"
  [ "$(frage "Zum Fortfahren JA eingeben:")" = "JA" ] || fehler "Abgebrochen – es wurde nichts verändert."
  schreibtest "$ZIEL" || exit 1
  exit 0
fi

# ------------------------------------------------------------------ Prüfen nach dem Neustart
if [ "${1:-}" = "--pruefen" ]; then
  echo "${FETT}Prüfung nach dem Umzug${AUS}"
  QUELLE="$(findmnt -n -o SOURCE /)"
  TRAN="$(lsblk -no TRAN "/dev/$(lsblk -no PKNAME "$QUELLE")" 2>/dev/null | head -1)"
  if [ "$TRAN" = "usb" ]; then ok "Der Pi läuft von $QUELLE (USB/SSD)."; else hinweis "Der Pi läuft von $QUELLE – nicht von der SSD."; fi
  if systemctl is-active --quiet druckverwaltung; then ok "Das Programm läuft."; else hinweis "Das Programm läuft nicht:"; systemctl status druckverwaltung --no-pager -n 15 || true; fi
  if command -v vcgencmd >/dev/null; then
    T="$(vcgencmd get_throttled | cut -d= -f2)"
    if [ "$T" = "0x0" ]; then ok "Stromversorgung in Ordnung (get_throttled = 0x0)."
    else hinweis "get_throttled = $T – es gab Unterspannung. Offizielles Netzteil (5,1 V, 3 A) verwenden oder einen aktiven USB-Hub dazwischen."; fi
  fi
  if fstrim -v / >/dev/null 2>&1; then
    systemctl enable --now fstrim.timer >/dev/null 2>&1 || true
    ok "TRIM funktioniert und läuft ab jetzt wöchentlich automatisch."
  else
    hinweis "TRIM geht mit diesem Adapter nicht direkt – für den Betrieb unwichtig. Prüfen lässt es sich mit  sudo fstrim -v /"
  fi
  [ -n "$DATEN" ] && [ -f "$DATEN/daten.db" ] && ok "Daten gefunden: $DATEN/daten.db"
  echo; echo "Fertig. PC-Programm und iPad-App einfach wie gewohnt öffnen – die Adresse bleibt gleich."
  exit 0
fi

# ------------------------------------------------------------------ Umzug
LOG="/root/ssd-umzug-$(date +%Y%m%d-%H%M).log"
exec > >(tee -a "$LOG") 2>&1
echo "${FETT}3D-Druck-Verwaltung – Umzug auf SSD${AUS}   (Protokoll: $LOG)"
echo

# 1.+2. Startlaufwerk und SSD finden
ssd_finden
adapter_pruefen "$ZIEL"

ZIEL_GB="$(lsblk -bdno SIZE "/dev/$ZIEL")"
BELEGT="$(df -B1 --output=used / | tail -1)"
lsblk -o NAME,SIZE,FSTYPE,LABEL "/dev/$ZIEL" | sed 's/^/     /'
[ "$ZIEL_GB" -gt $((BELEGT + 1024*1024*1024)) ] || fehler "Die SSD ist zu klein für die belegten $((BELEGT/1024/1024/1024)) GB."
echo

# 3. Zustand der SSD
command -v smartctl >/dev/null || { echo "smartmontools werden installiert …"; apt-get install -y smartmontools >/dev/null; }
GESUND="$(smartctl -H "/dev/$ZIEL" 2>/dev/null | grep -i 'overall-health' || true)"
if echo "$GESUND" | grep -qi passed; then ok "SSD-Zustand: PASSED"
elif [ -z "$GESUND" ]; then hinweis "Der Zustand der SSD lässt sich über diesen Adapter nicht auslesen."
else
  echo "${ROT}SSD-Zustand: $GESUND${AUS}"
  [ "$(frage "Die SSD meldet Probleme. Trotzdem weitermachen? (ja/nein)")" = "ja" ] || fehler "Abgebrochen."
fi
NEUZUG="$(smartctl -A "/dev/$ZIEL" 2>/dev/null | awk '/Reallocated_Sector_Ct/ {print $10}' || true)"
[ -n "$NEUZUG" ] && [ "$NEUZUG" -gt 50 ] 2>/dev/null && hinweis "Die SSD hat bereits $NEUZUG ersetzte Sektoren – sie ist schon älter."

# 4. Sicherheitsabfrage
echo
echo "${ROT}${FETT}ACHTUNG: Alles auf /dev/$ZIEL wird gelöscht und durch eine Kopie von /dev/$STARTDISK ersetzt.${AUS}"
[ "$(frage "Zum Fortfahren JA eingeben:")" = "JA" ] || fehler "Abgebrochen – es wurde nichts verändert."
schreibtest "$ZIEL" || fehler "Umzug abgebrochen – das bisherige Laufwerk ist unverändert."

# 5. Sicherung
echo; echo "Sicherung wird erstellt …"
if systemctl start druckverwaltung-sicherung 2>/dev/null; then ok "Sicherung erstellt."
else
  hinweis "Die Sicherung ist fehlgeschlagen."
  [ "$(frage "Trotzdem weitermachen? (ja/nein)")" = "ja" ] || fehler "Abgebrochen."
fi

# 6. Start von USB erlauben (nur nötig, wenn der Pi noch von der SD-Karte läuft)
if [[ "$STARTDISK" == mmcblk* ]]; then
  echo "Bootloader wird aktualisiert und Start von USB eingeschaltet …"
  rpi-eeprom-update -a >/dev/null 2>&1 || hinweis "Bootloader-Update nicht möglich – geht meist trotzdem."
  if command -v raspi-config >/dev/null && raspi-config nonint do_boot_order B2 >/dev/null 2>&1; then
    ok "Start von USB eingeschaltet (ohne SSD startet der Pi weiter von der SD-Karte)."
  else
    hinweis "Startreihenfolge bitte von Hand setzen: sudo raspi-config → Advanced Options → Boot Order → USB Boot"
  fi
fi

# 7. rpi-clone und Hilfsprogramme besorgen
apt-get install -y rsync parted dosfstools >/dev/null 2>&1 || hinweis "Pakete konnten nicht installiert werden – sind meist schon da."
if ! command -v rpi-clone >/dev/null; then
  echo "rpi-clone wird installiert …"
  command -v git >/dev/null || apt-get install -y git >/dev/null
  TMP="$(mktemp -d)"
  git clone -q --depth 1 https://github.com/geerlingguy/rpi-clone.git "$TMP/rpi-clone" || fehler "rpi-clone konnte nicht geladen werden (Internet?)."
  cp "$TMP/rpi-clone/rpi-clone" "$TMP/rpi-clone/rpi-clone-setup" /usr/local/sbin/
  chmod +x /usr/local/sbin/rpi-clone /usr/local/sbin/rpi-clone-setup
fi

# 8. Kopieren (Programm dafür kurz anhalten, damit die Datenbank in Ruhe ist)
for p in $(lsblk -lno NAME,MOUNTPOINT "/dev/$ZIEL" | awk '$2!="" {print $1}'); do umount "/dev/$p" || true; done
trap 'systemctl start druckverwaltung 2>/dev/null || true' EXIT
systemctl stop druckverwaltung 2>/dev/null || true
echo; echo "Kopie läuft – das dauert je nach Datenmenge 5 bis 20 Minuten. Bitte nicht ausschalten …"
rpi-clone -f -U "$ZIEL" || fehler "Die Kopie ist fehlgeschlagen. Das bisherige Laufwerk ist unverändert – einfach weiter wie bisher."

# 9. Kopie prüfen (nach dem Kopieren liest der Pi die SSD neu ein – kurz warten, bis sie wieder da ist)
udevadm settle 2>/dev/null || true
for i in $(seq 1 30); do [ -b "/dev/$ZIEL" ] && lsblk "/dev/$ZIEL" >/dev/null 2>&1 && break; sleep 1; done
[ -b "/dev/$ZIEL" ] || fehler "Die SSD ist nach dem Kopieren nicht mehr erreichbar. Bitte nicht umstecken – Protokoll $LOG an Claude schicken."
sleep 2
echo; echo "${FETT}Kopie wird Datei für Datei mit dem Original verglichen${AUS} (5–15 Minuten) …"
caches_leeren "$ZIEL"
BOOTPART="$(lsblk -lno NAME "/dev/$ZIEL" | sed -n 2p || true)"
ROOTPART="$(lsblk -lno NAME "/dev/$ZIEL" | sed -n 3p || true)"
GEPRUEFT=1
if e2fsck -fn "/dev/$ROOTPART" >/dev/null 2>&1; then ok "Dateisystem der Kopie fehlerfrei."; else echo "${ROT}Dateisystem der Kopie hat Fehler.${AUS}"; GEPRUEFT=0; fi
MNT="$(mktemp -d)"; MNTB="$(mktemp -d)"
mount -o ro "/dev/$ROOTPART" "$MNT" || fehler "Die Kopie lässt sich nicht öffnen (/dev/$ROOTPART)."
mount -o ro "/dev/$BOOTPART" "$MNTB" || fehler "Die Startpartition der Kopie lässt sich nicht öffnen (/dev/$BOOTPART)."
[ -f "$MNT/etc/systemd/system/druckverwaltung.service" ] && ok "Programm in der Kopie vorhanden." || GEPRUEFT=0
if [ -n "$DATEN" ]; then
  if [ -f "$MNT$DATEN/daten.db" ]; then ok "Datenbank in der Kopie vorhanden ($(du -h "$MNT$DATEN/daten.db" | cut -f1))."; else GEPRUEFT=0; fi
fi
# Systemdateien: Inhalt (Prüfsumme) Original gegen Kopie
UNTERSCHIEDE="$(rsync -rlcnx --no-specials --no-devices --out-format='%n' \
  --exclude=/proc --exclude=/sys --exclude=/dev --exclude=/run --exclude=/tmp --exclude=/mnt --exclude=/media \
  --exclude=/lost+found --exclude=/var/log --exclude=/var/tmp --exclude=/var/cache --exclude=/var/spool \
  --exclude=/var/lib/systemd --exclude=/var/lib/NetworkManager --exclude=/var/lib/dhcpcd --exclude=/var/lib/logrotate \
  --exclude=/etc/fstab --exclude=/swapfile --exclude=/var/swap --exclude="/root/ssd-umzug-*.log" --exclude=".bash_history" \
  / "$MNT/" 2>/dev/null | grep -v '/$' || true)"
ANZ="$(printf '%s' "$UNTERSCHIEDE" | grep -c . || true)"
WICHTIG="$(printf '%s\n' "$UNTERSCHIEDE" | grep -E "^(usr|opt|etc|boot|var/lib/dpkg|var/lib/apt|${DATEN#/})" || true)"
if [ "$ANZ" = 0 ]; then ok "Alle Systemdateien stimmen mit dem Original überein."
elif [ -z "$WICHTIG" ] && [ "$ANZ" -le 20 ]; then hinweis "$ANZ unwichtige Dateien weichen ab (normal):"; printf '%s\n' "$UNTERSCHIEDE" | head -5 | sed 's/^/     /'
else
  echo "${ROT}$ANZ Dateien in der Kopie stimmen NICHT mit dem Original überein, z. B.:${AUS}"
  printf '%s\n' "${WICHTIG:-$UNTERSCHIEDE}" | head -10 | sed 's/^/     /'
  GEPRUEFT=0
fi
# Startpartition und Verweise auf die neue Partition
if [ "$(find "$MNTB" -type f | wc -l)" -lt 10 ]; then echo "${ROT}Die Startpartition der Kopie ist (fast) leer.${AUS}"; GEPRUEFT=0
elif diff -rq --exclude=cmdline.txt /boot/firmware "$MNTB" >/dev/null 2>&1; then ok "Startpartition vollständig."
else echo "${ROT}Startpartition weicht vom Original ab.${AUS}"; GEPRUEFT=0; fi
PU="$(blkid -s PARTUUID -o value "/dev/$ROOTPART")"
if grep -q "root=PARTUUID=$PU" "$MNTB/cmdline.txt" 2>/dev/null; then ok "Startdatei zeigt auf die SSD."; else echo "${ROT}cmdline.txt zeigt nicht auf die SSD ($PU).${AUS}"; GEPRUEFT=0; fi
if grep -q "PARTUUID=$PU" "$MNT/etc/fstab"; then ok "fstab zeigt auf die SSD."; else echo "${ROT}fstab zeigt nicht auf die SSD ($PU).${AUS}"; GEPRUEFT=0; fi
umount "$MNTB" "$MNT"; rmdir "$MNT" "$MNTB"
systemctl start druckverwaltung 2>/dev/null || true
trap - EXIT
[ "$GEPRUEFT" = 1 ] || fehler "Die Kopie ist nicht in Ordnung – NICHT umstecken, einfach weiter vom bisherigen Laufwerk arbeiten. Protokoll $LOG an Claude schicken."

echo
echo "${GRUEN}${FETT}Die Kopie ist fertig.${AUS}"
echo "So geht es weiter:"
echo "  1. Pi herunterfahren (gleich automatisch oder mit  sudo shutdown -h now)."
echo "  2. Wenn die grüne LED aus ist: Netzteil ziehen, das ALTE Laufwerk (/dev/$STARTDISK) abziehen bzw. die SD-Karte herausnehmen."
echo "  3. SSD an einem blauen USB-Anschluss lassen, Netzteil wieder einstecken."
echo "  4. Nach dem Start:  sudo bash $(realpath "$0") --pruefen"
echo "  Das alte Laufwerk beschriftet aufheben – es ist die Notfall-Kopie."
echo
[ "$(frage "Jetzt herunterfahren? (ja/nein)")" = "ja" ] && shutdown -h now || echo "Okay – zum Herunterfahren später:  sudo shutdown -h now"
