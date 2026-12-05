#!/bin/bash
# Notfall: Passwort eines Kontos neu setzen (z. B. vergessen) oder ein Inhaber-Konto anlegen.
# Aufruf: sudo bash passwort-aendern.sh
# Im Alltag ändert jeder sein Passwort im Programm (Einstellungen), der Inhaber verwaltet dort alle Benutzer.
set -euo pipefail
[ "$(id -u)" -eq 0 ] || { echo "Bitte mit sudo starten: sudo bash passwort-aendern.sh"; exit 1; }
NUTZER="${SUDO_USER:?Bitte als normaler Benutzer mit sudo starten}"
HEIM="$(getent passwd "$NUTZER" | cut -d: -f6)"
echo "Benutzername eingeben: vorhandenes Konto = neues Passwort setzen und entsperren; neuer Name = neues Inhaber-Konto."
sudo -u "$NUTZER" env DRUCKVERWALTUNG_DATEN="$HEIM/druckverwaltung-daten" python3 /opt/druckverwaltung/server.py --konto
echo "Fertig. Das Konto muss sich auf allen Geräten neu anmelden."
