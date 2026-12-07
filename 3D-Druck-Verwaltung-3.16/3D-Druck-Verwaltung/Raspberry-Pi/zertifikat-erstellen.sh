#!/bin/bash
# Eigenes Zertifikat für die verschlüsselte Verbindung (HTTPS) erstellen.
# Wird von installieren.sh aufgerufen.  Aufruf: zertifikat-erstellen.sh <TLS-Ordner> [neu]
# Die Zertifizierungsstelle (ca.crt) bleibt erhalten – Geräte, die ihr einmal vertrauen, bleiben gültig.
# Das Server-Zertifikat wird neu ausgestellt, wenn es fehlt, bald abläuft, "neu" angegeben ist
# oder sich Name/IP-Adressen des Pi geändert haben.
set -euo pipefail
ORDNER="${1:?TLS-Ordner fehlt}"
mkdir -p "$ORDNER"
chmod 700 "$ORDNER"
cd "$ORDNER"

NAME="$(hostname)"
SAN="DNS:${NAME}.local,DNS:${NAME},DNS:localhost,IP:127.0.0.1"
for IP in $(hostname -I 2>/dev/null); do
    SAN="${SAN},IP:${IP}"
done

if [ ! -f ca.key ] || [ ! -f ca.crt ]; then
    cat > ca.cnf <<EOF
[req]
distinguished_name = dn
x509_extensions = v3_ca
prompt = no
[dn]
CN = 3D-Druck-Verwaltung ${NAME} (eigene Zertifizierungsstelle)
O = 3D-Druck-Verwaltung
[v3_ca]
basicConstraints = critical, CA:TRUE, pathlen:0
keyUsage = critical, keyCertSign, cRLSign
subjectKeyIdentifier = hash
EOF
    openssl req -x509 -newkey rsa:3072 -nodes -sha256 -days 7300 -keyout ca.key -out ca.crt -config ca.cnf 2>/dev/null
    chmod 600 ca.key
    echo "Neue Zertifizierungsstelle erstellt."
    rm -f server.crt
fi

ERNEUERN=0
[ "${2:-}" = "neu" ] && ERNEUERN=1
[ -f server.crt ] || ERNEUERN=1
if [ -f server.crt ]; then
    openssl x509 -checkend $((30*24*3600)) -noout -in server.crt >/dev/null || ERNEUERN=1
    [ "$(cat san.txt 2>/dev/null)" = "$SAN" ] || ERNEUERN=1
fi

if [ "$ERNEUERN" = "1" ]; then
    cat > server.cnf <<EOF
[req]
distinguished_name = dn
prompt = no
[dn]
CN = ${NAME}.local
O = 3D-Druck-Verwaltung
[ext]
basicConstraints = critical, CA:FALSE
keyUsage = critical, digitalSignature, keyEncipherment
extendedKeyUsage = serverAuth
subjectAltName = ${SAN}
subjectKeyIdentifier = hash
authorityKeyIdentifier = keyid,issuer
EOF
    openssl req -new -newkey rsa:2048 -nodes -sha256 -keyout server.key -out server.csr -config server.cnf 2>/dev/null
    # 800 Tage: Apple-Geräte akzeptieren höchstens 825 Tage Laufzeit
    openssl x509 -req -in server.csr -CA ca.crt -CAkey ca.key -CAcreateserial -sha256 -days 800 \
        -extfile server.cnf -extensions ext -out server.crt 2>/dev/null
    chmod 600 server.key
    echo "$SAN" > san.txt
    rm -f server.csr
    echo "Server-Zertifikat ausgestellt für: $SAN"
fi
echo "Fingerabdruck der Zertifizierungsstelle (zum Vergleich am PC):"
openssl x509 -in ca.crt -noout -fingerprint -sha256 | sed 's/.*=//'
