# -*- coding: utf-8 -*-
"""Status von 3D-Druckern im Heimnetz mitlesen – für die Statusanzeige.

Bambu Lab (P1S, A1, X1 …) steht in dieser Datei. Andere Hersteller (Klipper/Moonraker, PrusaLink, OctoPrint,
Elegoo SDCP) stehen in drucker_andere.py und liefern denselben aufbereiteten Zustand (siehe Drucker.zustand()).
Welcher Treiber benutzt wird, steht im Feld „typ“ in drucker.json (fehlt es: „bambu“).

Bambu Lab:

Die Drucker melden ihren Zustand über MQTT (verschlüsselt, Port 8883, Benutzer „bblp“, Passwort = LAN-Zugangscode).
Hier wird fast nur gelesen: abonniert wird device/<Seriennummer>/report, gesendet werden die Bitte „pushall“
(vollständigen Stand schicken) und – seit 3.35, auf Knopfdruck – „Licht an/aus“ (ledctrl). Keine Druckbefehle
(Start, Pause, Stopp …). Bambu Cloud / Bambu Studio bleiben unberührt.

Ohne Zusatzpakete: ein kleiner MQTT-3.1.1-Client mit der Python-Standardbibliothek.
"""
import ftplib
import io
import json
import os
import re
import socket
import ssl
import struct
import threading
import time
from pathlib import Path

MAX_DRUCKER = 4
PORT = 8883
PUSHALL_ABSTAND = 300      # vollständigen Stand höchstens alle 5 Minuten anfordern (schont den Drucker)
STATUS_TEXT = {"IDLE": "bereit", "PREPARE": "bereitet vor", "RUNNING": "druckt", "PAUSE": "pausiert", "FINISH": "fertig",
               "FAILED": "abgebrochen", "SLICING": "bereitet vor", "OFFLINE": "aus / nicht erreichbar"}

# 3.32: Druckphase (stg_cur), Geschwindigkeit (spd_lvl), Düsenmaterial
PHASEN = {1: "Bett wird vermessen", 2: "Druckbett heizt auf", 3: "Vibrationen werden gemessen", 4: "Filamentwechsel",
          5: "Pause (G-Code)", 6: "Pause: Filament leer", 7: "Düse heizt auf", 8: "Extrusion wird kalibriert",
          9: "Bettoberfläche wird gescannt", 10: "Erste Schicht wird geprüft", 11: "Druckplatte wird erkannt",
          12: "Lidar wird kalibriert", 13: "Druckkopf fährt in Grundstellung", 14: "Düse wird gereinigt",
          15: "Düsentemperatur wird geprüft", 16: "Pause durch Benutzer", 17: "Pause: Frontabdeckung gefallen",
          18: "Lidar wird kalibriert", 19: "Durchfluss wird kalibriert", 20: "Pause: Düsentemperatur gestört",
          21: "Pause: Betttemperatur gestört", 22: "Filament wird entladen", 23: "Pause: Schrittverlust",
          24: "Filament wird geladen", 25: "Motorgeräusch wird kalibriert", 26: "Pause: AMS getrennt",
          27: "Pause: Lüfter Hotend zu langsam", 28: "Pause: Kammertemperatur gestört", 29: "Kammer kühlt ab",
          30: "Pause (G-Code)", 31: "Motorgeräusch-Test", 32: "Pause: Düse mit Filament bedeckt",
          33: "Pause: Fehler am Schneider", 34: "Pause: Fehler erste Schicht", 35: "Pause: Düse verstopft"}
TEMPO = {1: "Leise", 2: "Standard", 3: "Sport", 4: "Turbo"}
DUESEN_MATERIAL = {"stainless_steel": "Edelstahl", "hardened_steel": "gehärteter Stahl", "brass": "Messing"}
KAMERA_PORT = 6000        # P1/A1: JPEG-Bilder über TLS (nur lesen)
FTP_PORT = 990            # Druckdateien auf dem Drucker (FTPS, nur lesen)
HMS_URL = "https://e.bambulab.com/query.php?lang={}"
HMS_DATEI = "hms_texte.json"
HMS_ALTER = 30 * 86400


# --------------------------------------------------------------------------
# 3.32: Fehlertexte (HMS) – einmal im Monat von Bambu Lab holen, sonst nur der Code
# --------------------------------------------------------------------------
class HmsTexte:
    def __init__(self, ordner, log=print):
        self.datei, self.log, self.texte = Path(ordner) / HMS_DATEI, log, {}
        self._laden()
        threading.Thread(target=self._aktualisieren, daemon=True, name="hms-texte").start()

    def _laden(self):
        try:
            self.texte = json.loads(self.datei.read_text(encoding="utf-8")).get("texte", {})
        except (OSError, ValueError):
            self.texte = {}

    def _aktualisieren(self):
        import urllib.request
        while True:
            try:
                alter = time.time() - self.datei.stat().st_mtime
            except OSError:
                alter = HMS_ALTER + 1
            if alter > HMS_ALTER or not self.texte:
                texte = {}
                for sprache in ("de", "en"):
                    try:
                        with urllib.request.urlopen(HMS_URL.format(sprache), timeout=30) as r:
                            d = json.loads(r.read(20_000_000).decode("utf-8", "replace"))
                        daten = d.get("data") or {}
                        for teil in ("device_hms", "device_error"):
                            for e in (daten.get(teil) or {}).get(sprache) or []:
                                code = re.sub(r"[^0-9A-F]", "", str(e.get("ecode", "")).upper())
                                if code and e.get("intro") and code not in texte:
                                    texte[code] = str(e["intro"]).strip()[:300]
                    except Exception as ex:      # Internet weg, Format geändert … – dann eben nur Codes
                        self.log(f"Fehlertexte der Drucker ({sprache}) nicht geladen: {ex}")
                if texte:
                    self.texte = texte
                    try:
                        self.datei.write_text(json.dumps({"stand": time.strftime("%Y-%m-%d"), "texte": texte}), encoding="utf-8")
                    except OSError:
                        pass
            time.sleep(86400)

    def text(self, code):
        return self.texte.get(re.sub(r"[^0-9A-F]", "", code.upper()), "")


HMS = None


# --------------------------------------------------------------------------
# 3.32: Druckdatei vom Drucker lesen (FTPS) – für Vorschaubild, Gewicht und Filamente des laufenden Drucks
# --------------------------------------------------------------------------
class _ImplizitFTPS(ftplib.FTP_TLS):
    """FTP mit TLS ab dem ersten Byte (Port 990), wie es die Bambu-Drucker verlangen; Datenkanal nutzt die TLS-Sitzung mit."""
    def __init__(self, *a, **k):
        super().__init__(*a, **k)
        self._sock = None

    @property
    def sock(self):
        return self._sock

    @sock.setter
    def sock(self, wert):
        if wert is not None and not isinstance(wert, ssl.SSLSocket):
            wert = self.context.wrap_socket(wert)
        self._sock = wert

    def ntransfercmd(self, cmd, rest=None):
        conn, size = ftplib.FTP.ntransfercmd(self, cmd, rest)
        if self._prot_p:
            conn = self.context.wrap_socket(conn, server_hostname=self.host, session=self.sock.session)
        return conn, size

    def _lesen(self, befehl, grenze):
        conn = self.transfercmd(befehl)
        puffer = io.BytesIO()
        try:
            while True:
                block = conn.recv(65536)
                if not block:
                    break
                puffer.write(block)
                if puffer.tell() > grenze:
                    raise ValueError("Datei zu groß")
        finally:
            conn.close()
        try:
            self.voidresp()
        except ftplib.all_errors:
            pass
        return puffer.getvalue()

    def liste(self, ordner):
        """NLST ohne TLS-unwrap (ftplib.nlst scheitert daran bei den Druckern)."""
        self.voidcmd("TYPE A")
        return [z.strip() for z in self._lesen("NLST " + ordner, 5_000_000).decode("utf-8", "replace").splitlines() if z.strip()]

    def holen(self, pfad, grenze=300_000_000):
        """RETR ohne TLS-unwrap am Ende (daran hängen die Drucker sonst)."""
        self.voidcmd("TYPE I")
        return self._lesen("RETR " + pfad, grenze)


def _tls_kontext():
    k = ssl.create_default_context()
    k.check_hostname = False
    k.verify_mode = ssl.CERT_NONE           # Drucker haben ein selbst ausgestelltes Zertifikat
    return k


def druckdatei_lesen(cfg, name, platte):
    """Lädt <name>.gcode.3mf vom Drucker und liest Vorschaubild, Gewicht und Filamente der Platte."""
    host = cfg["ip"].partition(":")[0]
    ftp = _ImplizitFTPS(context=_tls_kontext(), timeout=30)
    try:
        ftp.connect(host, FTP_PORT)
        ftp.login("bblp", cfg["code"])
        ftp.prot_p()
        pfad = None
        for ordner in ("/cache", "/"):
            try:
                dateien = ftp.liste(ordner)
            except ftplib.all_errors:
                continue
            namen = {os.path.basename(d): d for d in dateien}
            for kandidat in (f"{name}.gcode.3mf", f"{name}.3mf", name):
                if kandidat in namen:
                    pfad = namen[kandidat] if namen[kandidat].startswith("/") else f"{ordner.rstrip('/')}/{kandidat}"
                    break
            if pfad:
                break
        if not pfad:
            raise ValueError("Druckdatei auf dem Drucker nicht gefunden")
        daten = ftp.holen(pfad)
    finally:
        try:
            ftp.close()
        except Exception:
            pass
    import zipfile
    z = zipfile.ZipFile(io.BytesIO(daten))
    namen = {i.filename.replace("\\", "/").lower(): i.filename for i in z.infolist()}
    bild = None
    for kandidat in (f"metadata/plate_{platte}.png", "metadata/plate_1.png", "metadata/thumbnail.png"):
        if kandidat in namen:
            bild = z.read(namen[kandidat])
            break
    gramm, filamente = None, []
    try:
        import kern
        info = kern.bambu_3mf_lesen(daten, os.path.basename(pfad))
        pl = next((p for p in info["platten"] if p["nr"] == platte), info["platten"][0] if info["platten"] else None)
        if pl:
            gramm = pl["gramm"]
            filamente = [{"typ": f["typ"], "farbe": f["farbe"], "gramm": f["gramm"]} for f in pl["filamente"]]
    except Exception:
        pass
    return {"bild": bild, "gramm": gramm, "filamente": filamente}


def _kamera_oeffnen(cfg):
    """TLS-Verbindung zur Druckerkamera (P1S/A1, Port 6000) mit Anmeldung – liefert (socket, naechstes_bild)."""
    host = cfg["ip"].partition(":")[0]
    roh = socket.create_connection((host, KAMERA_PORT), timeout=10)
    s = _tls_kontext().wrap_socket(roh, server_hostname=host)
    s.sendall(struct.pack("<IIII", 0x40, 0x3000, 0, 0) + b"bblp".ljust(32, b"\0") + cfg["code"].encode()[:32].ljust(32, b"\0"))

    def genau(n):
        b = bytearray()
        while len(b) < n:
            t = s.recv(min(65536, n - len(b)))
            if not t:
                raise ConnectionError("Kamera hat die Verbindung beendet")
            b += t
        return bytes(b)

    def naechstes_bild():
        for _ in range(3):
            kopf = genau(16)
            laenge = int.from_bytes(kopf[0:4], "little")
            if not 0 < laenge < 5_000_000:
                raise ValueError("Unerwartete Antwort der Kamera")
            bild = genau(laenge)
            if bild[:2] == b"\xff\xd8":
                return bild
        raise ValueError("Kein Bild von der Kamera")
    return s, naechstes_bild


def kamerabild(cfg):
    """Ein Standbild der Druckerkamera: verbinden, erstes JPEG lesen, trennen."""
    s, naechstes = _kamera_oeffnen(cfg)
    try:
        return naechstes()
    finally:
        try:
            s.close()
        except Exception:
            pass


class KameraLive:
    """3.49: Livebild – EINE Verbindung je Drucker, solange jemand zuschaut; alle Zuschauer bekommen dieselben Bilder.
    Ohne Abruf für LEERLAUF Sekunden wird die Verbindung zum Drucker getrennt."""
    LEERLAUF = 15

    def __init__(self, cfg, log=print, oeffnen=None):
        self.cfg, self.log = cfg, log
        self._oeffnen = oeffnen or _kamera_oeffnen    # Funktion cfg -> (Verbindung mit close(), naechstes_bild)
        self.bild, self.nummer, self.fehler = None, 0, ""
        self.zugriff = 0.0
        self._bed = threading.Condition()
        self._thread = None

    def _lauf(self):
        s = None
        try:
            s, naechstes = self._oeffnen(self.cfg)
            if hasattr(s, "settimeout"):
                s.settimeout(15)
            while time.time() - self.zugriff < self.LEERLAUF:
                b = naechstes()
                with self._bed:
                    self.bild, self.fehler = b, ""
                    self.nummer += 1
                    self._bed.notify_all()
        except Exception as ex:
            with self._bed:
                self.fehler = str(ex)[:150] or "Kamera nicht erreichbar"
                self._bed.notify_all()
        finally:
            if s:
                try:
                    s.close()
                except Exception:
                    pass
            with self._bed:
                self._thread = None
                self._bed.notify_all()

    def warte(self, nach_nummer, timeout=10):
        """Nächstes Bild nach nach_nummer – (nummer, bild). Startet die Verbindung bei Bedarf. ConnectionError bei Fehler."""
        ende = time.time() + timeout
        with self._bed:
            self.zugriff = time.time()
            if self._thread is None:
                self.fehler = ""
                self._thread = threading.Thread(target=self._lauf, daemon=True, name=f"kamera-{schluessel(self.cfg)}")
                self._thread.start()
            while self.nummer <= nach_nummer:
                if self.fehler and self._thread is None:
                    raise ConnectionError(self.fehler)
                rest = ende - time.time()
                if rest <= 0:
                    raise TimeoutError("Kein Bild von der Kamera")
                self._bed.wait(min(rest, 1.0))
                self.zugriff = time.time()
            return self.nummer, self.bild


# --------------------------------------------------------------------------
# Einstellungen: eigene Datei (mit Zugangscodes) – nicht in der Datenbank und damit nicht in OneDrive
# --------------------------------------------------------------------------
def konfig_datei(daten_ordner):
    return Path(daten_ordner) / "drucker.json"


# Druckertypen: Kennung -> (Anzeigename, Seriennummer nötig?, Zugangscode nötig?, Bezeichnung des Codes)
TYPEN = {
    "bambu": ("Bambu Lab (P1S, P1P, A1, A1 mini, X1)", True, True, "LAN-Zugangscode"),
    "moonraker": ("Klipper / Moonraker (Voron, Sovol, Qidi, Elegoo Neptune 4 …)", False, False, "API-Schlüssel (meist leer)"),
    "prusalink": ("Prusa – PrusaLink (MK4, MK3.9, XL, MINI, CORE One)", False, True, "Passwort bzw. API-Schlüssel"),
    "octoprint": ("OctoPrint (jeder Drucker mit OctoPrint)", False, True, "API-Schlüssel"),
    "sdcp": ("Elegoo SDCP (Centauri Carbon, Saturn/Mars)", False, False, "–"),
}


def typ_von(cfg):
    t = str((cfg or {}).get("typ") or "bambu").strip().lower()
    return t if t in TYPEN else "bambu"


def schluessel(cfg):
    """Eindeutiger Schlüssel eines Druckers (für Druckstunden und gespeicherte Codes)."""
    if typ_von(cfg) == "bambu":
        return str(cfg.get("seriennr") or "")
    return f"{typ_von(cfg)}:{cfg.get('seriennr') or cfg.get('ip') or cfg.get('name')}"


def lade(daten_ordner):
    try:
        liste = json.loads(konfig_datei(daten_ordner).read_text(encoding="utf-8"))
        return [d for d in liste if isinstance(d, dict)][:MAX_DRUCKER]
    except (OSError, ValueError):
        return []


def speichere(daten_ordner, neu):
    """neu: Liste von {name, typ, ip, seriennr, code, benutzer}. Leerer Code = bisherigen behalten."""
    alte = lade(daten_ordner)
    alt = {schluessel(d): d for d in alte}
    alt_ip = {(typ_von(d), d.get("ip")): d for d in alte}
    ergebnis = []
    for i, d in enumerate(neu[:MAX_DRUCKER]):
        name = str(d.get("name") or "").strip()[:30]
        typ = typ_von(d)
        ip = str(d.get("ip") or "").strip()
        sn = str(d.get("seriennr") or "").strip()
        code = str(d.get("code") or "").strip()
        benutzer = str(d.get("benutzer") or "").strip()[:40]
        if not (name or ip or sn or code):
            continue
        if not name:
            name = f"Drucker {i + 1}"
        _, sn_noetig, code_noetig, code_name = TYPEN[typ]
        if typ == "bambu":
            sn = sn.upper()
        if not ip:
            raise ValueError(f"{name}: Bitte die IP-Adresse eintragen.")
        if sn_noetig and not sn:
            raise ValueError(f"{name}: Bitte die Seriennummer eintragen.")
        eintrag = {"name": name, "typ": typ, "ip": ip, "seriennr": sn}
        if not code:
            frueher = alt.get(schluessel(eintrag)) or alt_ip.get((typ, ip)) or {}
            code = frueher.get("code", "")
        if code_noetig and not code:
            hilfe = {"bambu": " (steht am Drucker unter Einstellungen → Netzwerk/WLAN)",
                     "prusalink": " (steht am Drucker unter Einstellungen → Netzwerk → PrusaLink)",
                     "octoprint": " (OctoPrint → Einstellungen → Anwendungsschlüssel)"}.get(typ, "")
            raise ValueError(f"{name}: Bitte den {code_name} eintragen{hilfe}.")
        eintrag["code"] = code
        if typ == "prusalink":
            eintrag["benutzer"] = benutzer or "maker"
        ergebnis.append(eintrag)
    p = konfig_datei(daten_ordner)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(ergebnis, ensure_ascii=False, indent=1), encoding="utf-8")
    os.chmod(tmp, 0o600)
    tmp.replace(p)
    return ergebnis


def ohne_codes(liste):
    return [{"name": d.get("name", ""), "typ": typ_von(d), "ip": d.get("ip", ""), "seriennr": d.get("seriennr", ""),
             "benutzer": d.get("benutzer", ""), "code_gesetzt": bool(d.get("code"))} for d in liste]


def typen_liste():
    """Für die Oberflächen: [{typ, name, seriennr, code, code_name}]"""
    return [{"typ": k, "name": v[0], "seriennr": v[1], "code": v[2], "code_name": v[3]} for k, v in TYPEN.items()]


# --------------------------------------------------------------------------
# Minimaler MQTT-Client
# --------------------------------------------------------------------------
def _str(s):
    b = s.encode("utf-8")
    return struct.pack("!H", len(b)) + b


def _paket(typ, rumpf):
    laenge, kodiert = len(rumpf), bytearray()
    while True:
        byte = laenge % 128
        laenge //= 128
        kodiert.append(byte | (0x80 if laenge else 0))
        if not laenge:
            break
    return bytes([typ]) + bytes(kodiert) + rumpf


class MqttFehler(Exception):
    pass


class Verbindung:
    def __init__(self, host, port, benutzer, passwort, client_id, timeout=10):
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE   # der Drucker hat ein eigenes, nicht prüfbares Zertifikat (nur im Heimnetz)
        roh = socket.create_connection((host, port), timeout=timeout)
        self.s = ctx.wrap_socket(roh, server_hostname=host)
        self.s.settimeout(timeout)
        flags = 0x80 | 0x40 | 0x02           # Benutzername, Passwort, „clean session“
        rumpf = _str("MQTT") + bytes([4, flags]) + struct.pack("!H", 60) + _str(client_id) + _str(benutzer) + _str(passwort)
        self.s.sendall(_paket(0x10, rumpf))
        typ, daten = self.lesen()
        if typ != 0x20 or len(daten) < 2:
            raise MqttFehler("Unerwartete Antwort des Druckers")
        if daten[1] in (4, 5):
            raise MqttFehler("Zugangscode falsch")
        if daten[1] != 0:
            raise MqttFehler(f"Drucker lehnt Verbindung ab (Code {daten[1]})")

    def _genau(self, n):
        puffer = bytearray()
        while len(puffer) < n:
            teil = self.s.recv(n - len(puffer))
            if not teil:
                raise MqttFehler("Verbindung vom Drucker getrennt")
            puffer += teil
        return bytes(puffer)

    def lesen(self):
        kopf = self._genau(1)[0]
        mult, laenge = 1, 0
        for _ in range(4):
            b = self._genau(1)[0]
            laenge += (b & 0x7F) * mult
            mult *= 128
            if not b & 0x80:
                break
        return kopf & 0xF0, self._genau(laenge) if laenge else b""

    def abonnieren(self, thema):
        self.s.sendall(_paket(0x82, struct.pack("!H", 1) + _str(thema) + b"\x00"))

    def senden(self, thema, text):
        self.s.sendall(_paket(0x30, _str(thema) + text.encode("utf-8")))

    def ping(self):
        self.s.sendall(b"\xC0\x00")

    def schliessen(self):
        try:
            self.s.sendall(b"\xE0\x00")
            self.s.close()
        except OSError:
            pass


def nachricht_auslesen(kopf_flags, daten):
    """PUBLISH zerlegen -> (thema, nutzdaten)."""
    tl = struct.unpack("!H", daten[:2])[0]
    thema = daten[2:2 + tl].decode("utf-8", "replace")
    rest = daten[2 + tl:]
    if (kopf_flags >> 1) & 0x03:          # QoS > 0: Paket-ID überspringen
        rest = rest[2:]
    return thema, rest


# --------------------------------------------------------------------------
# Ein Drucker: Hintergrund-Thread, der verbunden bleibt und den Stand zusammenführt
# --------------------------------------------------------------------------
def _zusammenfuehren(ziel, neu):
    for k, v in neu.items():
        if isinstance(v, dict) and isinstance(ziel.get(k), dict):
            _zusammenfuehren(ziel[k], v)
        else:
            ziel[k] = v


def _spule(fach):
    """Angaben zur Spule für „Material aus AMS übernehmen“ (Bambu-Spulen melden Sorte und Gewicht über den Chip)."""
    def kurz(t, n=40):
        return str(t or "").strip()[:n]
    try:
        gewicht = int(float(fach.get("tray_weight") or 0))
    except (TypeError, ValueError):
        gewicht = 0
    idx = kurz(fach.get("tray_info_idx"), 12)
    return {"sorte": kurz(fach.get("tray_sub_brands")), "gewicht": gewicht if 0 < gewicht <= 10000 else None,
            "hersteller": "Bambu Lab" if idx.startswith("GF") else ""}


class Drucker:
    def __init__(self, cfg, log=print, sekunden=0.0):
        self.cfg, self.log = cfg, log
        self.sekunden = float(sekunden or 0)     # 3.27: gezählte reine Druckzeit (für die Wartung)
        self._lauf_ts = None
        self.stand = {}
        self.verbunden = False
        self.fehler = ""
        self.letzte_meldung = 0.0
        self.fertig_seit = None
        self._alt_status = None
        self.druckdatei = {}          # 3.32: {"name", "platte", "bild", "gramm", "filamente", "fehler", "zeit"}
        self._datei_laeuft = False
        self._kamera = (0.0, None)
        self.live = KameraLive(cfg, log)
        self._verbindung = None       # 3.35: offene MQTT-Verbindung (für „Licht an/aus“)
        self._sende_sperre = threading.Lock()
        self._seq = 0
        self._stop = threading.Event()
        self._sperre = threading.Lock()
        self.thread = threading.Thread(target=self._lauf, daemon=True, name=f"drucker-{schluessel(cfg)}")
        self.thread.start()

    def stoppen(self):
        self._stop.set()

    def _lauf(self):
        pause = 5
        while not self._stop.is_set():
            v = None
            try:
                host, _, port = self.cfg["ip"].partition(":")
                v = Verbindung(host, int(port or PORT), "bblp", self.cfg["code"], f"druckverwaltung-{os.getpid()}-{self.cfg['seriennr'][-4:]}")
                sn = self.cfg["seriennr"]
                v.abonnieren(f"device/{sn}/report")
                letzter_push = 0
                letzter_ping = time.time()
                self.verbunden, self.fehler, pause = True, "", 5
                self._verbindung = v
                v.s.settimeout(5)
                while not self._stop.is_set():
                    jetzt = time.time()
                    if jetzt - letzter_push > PUSHALL_ABSTAND:
                        with self._sende_sperre:
                            v.senden(f"device/{sn}/request",
                                     json.dumps({"pushing": {"sequence_id": "0", "command": "pushall", "version": 1, "push_target": 1}}))
                        letzter_push = jetzt
                    if jetzt - letzter_ping > 30:
                        with self._sende_sperre:
                            v.ping()
                        letzter_ping = jetzt
                    try:
                        roh = v._genau(1)[0]
                    except socket.timeout:
                        if self.letzte_meldung and time.time() - self.letzte_meldung > 120:
                            raise MqttFehler("Keine Meldungen mehr vom Drucker")
                        continue
                    v.s.settimeout(30)
                    mult, laenge = 1, 0
                    for _ in range(4):
                        b = v._genau(1)[0]
                        laenge += (b & 0x7F) * mult
                        mult *= 128
                        if not b & 0x80:
                            break
                    daten = v._genau(laenge) if laenge else b""
                    v.s.settimeout(5)
                    if roh & 0xF0 == 0x30:
                        _, nutz = nachricht_auslesen(roh & 0x0F, daten)
                        self._verarbeiten(nutz)
            except (OSError, MqttFehler, ValueError, ssl.SSLError) as ex:
                self.verbunden = False
                text = str(ex)
                if isinstance(ex, (ConnectionRefusedError, socket.timeout, TimeoutError)) or "timed out" in text:
                    text = "nicht erreichbar (aus?)"
                elif isinstance(ex, OSError) and "No route" in text:
                    text = "nicht erreichbar (aus?)"
                if text != self.fehler:
                    self.log(f"Drucker {self.cfg['name']}: {text}")
                self.fehler = text
            finally:
                self._verbindung = None
                if v:
                    v.schliessen()
            self._stop.wait(pause)
            pause = min(pause * 2, 60)

    def _verarbeiten(self, nutz):
        try:
            d = json.loads(nutz.decode("utf-8", "replace"))
        except ValueError:
            return
        p = d.get("print")
        if not isinstance(p, dict):
            return
        with self._sperre:
            _zusammenfuehren(self.stand, p)
            self.letzte_meldung = time.time()
            st = self.stand.get("gcode_state")
            jetzt = time.time()
            if st == "RUNNING" and self._alt_status == "RUNNING" and self._lauf_ts:
                self.sekunden += min(jetzt - self._lauf_ts, 120)    # Lücken (Verbindung weg) nicht mitzählen
            self._lauf_ts = jetzt if st == "RUNNING" else None
            if st == "FINISH" and self._alt_status in ("RUNNING", "PAUSE", "PREPARE"):
                self.fertig_seit = time.time()
            if st in ("RUNNING", "PREPARE"):
                self.fertig_seit = None
            self._alt_status = st
            name = self.stand.get("subtask_name") or ""
            m = re.search(r"plate_(\d+)", str(self.stand.get("gcode_file") or ""))
            platte = int(m.group(1)) if m else 1
        # 3.32: Druckdatei holen, sobald ein neuer Druck läuft (Fehlversuch frühestens nach 10 Minuten wiederholen)
        if name and st in ("RUNNING", "PREPARE", "PAUSE", "FINISH") and not self._datei_laeuft:
            dd = self.druckdatei
            neu = dd.get("name") != name or dd.get("platte") != platte
            if neu or (dd.get("fehler") and time.time() - dd.get("zeit", 0) > 600):
                self._datei_laeuft = True
                threading.Thread(target=self._datei_holen, args=(name, platte), daemon=True).start()

    def _datei_holen(self, name, platte):
        try:
            d = druckdatei_lesen(self.cfg, name, platte)
            self.druckdatei = dict(d, name=name, platte=platte, fehler="", zeit=time.time())
        except Exception as ex:
            self.druckdatei = {"name": name, "platte": platte, "fehler": str(ex)[:200], "zeit": time.time()}
            self.log(f"Drucker {self.cfg['name']}: Druckdatei nicht gelesen ({ex})")
        finally:
            self._datei_laeuft = False

    def licht(self, an):
        """3.35: Kammerlicht ein-/ausschalten (einziger Befehl, den das Programm an den Drucker schickt)."""
        v = self._verbindung
        if not v or not self.verbunden:
            raise ValueError(f"{self.cfg['name']} ist nicht verbunden.")
        self._seq += 1
        befehl = {"system": {"sequence_id": str(1000 + self._seq), "command": "ledctrl", "led_node": "chamber_light",
                             "led_mode": "on" if an else "off", "led_on_time": 500, "led_off_time": 500,
                             "loop_times": 0, "interval_time": 0}}
        with self._sende_sperre:
            v.senden(f"device/{self.cfg['seriennr']}/request", json.dumps(befehl))
        with self._sperre:     # sofort anzeigen – der Drucker bestätigt mit der nächsten Meldung
            liste = [l for l in self.stand.get("lights_report") or [] if isinstance(l, dict) and l.get("node") != "chamber_light"]
            self.stand["lights_report"] = liste + [{"node": "chamber_light", "mode": "on" if an else "off"}]
        return self.cfg["name"]

    def kamerabild(self):
        """Standbild höchstens alle 3 Sekunden neu holen."""
        zeit, bild = self._kamera
        if self.live._thread is not None and self.live.bild:   # läuft gerade das Livebild: dessen neuestes Bild nehmen
            return self.live.bild
        if bild and time.time() - zeit < 3:
            return bild
        bild = kamerabild(self.cfg)
        self._kamera = (time.time(), bild)
        return bild

    def zustand(self):
        """Aufbereiteter Stand für die Anzeige (ohne Zugangscode)."""
        with self._sperre:
            p = json.loads(json.dumps(self.stand))
        z = {"name": self.cfg["name"], "typ": "bambu", "verbunden": self.verbunden, "fehler": self.fehler}
        if not self.verbunden or not p:
            z.update(status="OFFLINE", status_text=STATUS_TEXT["OFFLINE"] if not p or not self.verbunden else "verbinde …")
            if self.verbunden and not p:
                z["status_text"] = "verbunden – warte auf Meldung"
            return z
        st = p.get("gcode_state") or "IDLE"
        zahl = lambda k: (float(p[k]) if isinstance(p.get(k), (int, float, str)) and str(p.get(k)).replace(".", "", 1).lstrip("-").isdigit() else None)
        rest = zahl("mc_remaining_time")
        z.update(status=st, status_text=STATUS_TEXT.get(st, st.lower()),
                 prozent=zahl("mc_percent"), rest_min=int(rest) if rest is not None else None,
                 schicht=int(zahl("layer_num") or 0), schichten=int(zahl("total_layer_num") or 0),
                 datei=p.get("subtask_name") or p.get("gcode_file") or "",
                 duese=zahl("nozzle_temper"), duese_ziel=zahl("nozzle_target_temper"),
                 bett=zahl("bed_temper"), bett_ziel=zahl("bed_target_temper"),
                 fertig_seit=self.fertig_seit, alter_s=int(time.time() - self.letzte_meldung))
        # 3.32: weitere Angaben
        stufe = zahl("stg_cur")
        z["phase"] = PHASEN.get(int(stufe), "") if stufe is not None and st in ("RUNNING", "PREPARE", "PAUSE") else ""
        if z.get("rest_min") is not None and st in ("RUNNING", "PREPARE", "PAUSE"):
            z["fertig_um"] = time.strftime("%H:%M", time.localtime(time.time() + z["rest_min"] * 60))
        tempo = zahl("spd_lvl")
        z["tempo"] = TEMPO.get(int(tempo), "") if tempo is not None else ""
        proz = lambda k: round(zahl(k) / 15 * 100) if zahl(k) is not None and 0 <= zahl(k) <= 15 else None
        z["luefter"] = {"bauteil": proz("cooling_fan_speed"), "hilfs": proz("big_fan1_speed"), "gehaeuse": proz("big_fan2_speed")}
        licht = next((l.get("mode") for l in p.get("lights_report") or [] if isinstance(l, dict) and l.get("node") == "chamber_light"), None)
        z["licht"] = None if licht is None else licht == "on"
        z["wlan"] = str(p.get("wifi_signal") or "")
        z["sd"] = p.get("sdcard") if isinstance(p.get("sdcard"), bool) else None
        dm = zahl("nozzle_diameter")
        z["duese_info"] = " · ".join(t for t in ((f"{dm:.1f} mm".replace(".", ",") if dm else ""),
                                                DUESEN_MATERIAL.get(str(p.get("nozzle_type") or ""), "")) if t)
        dd = self.druckdatei if self.druckdatei.get("name") == (p.get("subtask_name") or "") else {}
        z["vorschau"] = bool(dd.get("bild"))
        z["druck_gramm"] = dd.get("gramm")
        z["druck_filamente"] = dd.get("filamente") or []
        z["kamera"] = True
        # AMS / AMS lite: Fächer mit Farbe, Material und Restmenge; aktives Fach markieren
        faecher = []
        ams = p.get("ams") if isinstance(p.get("ams"), dict) else {}
        aktiv = str(ams.get("tray_now", ""))
        ams_info = []
        for einheit in ams.get("ams", []) or []:
            try:
                fe = int(einheit.get("humidity"))
            except (TypeError, ValueError):
                fe = None
            try:
                fp = int(float(einheit.get("humidity_raw")))
            except (TypeError, ValueError):
                fp = None
            try:
                tp = float(einheit.get("temp"))
            except (TypeError, ValueError):
                tp = None
            ams_info.append({"nr": int(einheit.get("id", 0) or 0) + 1, "feuchte_stufe": fe if fe and 1 <= fe <= 5 else None,
                             "feuchte": fp if fp is not None and 0 < fp <= 100 else None, "temp": tp if tp and tp > 0 else None})
            for fach in einheit.get("tray", []) or []:
                try:
                    nr = int(einheit.get("id", 0)) * 4 + int(fach.get("id", 0))
                except (TypeError, ValueError):
                    continue
                if not fach.get("tray_type"):
                    faecher.append({"nr": nr, "leer": True})
                    continue
                faecher.append({"nr": nr, "material": fach.get("tray_type", ""), "farbe": "#" + str(fach.get("tray_color", "888888FF"))[:6],
                                "rest": fach.get("remain") if isinstance(fach.get("remain"), int) and fach.get("remain") >= 0 else None,
                                "aktiv": str(nr) == aktiv, **_spule(fach)})
        ext = p.get("vt_tray") if isinstance(p.get("vt_tray"), dict) else None
        if ext and ext.get("tray_type"):
            faecher.append({"nr": 254, "extern": True, "material": ext.get("tray_type", ""), "farbe": "#" + str(ext.get("tray_color", "888888FF"))[:6],
                            "aktiv": aktiv == "254", **_spule(ext)})
        z["faecher"] = faecher
        z["ams"] = ams_info
        # Fehler des Druckers (HMS-Codes) – Klartext gibt es in Bambu Handy / am Drucker
        hms = []
        for h in p.get("hms", []) or []:
            try:
                a, c = int(h.get("attr", 0)), int(h.get("code", 0))
                hms.append(f"{a >> 16:04X}_{a & 0xFFFF:04X}_{c >> 16:04X}_{c & 0xFFFF:04X}")
            except (TypeError, ValueError):
                pass
        if p.get("print_error"):
            try:
                e = int(p["print_error"])
                hms.append(f"{e >> 16:04X}_{e & 0xFFFF:04X}")
            except (TypeError, ValueError):
                pass
        z["fehlercodes"] = hms
        z["fehler_texte"] = [{"code": c, "text": HMS.text(c) if HMS else ""} for c in hms]
        return z


# --------------------------------------------------------------------------
# Verwaltung aller Drucker
# --------------------------------------------------------------------------
STUNDEN_DATEI = "drucker_stunden.json"


class Druckerpark:
    def __init__(self, daten_ordner, log=print):
        self.ordner, self.log = daten_ordner, log
        self.drucker = []
        self._sperre = threading.Lock()
        self.neu_laden()
        threading.Thread(target=self._stunden_merken, daemon=True, name="drucker-stunden").start()

    def _stunden_laden(self):
        try:
            return json.loads((Path(self.ordner) / STUNDEN_DATEI).read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def stunden_speichern(self):
        """3.27: Druckzeit je Drucker in drucker_stunden.json (für die Wartungs-Erinnerung)."""
        daten = self._stunden_laden()
        with self._sperre:
            for d in self.drucker:
                daten[schluessel(d.cfg)] = {"name": d.cfg["name"], "sekunden": round(d.sekunden)}
        p = Path(self.ordner) / STUNDEN_DATEI
        tmp = p.with_suffix(".tmp")
        try:
            tmp.write_text(json.dumps(daten, indent=1), encoding="utf-8")
            tmp.replace(p)
        except OSError as ex:
            self.log(f"Druckstunden konnten nicht gespeichert werden: {ex}")

    def _stunden_merken(self):
        while True:
            time.sleep(300)
            if self.drucker:
                self.stunden_speichern()

    def neu_laden(self):
        if self.drucker:
            self.stunden_speichern()
        alt = self._stunden_laden()
        global HMS
        if HMS is None and any(typ_von(c) == "bambu" for c in lade(self.ordner)):
            HMS = HmsTexte(self.ordner, self.log)      # Fehlertexte nur für Bambu-Lab-Drucker
        with self._sperre:
            for d in self.drucker:
                d.stoppen()
            self.drucker = [neuer_drucker(c, self.log, (alt.get(schluessel(c)) or {}).get("sekunden", 0)) for c in lade(self.ordner)]
        if self.drucker:
            self.log(f"Druckerstatus: {len(self.drucker)} Drucker eingerichtet ({', '.join(d.cfg['name'] for d in self.drucker)})")

    def zustaende(self):
        with self._sperre:
            return [d.zustand() for d in self.drucker]

    def _drucker(self, nr):
        with self._sperre:
            if not 0 <= nr < len(self.drucker):
                raise ValueError("Drucker nicht gefunden")
            return self.drucker[nr]

    def vorschau(self, nr):
        return self._drucker(nr).druckdatei.get("bild")

    def kamerabild(self, nr):
        return self._drucker(nr).kamerabild()

    def kamera_live(self, nr):
        live = getattr(self._drucker(nr), "live", None)
        if live is None:
            raise ValueError("Dieser Drucker hat keine Kamera, die das Programm lesen kann.")
        return live

    def licht(self, nr, an):
        return self._drucker(nr).licht(bool(an))


def neuer_drucker(cfg, log=print, sekunden=0.0):
    """Passenden Treiber zum Feld „typ“ starten."""
    typ = typ_von(cfg)
    if typ == "bambu":
        return Drucker(cfg, log, sekunden)
    import drucker_andere
    return drucker_andere.TREIBER[typ](cfg, log, sekunden)
