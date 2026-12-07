# -*- coding: utf-8 -*-
"""Status von Bambu-Lab-Druckern (P1S, A1, …) im Heimnetz mitlesen – für die Statusanzeige.

Die Drucker melden ihren Zustand über MQTT (verschlüsselt, Port 8883, Benutzer „bblp“, Passwort = LAN-Zugangscode).
Hier wird NUR gelesen: abonniert wird device/<Seriennummer>/report, gesendet wird einzig die Bitte „pushall“
(vollständigen Stand schicken). Es werden keine Druckbefehle verschickt. Bambu Cloud / Bambu Studio bleiben unberührt.

Ohne Zusatzpakete: ein kleiner MQTT-3.1.1-Client mit der Python-Standardbibliothek.
"""
import json
import os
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


# --------------------------------------------------------------------------
# Einstellungen: eigene Datei (mit Zugangscodes) – nicht in der Datenbank und damit nicht in OneDrive
# --------------------------------------------------------------------------
def konfig_datei(daten_ordner):
    return Path(daten_ordner) / "drucker.json"


def lade(daten_ordner):
    try:
        liste = json.loads(konfig_datei(daten_ordner).read_text(encoding="utf-8"))
        return [d for d in liste if isinstance(d, dict)][:MAX_DRUCKER]
    except (OSError, ValueError):
        return []


def speichere(daten_ordner, neu):
    """neu: Liste von {name, ip, seriennr, code}. Leerer Code = bisherigen behalten."""
    alt = {d.get("seriennr"): d for d in lade(daten_ordner)}
    ergebnis = []
    for i, d in enumerate(neu[:MAX_DRUCKER]):
        name = str(d.get("name") or "").strip()[:30]
        ip = str(d.get("ip") or "").strip()
        sn = str(d.get("seriennr") or "").strip().upper()
        code = str(d.get("code") or "").strip()
        if not (name or ip or sn or code):
            continue
        if not name:
            name = f"Drucker {i + 1}"
        if not ip or not sn:
            raise ValueError(f"{name}: Bitte IP-Adresse und Seriennummer eintragen.")
        if not code:
            code = (alt.get(sn) or {}).get("code", "")
        if not code:
            raise ValueError(f"{name}: Bitte den LAN-Zugangscode eintragen (steht am Drucker unter Einstellungen → Netzwerk/WLAN).")
        ergebnis.append({"name": name, "ip": ip, "seriennr": sn, "code": code})
    p = konfig_datei(daten_ordner)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(ergebnis, ensure_ascii=False, indent=1), encoding="utf-8")
    os.chmod(tmp, 0o600)
    tmp.replace(p)
    return ergebnis


def ohne_codes(liste):
    return [{"name": d["name"], "ip": d["ip"], "seriennr": d["seriennr"], "code_gesetzt": bool(d.get("code"))} for d in liste]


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
    def __init__(self, cfg, log=print):
        self.cfg, self.log = cfg, log
        self.stand = {}
        self.verbunden = False
        self.fehler = ""
        self.letzte_meldung = 0.0
        self.fertig_seit = None
        self._alt_status = None
        self._stop = threading.Event()
        self._sperre = threading.Lock()
        self.thread = threading.Thread(target=self._lauf, daemon=True, name=f"drucker-{cfg['seriennr']}")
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
                v.s.settimeout(5)
                while not self._stop.is_set():
                    jetzt = time.time()
                    if jetzt - letzter_push > PUSHALL_ABSTAND:
                        v.senden(f"device/{sn}/request",
                                 json.dumps({"pushing": {"sequence_id": "0", "command": "pushall", "version": 1, "push_target": 1}}))
                        letzter_push = jetzt
                    if jetzt - letzter_ping > 30:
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
            if st == "FINISH" and self._alt_status in ("RUNNING", "PAUSE", "PREPARE"):
                self.fertig_seit = time.time()
            if st in ("RUNNING", "PREPARE"):
                self.fertig_seit = None
            self._alt_status = st

    def zustand(self):
        """Aufbereiteter Stand für die Anzeige (ohne Zugangscode)."""
        with self._sperre:
            p = json.loads(json.dumps(self.stand))
        z = {"name": self.cfg["name"], "verbunden": self.verbunden, "fehler": self.fehler}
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
        # AMS / AMS lite: Fächer mit Farbe, Material und Restmenge; aktives Fach markieren
        faecher = []
        ams = p.get("ams") if isinstance(p.get("ams"), dict) else {}
        aktiv = str(ams.get("tray_now", ""))
        for einheit in ams.get("ams", []) or []:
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
        return z


# --------------------------------------------------------------------------
# Verwaltung aller Drucker
# --------------------------------------------------------------------------
class Druckerpark:
    def __init__(self, daten_ordner, log=print):
        self.ordner, self.log = daten_ordner, log
        self.drucker = []
        self._sperre = threading.Lock()
        self.neu_laden()

    def neu_laden(self):
        with self._sperre:
            for d in self.drucker:
                d.stoppen()
            self.drucker = [Drucker(c, self.log) for c in lade(self.ordner)]
        if self.drucker:
            self.log(f"Druckerstatus: {len(self.drucker)} Drucker eingerichtet ({', '.join(d.cfg['name'] for d in self.drucker)})")

    def zustaende(self):
        with self._sperre:
            return [d.zustand() for d in self.drucker]
