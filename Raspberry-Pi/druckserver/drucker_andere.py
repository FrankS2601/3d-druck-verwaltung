# -*- coding: utf-8 -*-
"""Drucker anderer Hersteller für die Statusanzeige – nur lesen (einzige Ausnahme: Licht bei Elegoo SDCP).

Treiber (Feld „typ“ in drucker.json):
  moonraker  Klipper mit Moonraker – Voron, Sovol SV06/SV08, Qidi, Elegoo Neptune 4, Creality mit Moonraker …
             HTTP, Standard-Port 7125. API-Schlüssel nur nötig, wenn Moonraker ihn verlangt.
  prusalink  Prusa MK4/MK4S, MK3.9, XL, MINI/MINI+, CORE One (PrusaLink, HTTP-Port 80).
             Anmeldung mit Benutzer „maker“ + Passwort (Digest) oder – ältere Geräte/MK3 – mit API-Schlüssel.
  octoprint  OctoPrint (jeder Drucker, der an einem OctoPrint-Rechner hängt). API-Schlüssel nötig.
  sdcp       Elegoo SDCP – Centauri Carbon sowie Saturn-/Mars-Harzdrucker (WebSocket Port 3030).

Alle Treiber liefern mit zustand() dasselbe Format wie der Bambu-Treiber (drucker.Drucker.zustand), damit
Statusanzeige, Web-App und Windows-Programm nichts über den Hersteller wissen müssen. Was ein Drucker nicht
meldet (AMS, Lüfter, Licht …), bleibt leer bzw. None.

Nur Python-Standardbibliothek. Neue Hersteller: Klasse von AbfrageDrucker ableiten, abfragen() schreiben,
in TREIBER und in drucker.TYPEN eintragen – siehe DRUCKER.md im Projekt.
"""
import base64
import hashlib
import json
import os
import re
import socket
import struct
import threading
import time
import urllib.error
import urllib.parse
import urllib.request

import drucker as _dr

DATEI_ENDUNGEN = re.compile(r"(\.gcode)?\.3mf$|\.(b?gcode|gco|g|ctb|goo|prz|jxs)$", re.I)


def _stamm(name):
    """Dateiname ohne Ordner und ohne Endung – so wird er auch in der Anzeige und für die Auftragszuordnung benutzt."""
    name = str(name or "").replace("\\", "/").rsplit("/", 1)[-1]
    return DATEI_ENDUNGEN.sub("", name)


def _zahl(v):
    try:
        f = float(v)
        return f if f == f else None
    except (TypeError, ValueError):
        return None


def _host_port(ip, standard):
    ip = str(ip or "").strip()
    ip = re.sub(r"^https?://", "", ip).rstrip("/")
    if ip.startswith("["):                       # IPv6 [::1]:7125
        host, _, rest = ip[1:].partition("]")
        return host, int(rest.lstrip(":") or standard)
    host, _, port = ip.partition(":")
    return host, int(port or standard)


class HttpFehler(Exception):
    def __init__(self, code, text=""):
        super().__init__(f"HTTP {code} {text}".strip())
        self.code = code


# --------------------------------------------------------------------------
# Livebild aus einer HTTP-Quelle (Einzelbilder oder MJPEG-Strom) – passt zu drucker.KameraLive
# --------------------------------------------------------------------------
def mjpeg_oeffnen(url, kopf=None, timeout=10):
    """Öffnet einen MJPEG-Strom (multipart/x-mixed-replace). Rückgabe (Antwort, naechstes_bild)."""
    anfrage = urllib.request.Request(url, headers=kopf or {})
    antwort = urllib.request.urlopen(anfrage, timeout=timeout)
    typ = antwort.headers.get("Content-Type", "")
    if "image/jpeg" in typ:                      # kein Strom, sondern ein Einzelbild
        einmal = [antwort.read(5_000_000)]

        def naechstes():
            if einmal:
                return einmal.pop()
            raise ConnectionError("Die Kamera liefert nur Einzelbilder")
        return antwort, naechstes
    puffer = bytearray()

    def naechstes():
        while True:
            a = puffer.find(b"\xff\xd8")
            if a >= 0:
                e = puffer.find(b"\xff\xd9", a + 2)
                if e >= 0:
                    bild = bytes(puffer[a:e + 2])
                    del puffer[:e + 2]
                    return bild
            elif len(puffer) > 2:
                del puffer[:-2]
            if len(puffer) > 8_000_000:
                raise ConnectionError("Kamerastrom unlesbar")
            stueck = antwort.read1(65536) if hasattr(antwort, "read1") else antwort.read(16384)
            if not stueck:
                raise ConnectionError("Kamerastrom beendet")
            puffer.extend(stueck)
    return antwort, naechstes


def schnappschuss_oeffnen(url, kopf=None, abstand=0.5, timeout=10):
    """Livebild aus wiederholten Einzelbildern (z. B. /webcam/?action=snapshot)."""
    class _Halter:
        def close(self):
            pass
    zuletzt = [0.0]

    def naechstes():
        warten = abstand - (time.time() - zuletzt[0])
        if warten > 0:
            time.sleep(warten)
        zuletzt[0] = time.time()
        with urllib.request.urlopen(urllib.request.Request(url, headers=kopf or {}), timeout=timeout) as a:
            daten = a.read(5_000_000)
        if not daten.startswith(b"\xff\xd8"):
            raise ConnectionError("Die Kamera hat kein JPEG-Bild geliefert")
        return daten
    return _Halter(), naechstes


# --------------------------------------------------------------------------
# Gemeinsame Grundlage: fragt alle paar Sekunden ab und baut daraus den Zustand
# --------------------------------------------------------------------------
class AbfrageDrucker:
    TYP = ""
    TAKT = 5                 # Sekunden zwischen zwei Abfragen
    STANDARD_PORT = 80

    def __init__(self, cfg, log=print, sekunden=0.0):
        self.cfg, self.log = cfg, log
        self.sekunden = float(sekunden or 0)
        self.verbunden = False
        self.fehler = ""
        self.letzte_meldung = 0.0
        self.fertig_seit = None
        self.druckdatei = {}     # {"name", "bild", "gramm", "filamente", "fehler", "zeit"}
        self.live = None         # drucker.KameraLive, wenn der Drucker eine lesbare Kamera hat
        self.stand = {}          # Ergebnis von abfragen(): siehe _leerer_stand()
        self._alt_status = None
        self._lauf_ts = None
        self._sperre = threading.Lock()
        self._stop = threading.Event()
        self.host, self.port = _host_port(cfg.get("ip"), self.STANDARD_PORT)
        self.thread = threading.Thread(target=self._lauf, daemon=True, name=f"drucker-{_dr.schluessel(cfg)}")
        self.thread.start()

    # ---- von den Treibern zu füllen ----
    def abfragen(self):
        """Liefert ein dict wie _leerer_stand(). Wirft bei Verbindungsfehlern eine Exception."""
        raise NotImplementedError

    def licht(self, an):
        raise ValueError(f"{self.cfg['name']}: Das Licht lässt sich bei diesem Drucker nicht über das Programm schalten.")

    # ---- Hilfen ----
    @staticmethod
    def _leerer_stand():
        return {"status": "IDLE", "datei": "", "prozent": None, "rest_min": None, "schicht": 0, "schichten": 0,
                "duese": None, "duese_ziel": None, "bett": None, "bett_ziel": None, "kammer": None,
                "phase": "", "licht": None, "luefter": {}, "duese_info": "", "fehlercodes": [], "fehler_texte": []}

    def basis_url(self):
        return f"http://{self.host}:{self.port}" if self.port != 80 else f"http://{self.host}"

    def http(self, pfad, kopf=None, roh=False, timeout=8):
        url = pfad if pfad.startswith("http") else self.basis_url() + pfad
        anfrage = urllib.request.Request(url, headers=dict(kopf or self.kopf()))
        try:
            with self.oeffner().open(anfrage, timeout=timeout) as a:
                daten = a.read(10_000_000)
        except urllib.error.HTTPError as ex:
            raise HttpFehler(ex.code, ex.reason) from None
        return daten if roh else json.loads(daten.decode("utf-8", "replace") or "null")

    def kopf(self):
        return {"Accept": "application/json"}

    def oeffner(self):
        return urllib.request.build_opener()

    def stoppen(self):
        self._stop.set()

    def _lauf(self):
        pause = self.TAKT
        while not self._stop.is_set():
            try:
                neu = self.abfragen()
                self._uebernehmen(neu)
                if not self.verbunden:
                    self.log(f"Drucker {self.cfg['name']}: verbunden")
                self.verbunden, self.fehler, pause = True, "", self.TAKT
            except Exception as ex:
                text = self._fehlertext(ex)
                if text != self.fehler:
                    self.log(f"Drucker {self.cfg['name']}: {text}")
                self.verbunden, self.fehler = False, text
                pause = min(max(pause * 2, 10), 60)
            self._stop.wait(pause)

    @staticmethod
    def _fehlertext(ex):
        t = str(ex)
        if isinstance(ex, HttpFehler) and ex.code in (401, 403):
            return "Anmeldung abgelehnt – Zugangscode/API-Schlüssel prüfen"
        if isinstance(ex, (socket.timeout, TimeoutError, ConnectionRefusedError)) or "timed out" in t or "refused" in t \
                or "No route" in t or "unreachable" in t.lower():
            return "nicht erreichbar (aus?)"
        if isinstance(ex, urllib.error.URLError):
            return f"nicht erreichbar ({ex.reason})"[:120]
        return t[:160] or ex.__class__.__name__

    def _uebernehmen(self, neu):
        jetzt = time.time()
        with self._sperre:
            st = neu.get("status") or "IDLE"
            if st == "RUNNING" and self._alt_status == "RUNNING" and self._lauf_ts:
                self.sekunden += min(jetzt - self._lauf_ts, 120)
            self._lauf_ts = jetzt if st == "RUNNING" else None
            if st == "FINISH" and self._alt_status in ("RUNNING", "PAUSE", "PREPARE"):
                self.fertig_seit = jetzt
            if st in ("RUNNING", "PREPARE"):
                self.fertig_seit = None
            self._alt_status = st
            self.stand = neu
            self.letzte_meldung = jetzt
        name = neu.get("datei_voll") or neu.get("datei")
        if name and st in ("RUNNING", "PREPARE", "PAUSE", "FINISH") and self.druckdatei.get("name") != name:
            self.druckdatei = {"name": name, "zeit": jetzt}
            threading.Thread(target=self._datei_holen, args=(name,), daemon=True).start()

    def _datei_holen(self, name):
        """Vorschaubild und Filamentmenge zur laufenden Datei (wenn der Drucker das anbietet)."""
        try:
            info = self.dateiinfo(name) or {}
            self.druckdatei = dict(info, name=name, fehler="", zeit=time.time())
        except Exception as ex:
            self.druckdatei = {"name": name, "fehler": str(ex)[:200], "zeit": time.time()}

    def dateiinfo(self, name):
        return {}

    def kamerabild(self):
        if not self.live:
            raise ValueError("Dieser Drucker hat keine Kamera, die das Programm lesen kann.")
        if self.live._thread is not None and self.live.bild:
            return self.live.bild
        _, bild = self.live.warte(self.live.nummer, timeout=10)
        return bild

    def zustand(self):
        with self._sperre:
            p = dict(self.stand)
        z = {"name": self.cfg["name"], "typ": self.TYP, "verbunden": self.verbunden, "fehler": self.fehler}
        if not self.verbunden or not p:
            z.update(status="OFFLINE", status_text=_dr.STATUS_TEXT["OFFLINE"])
            return z
        st = p.get("status") or "IDLE"
        z.update({k: p.get(k) for k in ("prozent", "rest_min", "schicht", "schichten", "duese", "duese_ziel", "bett", "bett_ziel")})
        z.update(status=st, status_text=p.get("status_text") or _dr.STATUS_TEXT.get(st, st.lower()),
                 datei=p.get("datei") or "", fertig_seit=self.fertig_seit, alter_s=int(time.time() - self.letzte_meldung),
                 phase=p.get("phase", "") if st in ("RUNNING", "PREPARE", "PAUSE") else "", tempo="",
                 luefter=p.get("luefter") or {}, licht=p.get("licht"), wlan="", sd=None, duese_info=p.get("duese_info", ""),
                 faecher=[], ams=[], fehlercodes=p.get("fehlercodes") or [], fehler_texte=p.get("fehler_texte") or [])
        z["schicht"] = int(z.get("schicht") or 0)
        z["schichten"] = int(z.get("schichten") or 0)
        if z.get("rest_min") is not None and st in ("RUNNING", "PREPARE", "PAUSE"):
            z["fertig_um"] = time.strftime("%H:%M", time.localtime(time.time() + z["rest_min"] * 60))
        dd = self.druckdatei if self.druckdatei.get("name") == (p.get("datei_voll") or p.get("datei")) else {}
        z["vorschau"] = bool(dd.get("bild"))
        z["druck_gramm"] = dd.get("gramm")
        z["druck_filamente"] = dd.get("filamente") or []
        z["kamera"] = self.live is not None
        if p.get("kammer") is not None:
            z["kammer"] = p["kammer"]
        return z


# --------------------------------------------------------------------------
# Klipper / Moonraker
# --------------------------------------------------------------------------
class MoonrakerDrucker(AbfrageDrucker):
    TYP = "moonraker"
    STANDARD_PORT = 7125
    STATUS = {"standby": "IDLE", "printing": "RUNNING", "paused": "PAUSE", "complete": "FINISH",
              "cancelled": "FAILED", "error": "FAILED"}

    def __init__(self, cfg, log=print, sekunden=0.0):
        self._kamera_url = None          # (art, url) – art "mjpeg" oder "snapshot"
        self._kamera_geprueft = 0.0
        self._geschaetzt = {}            # Datei -> geschätzte Druckzeit aus den Metadaten
        super().__init__(cfg, log, sekunden)

    def kopf(self):
        k = {"Accept": "application/json"}
        if self.cfg.get("code"):
            k["X-Api-Key"] = self.cfg["code"]
        return k

    def abfragen(self):
        objekte = "print_stats&virtual_sdcard&display_status&extruder&heater_bed&fan&webhooks"
        d = (self.http(f"/printer/objects/query?{objekte}") or {}).get("result", {}).get("status", {})
        if not self._kamera_url and time.time() - self._kamera_geprueft > 600:
            self._kamera_suchen()
        ps, vs, ds = d.get("print_stats", {}), d.get("virtual_sdcard", {}), d.get("display_status", {})
        wh = d.get("webhooks", {})
        s = self._leerer_stand()
        st = self.STATUS.get(ps.get("state"), "IDLE")
        if wh.get("state") in ("shutdown", "error"):
            st = "FAILED"
            s["status_text"] = "Klipper: " + (wh.get("state_message") or wh.get("state"))[:80]
        prozent = _zahl(ds.get("progress"))
        if prozent is None or (prozent == 0 and _zahl(vs.get("progress"))):
            prozent = _zahl(vs.get("progress"))
        datei = ps.get("filename") or ""
        s.update(status=st, datei=_stamm(datei), datei_voll=datei,
                 prozent=round(prozent * 100) if prozent is not None and datei else None)
        info = ps.get("info") or {}
        s["schicht"] = int(_zahl(info.get("current_layer")) or 0)
        s["schichten"] = int(_zahl(info.get("total_layer")) or 0)
        # Restzeit: aus der geschätzten Druckzeit der Datei, sonst hochgerechnet
        dauer = _zahl(ps.get("print_duration")) or 0
        if st in ("RUNNING", "PAUSE") and datei:
            gesamt = self._geschaetzt.get(datei)
            if gesamt:
                s["rest_min"] = max(0, int((gesamt - dauer) / 60))
            elif prozent and prozent > 0.02:
                s["rest_min"] = max(0, int((dauer / prozent - dauer) / 60))
        ex, bett = d.get("extruder", {}), d.get("heater_bed", {})
        s.update(duese=_zahl(ex.get("temperature")), duese_ziel=_zahl(ex.get("target")),
                 bett=_zahl(bett.get("temperature")), bett_ziel=_zahl(bett.get("target")))
        lf = _zahl((d.get("fan") or {}).get("speed"))
        s["luefter"] = {"bauteil": round(lf * 100) if lf is not None else None}
        if st == "FAILED" and ps.get("message"):
            s["fehler_texte"] = [{"code": "Klipper", "text": str(ps["message"])[:200]}]
        return s

    def dateiinfo(self, name):
        m = (self.http("/server/files/metadata?filename=" + urllib.parse.quote(name)) or {}).get("result", {})
        if _zahl(m.get("estimated_time")):
            self._geschaetzt[name] = _zahl(m["estimated_time"])
        info = {}
        if _zahl(m.get("filament_weight_total")):
            info["gramm"] = round(_zahl(m["filament_weight_total"]), 1)
            if m.get("filament_type"):
                info["filamente"] = [{"typ": str(m["filament_type"]).split(";")[0], "gramm": info["gramm"]}]
        bilder = sorted((t for t in m.get("thumbnails") or [] if t.get("relative_path")), key=lambda t: -(t.get("width") or 0))
        if bilder:
            ordner = name.rsplit("/", 1)[0] + "/" if "/" in name else ""
            pfad = urllib.parse.quote(f"{ordner}{bilder[0]['relative_path']}")
            info["bild"] = self.http(f"/server/files/gcodes/{pfad}", roh=True)
        return info

    def _kamera_suchen(self):
        self._kamera_geprueft = time.time()
        try:
            kameras = (self.http("/server/webcams/list") or {}).get("result", {}).get("webcams", [])
        except Exception:
            return
        for k in kameras:
            if k.get("enabled") is False:
                continue
            for art, feld in (("mjpeg", "stream_url"), ("snapshot", "snapshot_url")):
                url = str(k.get(feld) or "")
                if not url or "webrtc" in url.lower():
                    continue
                if url.startswith("/"):
                    url = f"http://{self.host}{url}"     # die Kamera hängt meist am Webserver (Port 80), nicht an Moonraker
                elif not url.startswith("http"):
                    url = f"http://{self.host}/{url}"
                self._kamera_url = (art, url)
                oeffnen = (lambda cfg, u=url: mjpeg_oeffnen(u)) if art == "mjpeg" else (lambda cfg, u=url: schnappschuss_oeffnen(u))
                self.live = _dr.KameraLive(self.cfg, self.log, oeffnen=oeffnen)
                return


# --------------------------------------------------------------------------
# Prusa – PrusaLink (API v1)
# --------------------------------------------------------------------------
class PrusaLinkDrucker(AbfrageDrucker):
    TYP = "prusalink"
    STATUS = {"IDLE": "IDLE", "READY": "IDLE", "BUSY": "PREPARE", "PRINTING": "RUNNING", "PAUSED": "PAUSE",
              "FINISHED": "FINISH", "STOPPED": "FAILED", "ERROR": "FAILED", "ATTENTION": "PAUSE"}

    def __init__(self, cfg, log=print, sekunden=0.0):
        self._oeffner = None
        self._vorschau_ref = None
        super().__init__(cfg, log, sekunden)

    def oeffner(self):
        if self._oeffner is None:
            if self.cfg.get("benutzer") and self.cfg.get("code"):
                pw = urllib.request.HTTPPasswordMgrWithDefaultRealm()
                pw.add_password(None, self.basis_url(), self.cfg["benutzer"], self.cfg["code"])
                self._oeffner = urllib.request.build_opener(urllib.request.HTTPDigestAuthHandler(pw))
            else:
                self._oeffner = urllib.request.build_opener()
        return self._oeffner

    def kopf(self):
        k = {"Accept": "application/json"}
        if self.cfg.get("code"):
            k["X-Api-Key"] = self.cfg["code"]       # ältere PrusaLink-Versionen; Digest geht zusätzlich
        return k

    def abfragen(self):
        d = self.http("/api/v1/status") or {}
        pr, job = d.get("printer", {}), d.get("job") or {}
        s = self._leerer_stand()
        st = self.STATUS.get(str(pr.get("state") or "").upper(), "IDLE")
        s["status"] = st
        if str(pr.get("state")).upper() == "ATTENTION":
            s["status_text"] = "braucht Aufmerksamkeit"
            s["phase"] = "Bitte am Drucker nachsehen"
        s.update(duese=_zahl(pr.get("temp_nozzle")), duese_ziel=_zahl(pr.get("target_nozzle")),
                 bett=_zahl(pr.get("temp_bed")), bett_ziel=_zahl(pr.get("target_bed")))
        if _zahl(pr.get("fan_print")) is not None:
            s["luefter"] = {"bauteil": None}
        if job:
            prozent = _zahl(job.get("progress"))
            s["prozent"] = round(prozent) if prozent is not None else None
            rest = _zahl(job.get("time_remaining"))
            s["rest_min"] = int(rest / 60) if rest is not None and rest >= 0 else None
            name = ""
            if job.get("id") is not None:
                try:
                    j = self.http("/api/v1/job") or {}
                    f = j.get("file") or {}
                    name = f.get("display_name") or f.get("name") or ""
                    s["datei_voll"] = ((f.get("path") or "") + "/" + (f.get("name") or name)) if f.get("path") else name
                    self._vorschau_ref = (f.get("refs") or {}).get("thumbnail")
                except Exception:
                    pass
            s["datei"] = _stamm(name)
        return s

    def dateiinfo(self, name):
        ref = self._vorschau_ref
        if not ref:
            return {}
        bild = self.http(ref, roh=True, kopf=dict(self.kopf(), Accept="image/png,image/*"))
        return {"bild": bild} if bild[:4] in (b"\x89PNG", b"\xff\xd8\xff\xe0", b"\xff\xd8\xff\xe1", b"\xff\xd8\xff\xdb") else {}


# --------------------------------------------------------------------------
# OctoPrint
# --------------------------------------------------------------------------
class OctoPrintDrucker(AbfrageDrucker):
    TYP = "octoprint"

    def __init__(self, cfg, log=print, sekunden=0.0):
        self._kamera_geprueft = 0.0
        super().__init__(cfg, log, sekunden)

    def kopf(self):
        return {"Accept": "application/json", "X-Api-Key": self.cfg.get("code", "")}

    def abfragen(self):
        job = self.http("/api/job") or {}
        if self.live is None and time.time() - self._kamera_geprueft > 600:
            self._kamera_suchen()
        zustand = str(job.get("state") or "")
        s = self._leerer_stand()
        z = zustand.lower()
        if z.startswith("offline") or "error" in z and "printing" not in z:
            st = "OFFLINE" if z.startswith("offline") else "FAILED"
        elif z.startswith("printing") or z.startswith("starting"):
            st = "RUNNING" if z.startswith("printing") else "PREPARE"
        elif z.startswith("paus") or z.startswith("resuming"):
            st = "PAUSE"
        elif z.startswith("cancel"):
            st = "FAILED"
        elif z.startswith("finishing"):
            st = "RUNNING"
        else:
            st = "IDLE"
        if st == "OFFLINE":
            s["status"] = "IDLE"
            s["status_text"] = "OctoPrint läuft – Drucker nicht verbunden"
        else:
            s["status"] = st
        if st == "FAILED" and job.get("error"):
            s["fehler_texte"] = [{"code": "OctoPrint", "text": str(job["error"])[:200]}]
        prog, j = job.get("progress") or {}, job.get("job") or {}
        datei = (j.get("file") or {}).get("path") or (j.get("file") or {}).get("name") or ""
        if datei and st in ("RUNNING", "PAUSE", "PREPARE", "FAILED"):
            s["datei"], s["datei_voll"] = _stamm(datei), datei
            c = _zahl(prog.get("completion"))
            s["prozent"] = round(c) if c is not None else None
            rest = _zahl(prog.get("printTimeLeft"))
            s["rest_min"] = int(rest / 60) if rest is not None else None
        elif datei and self._alt_status in ("RUNNING", "PAUSE") and st == "IDLE" and _zahl(prog.get("completion")) == 100:
            s["status"], s["datei"], s["datei_voll"], s["prozent"] = "FINISH", _stamm(datei), datei, 100
        if st != "OFFLINE":
            try:
                t = (self.http("/api/printer?exclude=sd,state") or {}).get("temperature", {})
                s.update(duese=_zahl((t.get("tool0") or {}).get("actual")), duese_ziel=_zahl((t.get("tool0") or {}).get("target")),
                         bett=_zahl((t.get("bed") or {}).get("actual")), bett_ziel=_zahl((t.get("bed") or {}).get("target")))
                if t.get("chamber"):
                    s["kammer"] = _zahl(t["chamber"].get("actual"))
            except HttpFehler:
                pass                      # 409: Drucker nicht verbunden
        return s

    def dateiinfo(self, name):
        f = self.http("/api/files/local/" + urllib.parse.quote(name)) or {}
        info = {}
        vol = _zahl(((f.get("gcodeAnalysis") or {}).get("filament") or {}).get("tool0", {}).get("volume"))
        if vol:
            info["gramm"] = round(vol * 1.24, 1)       # Näherung über die Dichte von PLA
        if f.get("thumbnail"):
            ref = f["thumbnail"].split("?")[0]
            info["bild"] = self.http("/" + ref.lstrip("/"), roh=True)
        return info

    def _kamera_suchen(self):
        self._kamera_geprueft = time.time()
        try:
            web = (self.http("/api/settings") or {}).get("webcam") or {}
        except Exception:
            return
        url = str(web.get("streamUrl") or "")
        art = "mjpeg"
        if not url or "webrtc" in url or url.endswith(".m3u8"):
            url, art = str(web.get("snapshotUrl") or ""), "snapshot"
        if not url or (web.get("webcamEnabled") is False):
            return
        if url.startswith("/"):
            url = f"http://{self.host}{url}"
        elif not url.startswith("http"):
            return
        oeffnen = (lambda cfg, u=url: mjpeg_oeffnen(u)) if art == "mjpeg" else (lambda cfg, u=url: schnappschuss_oeffnen(u))
        self.live = _dr.KameraLive(self.cfg, self.log, oeffnen=oeffnen)


# --------------------------------------------------------------------------
# Elegoo SDCP (Centauri Carbon, Saturn/Mars) – WebSocket ohne Zusatzpakete
# --------------------------------------------------------------------------
class _WebSocket:
    def __init__(self, host, port, pfad="/websocket", timeout=10):
        self.s = socket.create_connection((host, port), timeout=timeout)
        schl = base64.b64encode(os.urandom(16)).decode()
        self.s.sendall((f"GET {pfad} HTTP/1.1\r\nHost: {host}:{port}\r\nUpgrade: websocket\r\nConnection: Upgrade\r\n"
                        f"Sec-WebSocket-Key: {schl}\r\nSec-WebSocket-Version: 13\r\n\r\n").encode())
        kopf = b""
        while b"\r\n\r\n" not in kopf:
            stueck = self.s.recv(4096)
            if not stueck:
                raise ConnectionError("WebSocket: keine Antwort")
            kopf += stueck
            if len(kopf) > 65536:
                raise ConnectionError("WebSocket: ungültige Antwort")
        kopf, _, self.rest = kopf.partition(b"\r\n\r\n")
        if b" 101 " not in kopf.split(b"\r\n", 1)[0]:
            raise ConnectionError("WebSocket abgelehnt: " + kopf.split(b"\r\n", 1)[0].decode("latin-1")[:80])
        erwartet = base64.b64encode(hashlib.sha1((schl + "258EAFA5-E914-47DA-95CA-C5AB0DC85B11").encode()).digest())
        if erwartet not in kopf:
            raise ConnectionError("WebSocket: falsche Bestätigung")
        self._senden_sperre = threading.Lock()

    def _genau(self, n):
        while len(self.rest) < n:
            stueck = self.s.recv(65536)
            if not stueck:
                raise ConnectionError("Verbindung getrennt")
            self.rest += stueck
        daten, self.rest = self.rest[:n], self.rest[n:]
        return daten

    def senden(self, text, opcode=1):
        daten = text.encode("utf-8") if isinstance(text, str) else text
        maske = os.urandom(4)
        n = len(daten)
        kopf = bytes([0x80 | opcode])
        if n < 126:
            kopf += bytes([0x80 | n])
        elif n < 65536:
            kopf += bytes([0x80 | 126]) + struct.pack("!H", n)
        else:
            kopf += bytes([0x80 | 127]) + struct.pack("!Q", n)
        with self._senden_sperre:
            self.s.sendall(kopf + maske + bytes(b ^ maske[i % 4] for i, b in enumerate(daten)))

    def lesen(self):
        """Nächste Textnachricht (Ping wird beantwortet). ConnectionError bei Close."""
        teile = b""
        while True:
            b1, b2 = self._genau(2)
            op, n = b1 & 0x0F, b2 & 0x7F
            if n == 126:
                n = struct.unpack("!H", self._genau(2))[0]
            elif n == 127:
                n = struct.unpack("!Q", self._genau(8))[0]
            if n > 16_000_000:
                raise ConnectionError("WebSocket: Nachricht zu groß")
            maske = self._genau(4) if b2 & 0x80 else None
            daten = self._genau(n)
            if maske:
                daten = bytes(b ^ maske[i % 4] for i, b in enumerate(daten))
            if op == 8:
                raise ConnectionError("Drucker hat die Verbindung geschlossen")
            if op == 9:
                self.senden(daten, opcode=10)
                continue
            if op in (0, 1, 2):
                teile += daten
                if b1 & 0x80:
                    return teile.decode("utf-8", "replace")

    def schliessen(self):
        try:
            self.s.close()
        except OSError:
            pass


def sdcp_suchen(ip, timeout=3):
    """Mainboard-ID eines SDCP-Druckers über UDP (Port 3000, „M99999“) erfragen."""
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.settimeout(timeout)
        s.sendto(b"M99999", (ip, 3000))
        daten, _ = s.recvfrom(65536)
        d = json.loads(daten.decode("utf-8", "replace"))
        info = d.get("Data", {}).get("Attributes") or d.get("Data") or {}
        return {"id": info.get("MainboardID") or d.get("Id") or "", "name": info.get("Name") or info.get("MachineName") or ""}
    finally:
        s.close()


class SdcpDrucker(AbfrageDrucker):
    """Elegoo: der Drucker schickt seinen Status selbst über den WebSocket; wir halten die Verbindung offen."""
    TYP = "sdcp"
    STANDARD_PORT = 3030
    # PrintInfo.Status (FDM-Erweiterungen der Centauri Carbon mit eingeschlossen)
    PAUSE = {5, 6, 17}
    ABBRUCH = {7, 8, 14}
    FERTIG = {9}
    VORBEREITUNG = {1, 2, 10, 15, 16, 18, 19, 20, 21}

    def __init__(self, cfg, log=print, sekunden=0.0):
        self._ws = None
        self._mainboard = cfg.get("seriennr") or ""
        self._roh = {}
        self._video_angefordert = 0.0
        self._video_url = None
        AbfrageDrucker.__init__(self, cfg, log, sekunden)
        self.live = _dr.KameraLive(cfg, log, oeffnen=self._kamera_oeffnen)

    def _anfrage(self, cmd, daten=None):
        if not self._ws:
            raise ValueError(f"{self.cfg['name']} ist nicht verbunden.")
        nachricht = {"Id": "", "Data": {"Cmd": cmd, "Data": daten or {}, "RequestID": os.urandom(16).hex(),
                                        "MainboardID": self._mainboard, "TimeStamp": int(time.time()), "From": 0},
                     "Topic": f"sdcp/request/{self._mainboard}"}
        self._ws.senden(json.dumps(nachricht))

    def _lauf(self):
        pause = 5
        while not self._stop.is_set():
            ws = None
            try:
                if not self._mainboard:
                    self._mainboard = sdcp_suchen(self.host).get("id", "")
                ws = _WebSocket(self.host, self.port)
                self._ws = ws
                self._anfrage(1)          # Eigenschaften
                self._anfrage(0)          # Status
                letzte_anfrage = time.time()
                ws.s.settimeout(5)
                while not self._stop.is_set():
                    if time.time() - letzte_anfrage > 20:
                        self._anfrage(0)
                        letzte_anfrage = time.time()
                    try:
                        text = ws.lesen()
                    except socket.timeout:
                        if time.time() - self.letzte_meldung > 90:
                            raise ConnectionError("Keine Meldungen mehr vom Drucker")
                        continue
                    self._verarbeiten(text)
            except Exception as ex:
                t = self._fehlertext(ex)
                if t != self.fehler:
                    self.log(f"Drucker {self.cfg['name']}: {t}")
                self.verbunden, self.fehler = False, t
            finally:
                self._ws = None
                if ws:
                    ws.schliessen()
            self._stop.wait(pause)
            pause = min(pause * 2, 60)

    def _verarbeiten(self, text):
        try:
            d = json.loads(text)
        except ValueError:
            return
        if not isinstance(d, dict):
            return
        if d.get("Status"):
            self._roh = dict(self._roh, **d["Status"])
            if not self._mainboard and d.get("MainboardID"):
                self._mainboard = d["MainboardID"]
            self._uebernehmen(self._umrechnen(self._roh))
            if not self.verbunden:
                self.log(f"Drucker {self.cfg['name']}: verbunden")
            self.verbunden, self.fehler = True, ""
        antwort = (d.get("Data") or {}).get("Data") if isinstance(d.get("Data"), dict) else None
        if isinstance(antwort, dict) and antwort.get("VideoUrl"):
            url = str(antwort["VideoUrl"])
            self._video_url = url if url.startswith("http") else "http://" + url

    def _umrechnen(self, r):
        s = self._leerer_stand()
        pi = r.get("PrintInfo") or {}
        jetzt = r.get("CurrentStatus") or []
        jetzt = jetzt if isinstance(jetzt, list) else [jetzt]
        code = int(_zahl(pi.get("Status")) or 0)
        if code in self.PAUSE:
            st = "PAUSE"
        elif code in self.ABBRUCH:
            st = "FAILED"
        elif code in self.FERTIG:
            st = "FINISH"
        elif 1 in jetzt or code:
            st = "PREPARE" if code in self.VORBEREITUNG else "RUNNING"
        else:
            st = "IDLE"
        s["status"] = st
        datei = pi.get("Filename") or ""
        if datei and st != "IDLE":
            s["datei"], s["datei_voll"] = _stamm(datei), datei
            p = _zahl(pi.get("Progress"))
            if p is None and _zahl(pi.get("TotalTicks")):
                p = 100 * (_zahl(pi.get("CurrentTicks")) or 0) / _zahl(pi["TotalTicks"])
            s["prozent"] = round(p) if p is not None else None
            gesamt, aktuell = _zahl(pi.get("TotalTicks")), _zahl(pi.get("CurrentTicks"))
            if gesamt and aktuell is not None:
                faktor = 1000 if gesamt > 10 * 86400 else 1         # Harzdrucker melden Millisekunden
                s["rest_min"] = max(0, int((gesamt - aktuell) / faktor / 60))
            s["schicht"] = int(_zahl(pi.get("CurrentLayer")) or 0)
            s["schichten"] = int(_zahl(pi.get("TotalLayer")) or 0)
        s.update(duese=_zahl(r.get("TempOfNozzle")), duese_ziel=_zahl(r.get("TempTargetNozzle")),
                 bett=_zahl(r.get("TempOfHotbed")), bett_ziel=_zahl(r.get("TempTargetHotbed")))
        if _zahl(r.get("TempOfBox")):
            s["kammer"] = _zahl(r.get("TempOfBox"))
        licht = (r.get("LightStatus") or {}).get("SecondLight")
        s["licht"] = None if licht is None else bool(licht)
        lf = r.get("CurrentFanSpeed") or {}
        if isinstance(lf, dict) and lf:
            s["luefter"] = {"bauteil": lf.get("ModelFan"), "hilfs": lf.get("AuxiliaryFan"), "gehaeuse": lf.get("BoxFan")}
        return s

    def abfragen(self):          # wird nicht benutzt – der Drucker meldet sich selbst
        return self.stand

    def licht(self, an):
        self._anfrage(403, {"LightStatus": {"SecondLight": 1 if an else 0}})
        with self._sperre:
            self.stand = dict(self.stand, licht=bool(an))
        return self.cfg["name"]

    def _kamera_oeffnen(self, cfg):
        if not self._video_url or time.time() - self._video_angefordert > 60:
            self._video_angefordert = time.time()
            self._anfrage(386, {"Enable": 1})
            for _ in range(30):
                if self._video_url:
                    break
                time.sleep(0.2)
        url = self._video_url or f"http://{self.host}:3031/video"
        return mjpeg_oeffnen(url)


TREIBER = {"moonraker": MoonrakerDrucker, "prusalink": PrusaLinkDrucker, "octoprint": OctoPrintDrucker, "sdcp": SdcpDrucker}
