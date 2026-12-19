# -*- coding: utf-8 -*-
"""Verbindung des Windows-Programms zum Raspberry-Pi-Server.

RemoteDB bietet dieselben Funktionen wie kern.DB, ruft sie aber auf dem Server auf.
Dadurch sehen PC und iPad immer dieselben Daten.
"""
import hashlib
import json
import os
import re
import socket
import ssl
import time
import urllib.error
import urllib.request
from pathlib import Path

import kern

KONFIG_DATEI = None


def konfig_pfad() -> Path:
    basis = Path(os.environ.get("APPDATA") or Path.home() / ".config") / kern.APP_NAME
    basis.mkdir(parents=True, exist_ok=True)
    return basis / "verbindung.json"


def lade_verbindung():
    p = konfig_pfad()
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
    return None


# ---------- Einzelplatz (ohne Raspberry Pi) ----------
# Das Setup legt einzelplatz.json an: {"python": "...pythonw.exe", "server": "...server.py", "daten": "...", "port": 8080,
# "im_netz": false}. Dann läuft der Server auf diesem PC; das Programm startet ihn bei Bedarf selbst.

def einzelplatz():
    p = konfig_pfad().with_name("einzelplatz.json")
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def ist_lokal(server):
    return host_von(server) in ("127.0.0.1", "localhost", "::1")


def einzelplatz_server_starten(cfg, warten=20):
    """Startet den Server dieses PCs, falls er nicht schon läuft. True, sobald er antwortet."""
    import subprocess
    import time
    adresse = f"http://127.0.0.1:{int(cfg.get('port', 8080))}"

    def laeuft():
        try:
            return bool(_anfrage(f"{adresse}/api/status", timeout=1.5).get("ok"))
        except Exception:
            return False
    if laeuft():
        return True
    befehl = [cfg["python"], cfg["server"], "--einzelplatz", "--daten", cfg["daten"], "--port", str(int(cfg.get("port", 8080)))]
    if cfg.get("im_netz"):
        befehl.append("--im-netz")
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
    subprocess.Popen(befehl, cwd=str(Path(cfg["server"]).parent), creationflags=flags, close_fds=True,
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    for _ in range(int(warten * 2)):
        time.sleep(0.5)
        if laeuft():
            return True
    return False


def speichere_verbindung(server, token, benutzer=""):
    konfig_pfad().write_text(json.dumps({"server": server, "token": token, "benutzer": benutzer}, indent=1), encoding="utf-8")


# ---------- schnelle Namensauflösung ----------
# Windows braucht für Namen wie „druckpi.local“ oft 1–2 Sekunden – bei JEDER Anfrage. Deshalb wird die Adresse einmal
# nachgeschlagen (IPv4 bevorzugt) und 10 Minuten gemerkt. Bei einem Verbindungsfehler wird neu nachgeschlagen.
_dns = {}
_getaddrinfo_original = socket.getaddrinfo


def _getaddrinfo_gemerkt(host, port, family=0, type=0, proto=0, flags=0):
    if not isinstance(host, str) or re.fullmatch(r"[\d.]+|[0-9a-fA-F:]+", host or ""):
        return _getaddrinfo_original(host, port, family, type, proto, flags)
    schluessel = (host, port, family, type, proto, flags)
    eintrag = _dns.get(schluessel)
    if eintrag and time.time() - eintrag[0] < 600:
        return eintrag[1]
    ergebnis = None
    if family in (0, socket.AF_UNSPEC):
        try:   # nur IPv4 fragen – das ist unter Windows bei .local-Namen deutlich schneller
            ergebnis = _getaddrinfo_original(host, port, socket.AF_INET, type, proto, flags)
        except socket.gaierror:
            ergebnis = None
    if not ergebnis:
        ergebnis = _getaddrinfo_original(host, port, family, type, proto, flags)
    _dns[schluessel] = (time.time(), ergebnis)
    return ergebnis


socket.getaddrinfo = _getaddrinfo_gemerkt


# ---------- verschlüsselte Verbindung ----------
# Der Pi hat eine eigene Zertifizierungsstelle (ca.crt). Sie wird beim ersten Verbinden geholt, der Fingerabdruck
# wird dem Benutzer zum Vergleich gezeigt und die Datei dann hier gespeichert. Danach werden nur noch Verbindungen
# akzeptiert, deren Zertifikat von genau dieser Stelle stammt.
HTTP_PORT, HTTPS_PORT = 8080, 8443


def ca_pfad() -> Path:
    return konfig_pfad().parent / "server-ca.crt"


_ssl = {}


def ssl_kontext():
    p = ca_pfad()
    if not p.exists():
        return None
    if "ctx" not in _ssl or _ssl.get("mtime") != p.stat().st_mtime:
        ctx = ssl.create_default_context(cafile=str(p))
        ctx.check_hostname = False   # Adresse kann IP, Name oder name.local sein – geprüft wird die Herkunft des Zertifikats
        _ssl.update(ctx=ctx, mtime=p.stat().st_mtime)
    return _ssl["ctx"]


def host_von(server):
    s = (server or "").strip().rstrip("/")
    s = re.sub(r"^https?://", "", s)
    return s.split("/")[0].rsplit(":", 1)[0] if re.search(r":\d+$", s.split("/")[0]) else s.split("/")[0]


def fingerabdruck(pem: str) -> str:
    der = ssl.PEM_cert_to_DER_cert(pem)
    h = hashlib.sha256(der).hexdigest().upper()
    return ":".join(h[i:i + 2] for i in range(0, len(h), 2))


def zertifikat_holen(server):
    """CA-Zertifikat vom Pi laden (unverschlüsselt, deshalb Fingerabdruck vergleichen). Gibt (pem, fingerabdruck) zurück."""
    host = host_von(server)
    try:
        with urllib.request.urlopen(f"http://{host}:{HTTP_PORT}/ca.crt", timeout=10) as res:
            pem = res.read().decode("ascii")
    except urllib.error.HTTPError:
        raise Verbindungsfehler("Der Server bietet noch keine Verschlüsselung an (bitte installieren.sh auf dem Pi erneut ausführen).")
    except (urllib.error.URLError, socket.timeout, TimeoutError, ConnectionError):
        raise Verbindungsfehler(f"Der Raspberry Pi ist nicht erreichbar (Adresse: {host}).")
    if "BEGIN CERTIFICATE" not in pem:
        raise Verbindungsfehler("Die Antwort des Servers ist kein Zertifikat.")
    return pem, fingerabdruck(pem)


def zertifikat_speichern(pem):
    ca_pfad().write_text(pem, encoding="ascii")
    _ssl.clear()   # neues Zertifikat sofort verwenden
    _ssl.clear()


def normalisiere(server):
    s = (server or "").strip().rstrip("/")
    if not s:
        raise ValueError("Bitte die Adresse des Raspberry Pi eingeben, z. B. druckpi.local")
    if not re.match(r"^https?://", s):
        s = ("https://" if ca_pfad().exists() else "http://") + s
    if not re.search(r":\d+$", s.split("//", 1)[1].split("/")[0]):
        s += f":{HTTPS_PORT}" if s.startswith("https") else f":{HTTP_PORT}"
    return s


class Verbindungsfehler(ConnectionError):
    pass


class ZertifikatFehler(Verbindungsfehler):
    """Das Zertifikat des Pi passt nicht zum gespeicherten – meist, weil der Pi neu eingerichtet wurde."""
    pass


class Anmeldefehler(PermissionError):
    pass


def _anfrage(url, daten=None, token=None, roh=False, timeout=15, rohdaten=None, typ="application/json", extra=None):
    kopf = {"Content-Type": typ, **(extra or {})}
    if token:
        kopf["Authorization"] = "Bearer " + token
    body = rohdaten if rohdaten is not None else (json.dumps(daten).encode("utf-8") if daten is not None else None)
    req = urllib.request.Request(url, data=body, headers=kopf, method="POST" if body is not None else "GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ssl_kontext() if url.startswith("https") else None) as res:
            inhalt = res.read()
            if roh == "kopf":
                return inhalt, res.headers
            return inhalt if roh else json.loads(inhalt.decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            meldung = json.loads(e.read().decode("utf-8")).get("fehler", "")
        except Exception:
            meldung = ""
        if e.code == 401 or (e.code == 403 and url.endswith("/api/login")):
            raise Anmeldefehler(meldung or "Anmeldung am Server fehlgeschlagen.")
        if e.code == 403:
            raise ValueError(meldung or "Dafür fehlt dir die Berechtigung.")
        if e.code == 429:
            raise Anmeldefehler(meldung or "Zu viele Fehlversuche. Bitte 5 Minuten warten.")
        if e.code in (400, 409):
            raise ValueError(meldung or "Ungültige Eingabe.")
        raise Verbindungsfehler(meldung or f"Der Server meldet einen Fehler ({e.code}).")
    except ssl.SSLError as e:
        raise ZertifikatFehler("Das Zertifikat des Servers passt nicht zum gespeicherten Zertifikat.\n\nWurde der Pi neu "
                                "eingerichtet? Dann neu anmelden – das Programm bietet an, "
                                f"das neue Zertifikat zu holen.\n({e.reason if hasattr(e, 'reason') else e})")
    except urllib.error.URLError as e:
        _dns.clear()   # vielleicht hat der Pi eine neue Adresse
        if isinstance(getattr(e, "reason", None), ssl.SSLError):
            raise ZertifikatFehler("Das Zertifikat des Servers passt nicht zum gespeicherten Zertifikat.\n\nWurde der Pi neu "
                                    "eingerichtet? Dann neu anmelden – das Programm bietet an, "
                                    "das neue Zertifikat zu holen.")
        raise Verbindungsfehler("Der Raspberry Pi ist nicht erreichbar.\n\nIst er eingeschaltet und bist du im "
                                f"Heimnetz?\n(Adresse: {url.split('/api')[0]})")
    except (socket.timeout, TimeoutError, ConnectionError, OverflowError) as e:     # 3.45: + OverflowError (IPv6)
        _dns.clear()
        raise Verbindungsfehler("Der Raspberry Pi ist nicht erreichbar.\n\nIst er eingeschaltet und bist du im "
                                f"Heimnetz?\n(Adresse: {url.split('/api')[0]})")


def anmelden(server, benutzer, passwort):
    server = normalisiere(server)
    if not (benutzer or "").strip():
        raise Anmeldefehler("Bitte den Benutzernamen eingeben.")
    d = _anfrage(server + "/api/login", {"benutzer": benutzer.strip(), "passwort": passwort})
    return server, d["token"], d.get("benutzer", {}).get("name", benutzer.strip())


class _KeineVerbindung:
    def close(self):
        pass


class RemoteDB:
    """Gleiche Schnittstelle wie kern.DB – nur über das Netzwerk."""

    def __init__(self, server, token):
        self.server, self.token = server, token
        self.pfad = server
        self.con = _KeineVerbindung()
        self.ist_neu = False

    def _rpc(self, methode, *args):
        return _anfrage(self.server + "/api/rpc", {"methode": methode, "args": list(args)}, self.token)["ergebnis"]

    def pruefen(self):
        self.info = self._rpc("ich")
        return self.info

    def ich(self):
        return self.info if getattr(self, "info", None) else self.pruefen()

    SCHREIBRECHTE = ("kunden", "angebote", "rechnungen", "zahlungen", "mahnungen", "versand", "material", "ausgaben", "briefe")
    RECHT_ALIAS = {"storno": "stornieren", "zahlung_loeschen": "zahlungen_loeschen", "anonymisieren": "datenschutz",
                   "auskunft": "datenschutz", "import": "datenverwaltung"}

    def kann(self, was):
        """Rechte (nur für die Anzeige – der Server prüft jede Änderung selbst). Ab 3.23 Einzelrechte vom Server."""
        i = self.ich()
        rolle = i["rolle"]
        if rolle == "Inhaber":
            return True
        rechte = i.get("rechte")
        if isinstance(rechte, list):
            if was == "schreiben":
                return any(r in rechte for r in self.SCHREIBRECHTE)
            return self.RECHT_ALIAS.get(was, was) in rechte
        if was == "schreiben":
            return rolle == "Mitarbeiter"
        if was in ("protokoll", "doku"):
            return rolle == "Nur ansehen"
        return False

    # Weitere Server-Funktionen mit gleichem Namen wie in kern.DB (Angebote, Zahlungen, Mahnungen, Material, Datenschutz)
    DURCHREICHEN = {"anfragen", "anfrage", "anfrage_status", "anfrage_zu_angebot", "website_status", "website_abrufen", "auswertung", "auftrag_drucker", "auftrag_verschieben", "warteschlange", "onedrive_sicherungen", "zahlungen", "zahlung_erfassen", "zahlung_loeschen", "stornieren", "mahnungen", "mahnung", "mahnung_erstellen",
                    "mahnung_versendet", "angebote", "angebot", "angebot_positionen", "naechste_angebotsnr", "speichere_angebot",
                    "setze_angebot_status", "loesche_angebot", "angebot_in_rechnung", "materialbuchungen", "materialbuchung",
                    "bestand_korrigieren", "materialkauf", "kunde_loeschbar", "kunde_anonymisieren", "konstanten",
                    "systemstatus", "mail_texte_beleg", "mail_absender", "importieren", "stand",
                    "drucker_liste", "drucker_speichern", "drucker_status",
                    "neu_beginnen", "dhl_daten", "versand_daten", "versand_speichern", "versand_etikett_entfernen",
                    "briefe", "brief", "briefvorlagen", "naechste_briefnr", "kunde_anschrift", "speichere_brief", "loesche_brief",
                    "brief_versendet", "speichere_briefvorlage", "loesche_briefvorlage", "versandarten", "speichere_versandart",
                    "loesche_versandart", "rechte_liste", "kontoauszug_einlesen", "kontoauszug_offen", "kontoauszug_buchen",
                    "euer_daten", "widerruf_arten",
                    # 3.27
                    "einkaufsliste", "material_bestellt", "wareneingang", "auftragstafel", "auftrag_stufe", "als_angebot_kopieren",
                    "auftragsdateien", "auftragsdatei_loeschen", "auftragsdatei_website", "website_fotos", "absage_text", "lagerartikel", "lagerartikel_eins", "lagerbuchungen", "naechste_artnr",
                    "speichere_lagerartikel", "loesche_lagerartikel", "lager_zugang", "lager_korrektur", "wartung_uebersicht",
                    "wartung_erledigt", "speichere_wartung", "loesche_wartung", "druckerstunden_setzen",
                    # 3.28
                    "fahrten", "fahrt", "fahrtziele", "fahrt_vorschlaege", "fahrt_kunde_info", "fahrtenbuch_daten",
                    "speichere_fahrt", "loesche_fahrt", "speichere_fahrtziel", "loesche_fahrtziel", "fahrt_vorschlag_ignorieren",
                    "drucker_licht",
                    # 3.38
                    "arbeitszeiten", "auftrag_auswertung", "arbeitszeit_jahr", "ku_pruefung", "arbeitszeit_speichern",
                    "arbeitszeit_loeschen", "ntfy_test", "sicherung_pruefen"}

    def __getattr__(self, name):
        if name in RemoteDB.DURCHREICHEN:
            return lambda *args: self._rpc(name, *args)
        raise AttributeError(name)

    # Lesen
    def einstellungen(self): return self._rpc("einstellungen")
    def kunden(self): return self._rpc("kunden")
    def kunde(self, kid): return self._rpc("kunde", kid)
    def materialien(self): return self._rpc("materialien")
    def material(self, mid): return self._rpc("material", mid) if mid else None
    def rechnungen(self, status=None, suche=""): return self._rpc("rechnungen", status, suche)
    def rechnung(self, rid): return self._rpc("rechnung", rid)
    def positionen(self, rid): return self._rpc("positionen", rid)
    def statistik(self): return self._rpc("statistik")
    def naechste_nr(self, tabelle, feld, prefix): return self._rpc("naechste_nr", tabelle, feld, prefix)
    def naechste_rechnungsnr(self, jahr=None): return self._rpc("naechste_rechnungsnr", jahr)

    def kalkuliere(self, material_id, gramm, std):
        # lokal rechnen (schnell bei jeder Eingabe), gleiche Formel wie auf dem Server
        e = self._cache_e()
        m = self.material(material_id) if material_id else None
        preis_g = m["preis_g"] if m else 0.0
        return kern.runde((gramm * preis_g + std * kern.zahl(e["maschinensatz"])) * (1 + kern.zahl(e["aufschlag"]) / 100))

    def _cache_e(self):
        import time
        if not getattr(self, "_e", None) or time.time() - self._e_zeit > 20:
            self._e, self._e_zeit = self.einstellungen(), time.time()
        return self._e

    # Schreiben
    def speichere_einstellungen(self, werte):
        self._e = None
        return self._rpc("speichere_einstellungen", werte)

    def speichere_kunde(self, d, kid=None): return self._rpc("speichere_kunde", d, kid)
    def loesche_kunde(self, kid): return self._rpc("loesche_kunde", kid)
    def speichere_material(self, d, mid=None): return self._rpc("speichere_material", d, mid)
    def spulen_nachkaufen(self, mid, anzahl): return self._rpc("spulen_nachkaufen", mid, anzahl)
    def loesche_material(self, mid): return self._rpc("loesche_material", mid)
    def speichere_rechnung(self, kopf, positionen, rid=None): return self._rpc("speichere_rechnung", kopf, positionen, rid)
    def setze_status(self, rid, status): return self._rpc("setze_status", rid, status)
    def loesche_rechnung(self, rid): return self._rpc("loesche_rechnung", rid)

    # Ausgaben, Übersicht, Protokoll, Benutzer
    def kategorien(self): return self._rpc("kategorien")
    def jahre(self): return self._rpc("jahre")
    def ausgaben(self, jahr=None, suche=""): return self._rpc("ausgaben", jahr, suche)
    def ausgabe(self, aid): return self._rpc("ausgabe", aid)
    def speichere_ausgabe(self, d, aid=None): return self._rpc("speichere_ausgabe", d, aid)
    def loesche_ausgabe(self, aid): return self._rpc("loesche_ausgabe", aid)
    def bericht_daten(self, jahr): return self._rpc("bericht_daten", jahr)
    def protokoll(self, suche="", anzahl=200, ab=0): return self._rpc("protokoll", suche, anzahl, ab)
    def benutzer_liste(self): return self._rpc("benutzer_liste")
    def benutzer_speichern(self, d, bid=None): return self._rpc("benutzer_speichern", d, bid)

    def passwort_aendern(self, alt, neu):
        d = self._rpc("passwort_aendern", alt, neu)
        self.token = d["token"]
        speichere_verbindung(self.server, self.token, self.ich()["name"])

    def beleg_hochladen(self, aid, pfad):
        pfad = Path(pfad)
        typen = {".pdf": "application/pdf", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png",
                 ".heic": "image/heic", ".xml": "application/xml"}
        typ = typen.get(pfad.suffix.lower())
        if not typ:
            raise ValueError("Bitte ein Foto (JPG, PNG, HEIC), eine PDF-Datei oder eine E-Rechnung (XML) wählen.")
        if pfad.stat().st_size > 20_000_000:
            raise ValueError("Die Datei ist größer als 20 MB.")
        return _anfrage(f"{self.server}/api/beleg/{int(aid)}", token=self.token, rohdaten=pfad.read_bytes(), typ=typ, timeout=120)

    def versand_etikett_hochladen(self, rid, pfad, dienst, ausschnitt="auto"):
        """Paketschein (PDF/PNG/JPG vom Paketdienst) zur Rechnung legen – er kommt aufs A4-Versandblatt."""
        import urllib.parse
        pfad = Path(pfad)
        typ = {".pdf": "application/pdf", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg"}.get(pfad.suffix.lower())
        if not typ:
            raise ValueError("Bitte den Paketschein als PDF-Datei (oder als PNG/JPG-Bild) wählen.")
        if pfad.stat().st_size > 15_000_000:
            raise ValueError("Die Datei ist größer als 15 MB.")
        q = urllib.parse.urlencode({"dienst": dienst, "ausschnitt": ausschnitt})
        return _anfrage(f"{self.server}/api/versand_etikett/{int(rid)}?{q}", token=self.token, rohdaten=pfad.read_bytes(),
                        typ=typ, timeout=120)

    def auftragsdatei_hochladen(self, art, bid, pfad):
        """3.27: Foto/Druckdatei zu Angebot oder Rechnung ablegen."""
        import mimetypes
        import urllib.parse
        pfad = Path(pfad)
        if pfad.stat().st_size > 200_000_000:
            raise ValueError("Die Datei ist größer als 200 MB.")
        typ = mimetypes.guess_type(pfad.name)[0] or "application/octet-stream"
        q = urllib.parse.urlencode({"name": pfad.name})
        return _anfrage(f"{self.server}/api/auftragsdatei/{art}/{int(bid)}?{q}", token=self.token, rohdaten=pfad.read_bytes(),
                        typ=typ, timeout=600)

    def auftragsdatei_holen(self, fid, name) -> Path:
        daten = _anfrage(f"{self.server}/api/auftragsdatei/{int(fid)}", token=self.token, roh=True, timeout=600)
        ziel = kern.daten_ordner() / "Auftragsdateien-Ansicht"
        ziel.mkdir(parents=True, exist_ok=True)
        sicher = "".join(c if c.isalnum() or c in "._- " else "_" for c in name)[:100] or f"Datei_{fid}"
        datei = ziel / f"{int(fid)}_{sicher}"
        datei.write_bytes(daten)
        return datei

    def beleg_holen(self, aid) -> Path:
        a = self.ausgabe(aid)
        daten = _anfrage(f"{self.server}/api/beleg/{int(aid)}", token=self.token, roh=True, timeout=60)
        endung = Path(a["beleg_datei"] or "beleg.pdf").suffix or ".pdf"
        if endung.lower() == ".xml" and daten.lstrip()[:15].lower().startswith(b"<!doctype html"):
            endung = ".html"   # E-Rechnung: der Pi liefert eine lesbare Ansicht
        ziel = kern.daten_ordner() / "Belege-Ansicht"
        ziel.mkdir(parents=True, exist_ok=True)
        datei = ziel / f"Beleg_{a['datum']}_{int(aid)}{endung}"
        datei.write_bytes(daten)
        return datei

    def bericht_pdf(self, jahr) -> Path:
        daten = _anfrage(f"{self.server}/api/bericht/{int(jahr)}.pdf", token=self.token, roh=True, timeout=120)
        ziel = kern.daten_ordner() / "Umsatzuebersichten"
        ziel.mkdir(parents=True, exist_ok=True)
        datei = ziel / f"Umsatzuebersicht_{int(jahr)}.pdf"
        try:
            datei.write_bytes(daten)
        except PermissionError:
            raise ValueError(f"{datei.name} ist noch geöffnet. Bitte schließen und erneut versuchen.")
        return datei

    def euer_pdf(self, jahr) -> Path:
        daten = _anfrage(f"{self.server}/api/euer/{int(jahr)}.pdf", token=self.token, roh=True, timeout=120)
        ziel = kern.daten_ordner() / "Umsatzuebersichten"
        ziel.mkdir(parents=True, exist_ok=True)
        datei = ziel / f"Anlage_EUER_{int(jahr)}.pdf"
        try:
            datei.write_bytes(daten)
        except PermissionError:
            raise ValueError(f"{datei.name} ist noch geöffnet. Bitte schließen und erneut versuchen.")
        return datei

    def drucker_bild(self, nr, art="kamera") -> Path:
        """3.32: Kamerabild (JPEG) bzw. Vorschaubild des Drucks (PNG) holen und als Datei ablegen."""
        datei_name = "kamera.jpg" if art == "kamera" else "vorschau.png"
        daten = _anfrage(f"{self.server}/api/drucker/{int(nr)}/{datei_name}", token=self.token, roh=True, timeout=30)
        ziel = kern.daten_ordner() / "Druckerbilder"
        ziel.mkdir(parents=True, exist_ok=True)
        datei = ziel / f"drucker{int(nr) + 1}_{datei_name}"
        try:
            datei.write_bytes(daten)
        except PermissionError:
            datei = ziel / f"drucker{int(nr) + 1}_{int(time.time())}_{datei_name}"
            datei.write_bytes(daten)
        return datei

    # ---- 3.43: Anfragen von der Website ----
    def anfrage_datei(self, qid, name) -> Path:
        daten = _anfrage(f"{self.server}/api/anfragedatei/{int(qid)}", token=self.token, roh=True, timeout=120)
        ziel = kern.daten_ordner() / "Anfragen"
        ziel.mkdir(parents=True, exist_ok=True)
        datei = ziel / f"{int(qid)}_{Path(name).name}"
        datei.write_bytes(daten)
        return datei

    def website_konfig(self) -> bytes:
        return _anfrage(f"{self.server}/api/website-konfig.php", token=self.token, roh=True, timeout=30)

    def steuerberater_zip(self, jahr) -> Path:
        """3.38: Paket für die Steuerberatung (DATEV, Liste, EÜR, Fahrtenbuch, Rechnungen, Belege)."""
        daten = _anfrage(f"{self.server}/api/steuerberater/{int(jahr)}.zip", token=self.token, roh=True, timeout=300)
        ziel = kern.daten_ordner() / "Umsatzuebersichten"
        ziel.mkdir(parents=True, exist_ok=True)
        datei = ziel / f"Steuerberater_{int(jahr)}.zip"
        try:
            datei.write_bytes(daten)
        except PermissionError:
            raise ValueError(f"{datei.name} ist noch geöffnet. Bitte schließen und erneut versuchen.")
        return datei

    def fahrtenbuch_pdf(self, jahr) -> Path:
        daten = _anfrage(f"{self.server}/api/fahrtenbuch/{int(jahr)}.pdf", token=self.token, roh=True, timeout=120)
        ziel = kern.daten_ordner() / "Umsatzuebersichten"
        ziel.mkdir(parents=True, exist_ok=True)
        datei = ziel / f"Fahrtenbuch_{int(jahr)}.pdf"
        try:
            datei.write_bytes(daten)
        except PermissionError:
            raise ValueError(f"{datei.name} ist noch geöffnet. Bitte schließen und erneut versuchen.")
        return datei

    def bericht_csv(self, jahr, ziel) -> Path:
        daten = _anfrage(f"{self.server}/api/bericht/{int(jahr)}.csv", token=self.token, roh=True, timeout=120)
        Path(ziel).write_bytes(daten)
        return Path(ziel)

    # Dateien
    def _speichern(self, ziel: Path, daten: bytes) -> Path:
        ziel.parent.mkdir(parents=True, exist_ok=True)
        try:
            ziel.write_bytes(daten)
        except PermissionError:
            raise ValueError(f"Die Datei {ziel.name} ist noch geöffnet. Bitte schließen und erneut versuchen.")
        return ziel

    @staticmethod
    def _dateiname(kopf, ersatz):
        m = re.search(r'filename="?([^";]+)"?', kopf.get("Content-Disposition") or "")
        name = m.group(1) if m else ersatz
        return re.sub(r'[\\/:*?"<>|]', "_", name)

    def dokument(self, art, bid) -> Path:
        """Rechnung, Angebot, Stornorechnung oder Mahnung als PDF holen (bei verschickten Belegen die archivierte Fassung)
        und im lokalen Ordner (Jahr/Monat) ablegen. art: rechnung | angebot | storno | mahnung"""
        daten, kopf = _anfrage(f"{self.server}/api/dokument/{art}/{int(bid)}", token=self.token, roh="kopf", timeout=90)
        if art in ("versand", "umschlag"):
            ziel = kern.daten_ordner() / "Dokumente" / "Versand" / self._dateiname(kopf, f"{art.capitalize()}_{bid}.pdf")
            return self._speichern(ziel, daten)
        if art == "quittung":     # 3.54
            ziel = kern.daten_ordner() / "Dokumente" / "Quittungen" / self._dateiname(kopf, f"Quittung_{bid}.pdf")
            return self._speichern(ziel, daten)
        if art == "brief":
            datum = self.brief(bid)["datum"]
        elif art == "angebot":
            datum = self.angebot(bid)["datum"]
        elif art == "mahnung":
            datum = self.mahnung(bid)["datum"]
        else:
            r = self.rechnung(bid)
            datum = (r.get("storno_am") or r["datum"]) if art == "storno" else r["datum"]
        ziel = kern.monatsordner(kern.pdf_ordner(self.einstellungen()), datum) / self._dateiname(kopf, f"{art}_{bid}.pdf")
        return self._speichern(ziel, daten)

    def erechnung(self, rid, storno=False) -> Path:
        daten, kopf = _anfrage(f"{self.server}/api/erechnung/{'storno/' if storno else ''}{int(rid)}.xml", token=self.token,
                               roh="kopf", timeout=60)
        r = self.rechnung(rid)
        ziel = kern.monatsordner(kern.pdf_ordner(self.einstellungen()), r["datum"]) / self._dateiname(kopf, f"XRechnung_{r['nr']}.xml")
        return self._speichern(ziel, daten)

    def server_beenden(self):
        """Einzelplatz: Server anhalten (für das Zurückholen einer Sicherung)."""
        return _anfrage(f"{self.server}/api/server_beenden", {}, token=self.token, timeout=8)

    # ---- Selbst-Update ----
    def server_status(self) -> dict:
        return _anfrage(f"{self.server}/api/status", timeout=8)

    def update_hochladen(self, pfad, passwort) -> dict:
        import base64
        daten = Path(pfad).read_bytes()
        return _anfrage(f"{self.server}/api/update_hochladen", token=self.token, rohdaten=daten, typ="application/zip",
                        extra={"X-Passwort": base64.b64encode(passwort.encode("utf-8")).decode("ascii")}, timeout=300)

    # ---- 3.39: Sicherung einspielen ----
    def wh_vorbereiten(self, quelle, datei="", pfad=None) -> dict:
        import urllib.parse as up
        daten = Path(pfad).read_bytes() if pfad else b""
        q = up.urlencode({"schritt": "vorbereiten", "quelle": quelle, "datei": datei or (Path(pfad).name if pfad else "")})
        return _anfrage(f"{self.server}/api/wiederherstellen?{q}", token=self.token, rohdaten=daten,
                        typ="application/octet-stream", timeout=900)

    def wh_einspielen(self, wid, passwort, dateien=True) -> dict:
        import base64
        import urllib.parse as up
        q = up.urlencode({"schritt": "einspielen", "id": wid, "dateien": "1" if dateien else "0"})
        return _anfrage(f"{self.server}/api/wiederherstellen?{q}", token=self.token, rohdaten=b"", typ="application/octet-stream",
                        extra={"X-Passwort": base64.b64encode(passwort.encode("utf-8")).decode("ascii")}, timeout=300)

    def update_status(self) -> dict:
        return _anfrage(f"{self.server}/api/update_status", token=self.token, timeout=8)

    def windows_update_laden(self, ordner) -> Path:
        """Windows-Programm vom Pi holen und in <ordner> auspacken; gibt den Pfad zu installieren.ps1 zurück."""
        import io, zipfile
        daten = _anfrage(f"{self.server}/api/update/windows.zip", token=self.token, roh=True, timeout=300)
        ordner = Path(ordner)
        with zipfile.ZipFile(io.BytesIO(daten)) as z:
            for i in z.infolist():
                n = i.filename.replace("\\", "/")
                if n.startswith("/") or ".." in n.split("/"):
                    raise ValueError("Das Windows-Paket vom Pi ist ungültig.")
            z.extractall(ordner)
        ps = next(ordner.rglob("setup/installieren.ps1"), None)
        if not ps:
            raise ValueError("Im Windows-Paket vom Pi fehlt das Installationsprogramm.")
        return ps

    def dhl_adressbuch(self) -> Path:
        daten = _anfrage(f"{self.server}/api/dhl_adressbuch.csv", token=self.token, roh=True, timeout=60)
        return self._speichern(kern.daten_ordner() / "Dokumente" / "DHL-Adressbuch.csv", daten)

    def verfahrensdoku(self) -> Path:
        daten = _anfrage(f"{self.server}/api/verfahrensdoku.pdf", token=self.token, roh=True, timeout=120)
        return self._speichern(kern.daten_ordner() / "Dokumente" / "Verfahrensdokumentation.pdf", daten)

    def auskunft(self, kid) -> Path:
        daten, kopf = _anfrage(f"{self.server}/api/auskunft/{int(kid)}.pdf", token=self.token, roh="kopf", timeout=120)
        return self._speichern(kern.daten_ordner() / "Dokumente" / self._dateiname(kopf, f"Datenauskunft_{kid}.pdf"), daten)

    def pdf(self, rid) -> Path:
        """Rechnung als PDF vom Server holen und im lokalen Rechnungsordner ablegen."""
        r = self.rechnung(rid)
        daten = _anfrage(f"{self.server}/api/pdf/{int(rid)}", token=self.token, roh=True, timeout=60)
        ziel = kern.monatsordner(kern.pdf_ordner(self.einstellungen()), r["datum"]) / kern.pdf_dateiname(r["nr"])
        try:
            ziel.write_bytes(daten)
        except PermissionError:
            raise ValueError(f"Die Datei {ziel.name} ist noch geöffnet. Bitte das PDF schließen und erneut versuchen.")
        return ziel

    def sicherung(self, ziel_ordner=None, behalten=None):
        import datetime as dt
        daten = _anfrage(f"{self.server}/api/sicherung", token=self.token, roh=True, timeout=120)
        ziel_ordner = Path(ziel_ordner) if ziel_ordner else kern.daten_ordner() / "Sicherungen"
        ziel_ordner.mkdir(parents=True, exist_ok=True)
        ziel = ziel_ordner / f"druckverwaltung_{dt.datetime.now():%Y-%m-%d_%H-%M}.db"
        ziel.write_bytes(daten)
        return ziel
