# -*- coding: utf-8 -*-
"""3D-Druck-Verwaltung – Server für den Raspberry Pi.

Stellt die Web-App (für iPad und Browser) und eine Schnittstelle für das
Windows-Programm bereit. Alle Daten liegen in einer SQLite-Datenbank auf dem Pi.
Benötigt nur Python 3 und reportlab (apt: python3-reportlab).

Ab Version 2.1: Benutzerkonten mit Rollen und Änderungsprotokoll.

Start:  DRUCKVERWALTUNG_DATEN=/pfad/zu/daten python3 server.py [--port 8080]
"""
import argparse
import datetime as dt
import hashlib
import hmac
import json
import os
import re
import urllib.parse
import secrets
import sqlite3
import sys
import tempfile
import threading
import time
import traceback
from http import cookies
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

HIER = Path(__file__).resolve().parent
sys.path.insert(0, str(HIER))
import kern  # noqa: E402
import belege_pdf  # noqa: E402
import erechnung  # noqa: E402
import doku  # noqa: E402
import drucker  # noqa: E402

VERSION = "3.16"
WEB = HIER / "web"
MIME = {".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".mjs": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8",
        ".png": "image/png", ".webmanifest": "application/manifest+json", ".ico": "image/x-icon", ".svg": "image/svg+xml"}

# Methoden der Datenbank, die Web-App und Windows-Programm aufrufen dürfen
LESEND = {"einstellungen", "kunden", "kunde", "naechste_nr", "materialien", "material", "kalkuliere", "rechnungen",
          "rechnung", "positionen", "naechste_rechnungsnr", "statistik", "ausgaben", "ausgabe", "jahre", "bericht_daten",
          "kategorien", "zahlungen", "mahnungen", "mahnung", "angebote", "angebot", "angebot_positionen", "naechste_angebotsnr",
          "materialbuchungen", "kunde_loeschbar", "dhl_daten", "versand_daten"}
SCHREIBEND = {"speichere_einstellungen", "speichere_kunde", "loesche_kunde", "speichere_material", "spulen_nachkaufen",
              "loesche_material", "speichere_rechnung", "setze_status", "loesche_rechnung", "speichere_ausgabe",
              "loesche_ausgabe", "zahlung_erfassen", "zahlung_loeschen", "stornieren", "mahnung_erstellen", "mahnung_versendet",
              "speichere_angebot", "setze_angebot_status", "loesche_angebot", "angebot_in_rechnung", "materialbuchung",
              "bestand_korrigieren", "materialkauf", "kunde_anonymisieren", "importieren", "versand_speichern",
              "versand_etikett_entfernen"}
NUR_INHABER = {"speichere_einstellungen", "stornieren", "zahlung_loeschen", "kunde_anonymisieren", "importieren", "neu_beginnen"}
ROLLEN = ["Inhaber", "Mitarbeiter", "Nur ansehen"]
schreib_sperre = threading.Lock()


def darf(rolle, methode, args=()):
    """Rechte je Rolle – wird bei JEDER Anfrage auf dem Server geprüft."""
    if methode in LESEND or methode in ("ich", "mail_texte", "mail_texte_beleg", "letzte_sicherung", "passwort_aendern",
                                         "konstanten", "systemstatus", "stand", "drucker_status"):
        return True
    if rolle == "Inhaber":
        return True
    if rolle == "Nur ansehen":
        return methode == "protokoll"
    if rolle == "Mitarbeiter":
        if methode in NUR_INHABER or methode.startswith("benutzer") or methode == "protokoll":
            return False
        if methode == "setze_status" and len(args) > 1 and args[1] == "Storniert":
            return False
        return methode in SCHREIBEND
    return False


# --------------------------------------------------------------------------
# Konfiguration, Passwörter, Anmeldung
# --------------------------------------------------------------------------
def konfig_pfad():
    return kern.daten_ordner() / "server.json"


def lade_konfig():
    p = konfig_pfad()
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))
    return {}


def speichere_konfig(k):
    p = konfig_pfad()
    p.write_text(json.dumps(k, indent=1), encoding="utf-8")
    try:
        os.chmod(p, 0o600)
    except OSError:
        pass


def geheimnis():
    k = lade_konfig()
    if not k.get("geheim"):
        k["geheim"] = secrets.token_hex(32)
        speichere_konfig(k)
    return bytes.fromhex(k["geheim"])


def pw_hash(pw, salz=None):
    salz = salz or secrets.token_hex(16)
    return salz, hashlib.pbkdf2_hmac("sha256", pw.encode(), bytes.fromhex(salz), 200_000).hex()


def pw_pruefen(benutzer, pw):
    if not benutzer or not benutzer["hash"]:
        pw_hash(pw)  # gleiche Rechenzeit, damit man nicht erraten kann, ob es den Namen gibt
        return False
    return hmac.compare_digest(pw_hash(pw, benutzer["salz"])[1], benutzer["hash"])


def token_fuer(b):
    roh = f"{b['id']}.{b['version']}"
    return roh + "." + hmac.new(geheimnis(), roh.encode(), "sha256").hexdigest()


def pruefe_passwortregeln(pw):
    if len(pw) < 8:
        raise ValueError("Das Passwort muss mindestens 8 Zeichen lang sein.")


def pruefe_name(name):
    if not re.fullmatch(r"[A-Za-z0-9._-]{2,30}", name or ""):
        raise ValueError("Benutzername: 2–30 Zeichen, nur Buchstaben (ohne Umlaute), Ziffern, Punkt, - und _.")


def migration_benutzer():
    """Bis Version 2.0 gab es ein gemeinsames Passwort: daraus wird das erste Inhaber-Konto „inhaber“."""
    db = kern.oeffne_db(init=True)
    try:
        if db.con.execute("SELECT COUNT(*) FROM benutzer").fetchone()[0]:
            return False
        k = lade_konfig()
        if not k.get("hash"):
            return False
        with db.con:
            db.con.execute("INSERT INTO benutzer (name, anzeigename, rolle, salz, hash, erstellt) VALUES (?,?,?,?,?,?)",
                           ("inhaber", "Inhaber", "Inhaber", k["salz"], k["hash"], dt.datetime.now().isoformat(timespec="seconds")))
            schreibe_protokoll(db.con, "System", "Benutzer angelegt", "inhaber",
                               "Aus dem bisherigen gemeinsamen Passwort übernommen (Rolle Inhaber)")
        k.pop("hash", None)
        k.pop("salz", None)
        speichere_konfig(k)
        return True
    finally:
        db.con.close()


def hat_benutzer():
    db = kern.oeffne_db(init=True)
    try:
        return db.con.execute("SELECT COUNT(*) FROM benutzer WHERE aktiv=1 AND rolle='Inhaber'").fetchone()[0] > 0
    finally:
        db.con.close()


# Bremse gegen Passwort-Raten
fehlversuche = {}


def zu_viele_versuche(ip):
    t, n = fehlversuche.get(ip, (0, 0))
    return n >= 8 and time.time() - t < 300


def fehlversuch(ip):
    t, n = fehlversuche.get(ip, (0, 0))
    if time.time() - t > 300:
        n = 0
    fehlversuche[ip] = (time.time(), n + 1)


# --------------------------------------------------------------------------
# Änderungsprotokoll
# --------------------------------------------------------------------------
def schreibe_protokoll(con, benutzer, aktion, objekt="", details=""):
    con.execute("INSERT INTO protokoll (zeit, benutzer, aktion, objekt, details) VALUES (?,?,?,?,?)",
                (dt.datetime.now().isoformat(timespec="seconds"), benutzer, aktion, objekt, details))


FELDNAMEN = {"kdnr": "Kunden-Nr.", "name": "Name", "ansprechpartner": "Ansprechpartner", "strasse": "Straße", "plz": "PLZ",
             "ort": "Ort", "email": "E-Mail", "telefon": "Telefon", "notiz": "Notiz", "matnr": "Material-Nr.",
             "bezeichnung": "Bezeichnung", "typ": "Typ", "hersteller": "Hersteller", "farbe": "Farbe",
             "spulengewicht": "Spulengewicht", "spulenpreis": "Spulenpreis", "spulen_gekauft": "Gekaufte Spulen",
             "mindestbestand": "Mindestbestand", "firma": "Firmenname", "inhaber": "Inhaber/in", "plz_ort": "PLZ/Ort",
             "web": "Website", "steuernr": "Steuernummer", "bank": "Bank", "iban": "IBAN", "bic": "BIC",
             "ku": "Kleinunternehmer", "ust_satz": "USt-Satz", "zahlungsziel": "Zahlungsziel", "maschinensatz": "Maschinensatz",
             "aufschlag": "Aufschlag", "mail_betreff": "Mail-Betreff", "mail_text": "Mail-Text", "einleitung": "Einleitungssatz",
             "schluss": "Schlusssatz", "pdf_ordner": "PDF-Ordner", "datum": "Datum", "lieferant": "Lieferant",
             "beschreibung": "Beschreibung", "kategorie": "Kategorie", "betrag": "Betrag", "vorsteuer": "darin USt",
             "belegnr": "Beleg-Nr."}


def _kurz(v):
    s = "" if v is None else str(v).replace("\n", " ")
    if isinstance(v, float) and v.is_integer():
        s = str(int(v))
    return (s[:60] + "…") if len(s) > 60 else (s or "–")


def unterschiede(alt, neu):
    teile = []
    for k, v in neu.items():
        if k in ("id",) or k not in FELDNAMEN:
            continue
        a = alt.get(k) if alt else None
        if alt is None:
            continue
        gleich = (str(a or "") == str(v or "")) or (isinstance(a, (int, float)) and isinstance(v, (int, float)) and abs(a - v) < 1e-9)
        if not gleich:
            teile.append(f"{FELDNAMEN[k]}: {_kurz(a)} → {_kurz(v)}")
    return "; ".join(teile)


def zeile(x):
    return {k: x[k] for k in x.keys()} if x is not None else None


def protokolliere_aenderung(db, wer, methode, args, vorher, ergebnis):
    """Lesbaren Protokolleintrag für eine erfolgreiche Änderung schreiben."""
    con = db.con
    if methode == "speichere_einstellungen":
        nachher = db.einstellungen()
        diff = unterschiede(vorher, {k: nachher.get(k) for k in args[0] if k in nachher})
        if diff:
            schreibe_protokoll(con, wer, "Einstellungen geändert", "", diff)
    elif methode == "speichere_kunde":
        k = zeile(db.kunde(ergebnis))
        if vorher:
            diff = unterschiede(vorher, k)
            if diff:
                schreibe_protokoll(con, wer, "Kunde geändert", f"{k['kdnr']} {k['name']}", diff)
        else:
            schreibe_protokoll(con, wer, "Kunde angelegt", f"{k['kdnr']} {k['name']}")
    elif methode == "loesche_kunde" and vorher:
        schreibe_protokoll(con, wer, "Kunde gelöscht", f"{vorher['kdnr']} {vorher['name']}")
    elif methode == "speichere_material":
        m = zeile(db.material(ergebnis))
        if vorher:
            diff = unterschiede(vorher, m)
            if diff:
                schreibe_protokoll(con, wer, "Material geändert", f"{m['matnr']} {m['bezeichnung']}", diff)
        else:
            schreibe_protokoll(con, wer, "Material angelegt", f"{m['matnr']} {m['bezeichnung']}")
    elif methode == "spulen_nachkaufen" and vorher:
        schreibe_protokoll(con, wer, "Spulen nachgekauft", f"{vorher['matnr']} {vorher['bezeichnung']}",
                           f"+{_kurz(float(args[1]))} Spule(n)")
    elif methode == "loesche_material" and vorher:
        schreibe_protokoll(con, wer, "Material gelöscht", f"{vorher['matnr']} {vorher['bezeichnung']}")
    elif methode == "speichere_rechnung":
        r = zeile(db.rechnung(ergebnis))
        text = f"{r['kunde']}, {kern.euro(r['brutto'])}, {len(args[1])} Position(en)"
        if vorher:
            alt = f"{kern.euro(vorher['brutto'])}"
            schreibe_protokoll(con, wer, "Rechnung geändert", r["nr"], f"Betrag: {alt} → {kern.euro(r['brutto'])}; {text}")
        else:
            schreibe_protokoll(con, wer, "Rechnung angelegt", r["nr"], text)
    elif methode == "setze_status" and vorher:
        if vorher["status"] != args[1]:
            schreibe_protokoll(con, wer, f"Rechnung {args[1].lower()}" if args[1] != "Versendet" else "Rechnung versendet",
                               vorher["nr"], f"Status: {vorher['status']} → {args[1]} ({kern.euro(vorher['brutto'])})")
    elif methode == "speichere_ausgabe":
        a = zeile(db.ausgabe(ergebnis))
        objekt = f"{kern.datum_de(a['datum'])} {a['lieferant']}"
        if vorher:
            diff = unterschiede(vorher, a)
            if diff:
                schreibe_protokoll(con, wer, "Ausgabe geändert", objekt, diff)
        else:
            schreibe_protokoll(con, wer, "Ausgabe erfasst", objekt, f"{a['kategorie']}, {kern.euro(a['betrag'])}")
    elif methode == "loesche_ausgabe" and vorher:
        schreibe_protokoll(con, wer, "Ausgabe gelöscht", f"{kern.datum_de(vorher['datum'])} {vorher['lieferant']}",
                           f"{vorher['kategorie']}, {kern.euro(vorher['betrag'])}" + (" (Beleg aufbewahrt)" if vorher.get("beleg_datei") else ""))
    elif methode == "zahlung_erfassen" and vorher:
        z = con.execute("SELECT * FROM zahlungen WHERE id=?", (ergebnis,)).fetchone()
        r = zeile(db.rechnung(vorher["id"]))
        schreibe_protokoll(con, wer, "Erstattung erfasst" if z["betrag"] < 0 else "Zahlung erfasst", r["nr"],
                           f"{kern.euro(z['betrag'])} am {kern.datum_de(z['datum'])} ({z['art']}){', ' + z['notiz'] if z['notiz'] else ''}"
                           f"; offen: {kern.euro(r['offen_betrag'])}, Status: {r['status']}")
    elif methode == "zahlung_loeschen" and vorher:
        schreibe_protokoll(con, wer, "Zahlung gelöscht", vorher["nr"],
                           f"{kern.euro(vorher['z_betrag'])} vom {kern.datum_de(vorher['z_datum'])} ({vorher['z_art']})")
    elif methode == "stornieren" and vorher:
        schreibe_protokoll(con, wer, "Rechnung storniert", vorher["nr"], f"Stornorechnung {ergebnis}, {kern.euro(vorher['brutto'])}"
                           + (f", Grund: {args[1]}" if len(args) > 1 and args[1] else ""))
    elif methode == "versand_speichern":
        r = db.rechnung(int(args[0]))
        alt = ergebnis.get("vorher") or {}
        if (alt.get("dienst"), alt.get("sendungsnummer") or "") != (ergebnis["dienst"], ergebnis["sendungsnummer"]):
            schreibe_protokoll(con, wer, "Versand erfasst", r["nr"],
                               f"{ergebnis['dienst']}" + (f", Sendungsnummer {ergebnis['sendungsnummer']}" if ergebnis["sendungsnummer"] else ""))
    elif methode == "versand_etikett_entfernen" and ergebnis.get("entfernt"):
        schreibe_protokoll(con, wer, "Paketschein entfernt", db.rechnung(int(args[0]))["nr"])
    elif methode == "mahnung_erstellen":
        m = db.mahnung(ergebnis)
        r = zeile(db.rechnung(m["rechnung_id"]))
        schreibe_protokoll(con, wer, f"{kern.MAHNSTUFEN[m['stufe']]} erstellt", r["nr"],
                           f"offen {kern.euro(m['offen'])}, Frist {kern.datum_de(m['frist'])}"
                           + (f", Gebühr {kern.euro(m['gebuehr'])}" if m["gebuehr"] else ""))
    elif methode == "mahnung_versendet":
        m = db.mahnung(args[0])
        r = zeile(db.rechnung(m["rechnung_id"]))
        schreibe_protokoll(con, wer, f"{kern.MAHNSTUFEN[m['stufe']]} versendet", r["nr"])
    elif methode == "speichere_angebot":
        a = zeile(db.angebot(ergebnis))
        if vorher:
            schreibe_protokoll(con, wer, "Angebot geändert", a["nr"], f"Betrag: {kern.euro(vorher['brutto'])} → {kern.euro(a['brutto'])}")
        else:
            schreibe_protokoll(con, wer, "Angebot angelegt", a["nr"], f"{a['kunde']}, {kern.euro(a['brutto'])}")
    elif methode == "setze_angebot_status" and vorher and vorher["status"] != args[1]:
        schreibe_protokoll(con, wer, f"Angebot {args[1].lower()}", vorher["nr"], f"Status: {vorher['status']} → {args[1]}")
    elif methode == "loesche_angebot" and vorher:
        schreibe_protokoll(con, wer, "Angebot gelöscht", vorher["nr"], f"{vorher['kunde']}, {kern.euro(vorher['brutto'])}")
    elif methode == "angebot_in_rechnung" and vorher:
        r = zeile(db.rechnung(ergebnis))
        schreibe_protokoll(con, wer, "Rechnung aus Angebot erstellt", r["nr"], f"aus Angebot {vorher['nr']}, {kern.euro(r['brutto'])}")
    elif methode == "materialbuchung" and vorher:
        schreibe_protokoll(con, wer, "Materialverbrauch gebucht", f"{vorher['matnr']} {vorher['bezeichnung']}",
                           f"{_kurz(kern.zahl(args[1].get('gramm')))} g, {args[1].get('grund')}"
                           + (f" ({args[1].get('notiz')})" if args[1].get("notiz") else ""))
    elif methode == "bestand_korrigieren" and vorher:
        schreibe_protokoll(con, wer, "Bestand korrigiert (Inventur)", f"{vorher['matnr']} {vorher['bezeichnung']}",
                           f"gezählt {_kurz(kern.zahl(args[1]))} g, Abweichung {_kurz(ergebnis)} g")
    elif methode == "materialkauf" and vorher:
        a = db.ausgabe(ergebnis)
        schreibe_protokoll(con, wer, "Material gekauft", f"{vorher['matnr']} {vorher['bezeichnung']}",
                           f"{a['beschreibung']}, {kern.euro(a['betrag'])} – als Ausgabe erfasst")
    elif methode == "kunde_anonymisieren" and vorher:
        schreibe_protokoll(con, wer, "Kunde anonymisiert (Datenschutz)", vorher["kdnr"], "Aufbewahrungsfrist abgelaufen")
    elif methode == "importieren":
        e = ergebnis or {}
        schreibe_protokoll(con, wer, "Altdaten übernommen", args[0].get("quelle", "") if args and isinstance(args[0], dict) else "",
                           f"{e.get('kunden', 0)} Kunden, {e.get('material', 0)} Material, {e.get('rechnungen', 0)} Rechnungen"
                           + (", Firmendaten" if e.get("einstellungen") else "")
                           + (f"; übersprungen: {len(e.get('uebersprungen', []))}" if e.get("uebersprungen") else ""))
    elif methode == "loesche_rechnung" and vorher:
        schreibe_protokoll(con, wer, "Entwurf gelöscht", vorher["nr"], f"{vorher['kunde']}, {kern.euro(vorher['brutto'])}")
    con.commit()


def vorher_lesen(db, methode, args):
    try:
        if methode == "speichere_einstellungen":
            return db.einstellungen()
        if methode == "speichere_kunde" and len(args) > 1 and args[1]:
            return zeile(db.kunde(args[1]))
        if methode == "loesche_kunde":
            return zeile(db.kunde(args[0]))
        if methode == "speichere_material" and len(args) > 1 and args[1]:
            return zeile(db.material(args[1]))
        if methode in ("loesche_material", "spulen_nachkaufen"):
            return zeile(db.material(args[0]))
        if methode == "speichere_rechnung" and len(args) > 2 and args[2]:
            return zeile(db.rechnung(args[2]))
        if methode in ("setze_status", "loesche_rechnung"):
            return zeile(db.rechnung(args[0]))
        if methode in ("zahlung_erfassen", "stornieren", "mahnung_erstellen"):
            return zeile(db.rechnung(args[0]))
        if methode == "zahlung_loeschen":
            z = db.con.execute("SELECT * FROM zahlungen WHERE id=?", (args[0],)).fetchone()
            r = zeile(db.rechnung(z["rechnung_id"])) if z else None
            if r:
                r.update(z_betrag=z["betrag"], z_datum=z["datum"], z_art=z["art"])
            return r
        if methode == "speichere_angebot" and len(args) > 2 and args[2]:
            return zeile(db.angebot(args[2]))
        if methode in ("setze_angebot_status", "loesche_angebot", "angebot_in_rechnung"):
            return zeile(db.angebot(args[0]))
        if methode in ("materialbuchung", "bestand_korrigieren", "materialkauf"):
            return zeile(db.material(args[0]))
        if methode == "kunde_anonymisieren":
            return zeile(db.kunde(args[0]))
        if methode == "speichere_ausgabe" and len(args) > 1 and args[1]:
            return zeile(db.ausgabe(args[1]))
        if methode == "loesche_ausgabe":
            return zeile(db.ausgabe(args[0]))
    except Exception:
        return None
    return None


# --------------------------------------------------------------------------
# Rechnungsarchiv (PDF jeder verschickten Rechnung)
# --------------------------------------------------------------------------
def archiv_ordner():
    return kern.daten_ordner() / "Rechnungsarchiv"


def archiv_ziel(db, art, bid):
    """Pfad im Archiv (Jahr/Monat nach Belegdatum) – None, wenn der Beleg (noch) nicht archiviert wird."""
    if art == "Rechnung":
        r = db.rechnung(bid)
        if not r or r["status"] == "Entwurf":
            return None
        return kern.monatsordner(archiv_ordner(), r["datum"]) / belege_pdf.dateiname("Rechnung", r["nr"])
    if art == "Stornorechnung":
        r = db.rechnung(bid)
        if not r or not r["storno_nr"]:
            return None
        return kern.monatsordner(archiv_ordner(), r["storno_am"]) / belege_pdf.dateiname("Stornorechnung", r["storno_nr"])
    if art == "Angebot":
        a = db.angebot(bid)
        if not a or a["status"] == "Entwurf":
            return None
        return kern.monatsordner(archiv_ordner(), a["datum"]) / belege_pdf.dateiname("Angebot", a["nr"])
    if art == "Mahnung":
        m = db.mahnung(bid)
        if not m:
            return None
        r = db.rechnung(m["rechnung_id"])
        return kern.monatsordner(archiv_ordner(), m["datum"]) / belege_pdf.dateiname("Mahnung", r["nr"], m["stufe"])
    return None


def archiviere(db, rid, nur_wenn_fehlt=True, art="Rechnung"):
    """PDF eines verschickten Belegs im Archiv ablegen (Rechnungsarchiv/JJJJ/MM-Monat/).
    Ein einmal archivierter Beleg wird nie überschrieben – so bleibt die verschickte Fassung erhalten."""
    ziel = archiv_ziel(db, art, rid)
    if not ziel:
        return None
    if ziel.exists() and nur_wenn_fehlt:
        return ziel
    with tempfile.TemporaryDirectory() as tmp:
        datei = belege_pdf.erzeuge_beleg_pdf(db, art, rid, tmp)
        tmp_ziel = ziel.with_suffix(".tmp")
        tmp_ziel.write_bytes(Path(datei).read_bytes())
        tmp_ziel.replace(ziel)
    # E-Rechnung (XML) für Kunden, die eine wünschen
    if art in ("Rechnung", "Stornorechnung"):
        r = db.rechnung(rid)
        if r["kunde_erechnung"]:
            try:
                name, xml = erechnung.erzeuge_xrechnung(db, rid, storno=(art == "Stornorechnung"))
                (ziel.parent / name).write_text(xml, encoding="utf-8")
            except ValueError as ex:
                log(f"E-Rechnung {r['nr']} nicht erstellt: {ex}")
    return ziel


def archiviere_alle():
    db = neue_db()
    n = 0
    try:
        for r in db.rechnungen("Alle", ""):
            for art in ("Rechnung", "Stornorechnung"):
                z = archiv_ziel(db, art, r["id"])
                if z and not z.exists():
                    archiviere(db, r["id"], art=art)
                    n += 1
            for m in db.mahnungen(r["id"]):
                z = archiv_ziel(db, "Mahnung", m["id"])
                if z and not z.exists():
                    archiviere(db, m["id"], art="Mahnung")
                    n += 1
        for a in db.angebote("Alle", ""):
            z = archiv_ziel(db, "Angebot", a["id"])
            if z and not z.exists():
                archiviere(db, a["id"], art="Angebot")
                n += 1
    finally:
        db.con.close()
    return n


def systemstatus():
    """Zustand der Sicherung und des Speichers – für die Warnung in den Programmen."""
    import shutil
    st = {"version": VERSION, "sicherung": None}
    f = kern.daten_ordner() / "sicherung_status.json"
    if f.exists():
        try:
            st["sicherung"] = json.loads(f.read_text(encoding="utf-8"))
        except ValueError:
            pass
    elif (kern.daten_ordner() / "letzte_onedrive_sicherung.txt").exists():
        st["sicherung"] = {"ok": True, "zeit": (kern.daten_ordner() / "letzte_onedrive_sicherung.txt").read_text().strip()}
    if st["sicherung"] and st["sicherung"].get("zeitstempel"):
        st["sicherung"]["alter_stunden"] = round((time.time() - st["sicherung"]["zeitstempel"]) / 3600, 1)
    frei = shutil.disk_usage(kern.daten_ordner()).free
    st["speicher_frei_gb"] = round(frei / 1e9, 1)
    warnungen = []
    s = st["sicherung"]
    if not s:
        warnungen.append("Es wurde noch keine Sicherung erstellt." + (" Sie startet etwa zwei Minuten nach dem Programmstart."
                         if EINZELPLATZ else " (OneDrive einrichten, siehe Anleitung)."))
    elif not s.get("ok"):
        warnungen.append(f"Die letzte Sicherung ist fehlgeschlagen ({s.get('zeit', '')}): {s.get('meldung', 'unbekannter Fehler')}")
    elif s.get("alter_stunden", 0) > 36:
        warnungen.append(f"Die letzte erfolgreiche OneDrive-Sicherung ist {int(s['alter_stunden'] // 24)} Tag(e) alt ({s.get('zeit')}).")
    if frei < 1e9:
        warnungen.append(f"Auf dem {'PC' if EINZELPLATZ else 'Raspberry Pi'} ist nur noch {st['speicher_frei_gb']} GB Speicher frei.")
    st["warnungen"] = warnungen
    return st


# --------------------------------------------------------------------------
# Belege (Fotos/PDFs zu Ausgaben)
# --------------------------------------------------------------------------
BELEG_TYPEN = {"application/pdf": ".pdf", "image/jpeg": ".jpg", "image/png": ".png", "image/heic": ".heic", "image/heif": ".heic",
               "application/xml": ".xml", "text/xml": ".xml"}   # .xml = E-Rechnung (XRechnung/ZUGFeRD)


def belege_ordner():
    return kern.daten_ordner() / "Belege"


def beleg_pfad(rel):
    p = (belege_ordner() / rel).resolve()
    if belege_ordner().resolve() not in p.parents:
        raise ValueError("Ungültiger Belegpfad.")
    return p


def beleg_beiseite(rel, unterordner):
    """Belege werden nie gelöscht (Aufbewahrungspflicht), nur in einen Unterordner verschoben."""
    if not rel:
        return
    alt = beleg_pfad(rel)
    if alt.exists():
        ziel = belege_ordner() / unterordner
        ziel.mkdir(parents=True, exist_ok=True)
        alt.replace(ziel / f"{dt.datetime.now():%Y%m%d-%H%M%S}_{alt.name}")


# --------------------------------------------------------------------------
# Hilfen
# --------------------------------------------------------------------------
def nach_json(x):
    if isinstance(x, sqlite3.Row):
        return {k: x[k] for k in x.keys()}
    if isinstance(x, (list, tuple)):
        return [nach_json(i) for i in x]
    if isinstance(x, dict):
        return {k: nach_json(v) for k, v in x.items()}
    if isinstance(x, Path):
        return str(x)
    return x


def neue_db():
    return kern.oeffne_db(init=False)


# --------------------------------------------------------------------------
# Statusanzeige: am Bildschirm des Pi (127.0.0.1) ohne Anmeldung, im Heimnetz (iPad/PC) nur angemeldet
# --------------------------------------------------------------------------
PORTS = {"http": 8080, "https": None}
START = time.time()
EINZELPLATZ = False   # True: Server läuft auf dem Windows-PC selbst (ohne Raspberry Pi), siehe --einzelplatz
SRV = None


# --------------------------------------------------------------------------
# Einzelplatz (ohne Raspberry Pi): Sicherung in den OneDrive-Ordner des PCs
# --------------------------------------------------------------------------

def onedrive_ordner():
    """Der von OneDrive synchronisierte Ordner auf diesem PC – oder None."""
    for k in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
        v = os.environ.get(k)
        if v and Path(v).is_dir():
            return Path(v)
    return None


def _spiegeln(quelle, ziel, nur_neue=True):
    """Dateien aus quelle nach ziel kopieren (Unterordner inklusive). Löscht nie etwas. Gibt die Anzahl zurück."""
    import shutil
    n = 0
    if not quelle.is_dir():
        return 0
    for f in quelle.rglob("*"):
        if not f.is_file():
            continue
        z = ziel / f.relative_to(quelle)
        if z.exists() and (nur_neue or z.stat().st_size == f.stat().st_size):
            continue
        z.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(f, z)
        n += 1
    return n


def _sicherung_status(ok, meldung):
    f = kern.daten_ordner() / "sicherung_status.json"
    neu = {"ok": ok, "zeit": dt.datetime.now().strftime("%d.%m.%Y %H:%M"), "zeitstempel": int(time.time()), "meldung": meldung}
    if not ok:
        try:   # Zeitpunkt der letzten erfolgreichen Sicherung behalten
            alt = json.loads(f.read_text(encoding="utf-8"))
            if alt.get("ok"):
                neu["letzte_ok"], neu["letzte_ok_zeitstempel"] = alt.get("zeit"), alt.get("zeitstempel")
            elif alt.get("letzte_ok"):
                neu["letzte_ok"], neu["letzte_ok_zeitstempel"] = alt["letzte_ok"], alt.get("letzte_ok_zeitstempel")
        except (OSError, ValueError):
            pass
    tmp = f.with_suffix(".teil")
    tmp.write_text(json.dumps(neu), encoding="utf-8")
    os.replace(tmp, f)
    if ok:
        (kern.daten_ordner() / "letzte_onedrive_sicherung.txt").write_text(neu["zeit"], encoding="utf-8")
    log(("Sicherung: " if ok else "Sicherung FEHLGESCHLAGEN: ") + meldung)
    return ok


def sicherung_einzelplatz():
    """Tägliche Sicherung ohne Pi: Datenbank-Kopie (geprüft) nach Sicherungen/, dazu Kopie in den OneDrive-Ordner
    (Unterordner 3D-Druck-Verwaltung). OneDrive lädt sie dann selbst hoch. Rechnungs-PDFs und Belege werden ergänzt."""
    import shutil
    daten = kern.daten_ordner()
    lokal = daten / "Sicherungen"
    lokal.mkdir(exist_ok=True)
    datei = lokal / f"daten_{dt.date.today().isoformat()}.db"
    tmp = datei.with_suffix(".teil")
    try:
        quelle = sqlite3.connect(daten / "daten.db")
        ziel = sqlite3.connect(tmp)
        with ziel:
            quelle.backup(ziel)
        pruefung = ziel.execute("PRAGMA integrity_check").fetchone()[0]
        leer = ziel.execute("SELECT (SELECT count(*) FROM kunden)+(SELECT count(*) FROM rechnungen)+(SELECT count(*) FROM angebote)"
                            "+(SELECT count(*) FROM ausgaben)+(SELECT count(*) FROM einstellungen WHERE schluessel='firma' "
                            "AND trim(coalesce(wert,''))<>'')").fetchone()[0] == 0
        ziel.close()
        quelle.close()
        if pruefung != "ok":
            tmp.unlink(missing_ok=True)
            return _sicherung_status(False, "Die Datenbank-Prüfung ist fehlgeschlagen – bitte die Anleitung (Einzelplatz, Sicherung) lesen.")
        os.replace(tmp, datei)
        for alt in sorted(lokal.glob("daten_*.db"))[:-30]:
            alt.unlink(missing_ok=True)
    except (sqlite3.Error, OSError) as ex:
        tmp.unlink(missing_ok=True)
        return _sicherung_status(False, f"Lokale Sicherung nicht möglich: {ex}")
    od = onedrive_ordner()
    if not od:
        return _sicherung_status(False, "OneDrive ist auf diesem PC nicht eingerichtet – die Sicherung liegt nur lokal "
                                        f"({lokal}). Bitte OneDrive anmelden.")
    z = od / "3D-Druck-Verwaltung"
    try:
        (z / "Sicherungen").mkdir(parents=True, exist_ok=True)
        if leer and any((z / "Sicherungen").glob("daten_*.db")):
            # Frisch installiert, noch leer: die echten Sicherungen in OneDrive nicht überschreiben
            n = 0
            meldung = "Datenbank noch leer – Sicherungen im OneDrive-Ordner nicht überschrieben (zum Zurückholen: Einstellungen → Sicherung zurückholen)"
        else:
            shutil.copy2(datei, z / "Sicherungen" / datei.name)
            n = 1
            meldung = f"Sicherung in den OneDrive-Ordner: {datei.name}"
        n += _spiegeln(daten / "Rechnungsarchiv", z / "Rechnungen") + _spiegeln(daten / "Belege", z / "Belege", nur_neue=False)
    except OSError as ex:
        return _sicherung_status(False, f"Kopieren in den OneDrive-Ordner fehlgeschlagen: {ex}")
    return _sicherung_status(True, meldung)


def sicherungs_takt():
    """Einzelplatz: einmal täglich sichern (kurz nach dem Start, danach alle 30 Minuten nachsehen)."""
    time.sleep(90)
    while True:
        try:
            st = json.loads((kern.daten_ordner() / "sicherung_status.json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            st = {}
        zuletzt = st.get("zeitstempel") if st.get("ok") else st.get("letzte_ok_zeitstempel")
        if not zuletzt or dt.date.fromtimestamp(zuletzt) < dt.date.today():
            if not st.get("ok") and st.get("zeitstempel") and time.time() - st["zeitstempel"] < 3 * 3600 and zuletzt:
                pass   # nach einem Fehler nicht im 30-Minuten-Takt wiederholen
            else:
                try:
                    sicherung_einzelplatz()
                except Exception as ex:   # niemals den Server mitreißen
                    log(f"Sicherung: unerwarteter Fehler {ex!r}")
        time.sleep(1800)


def _lies(pfad, standard=None):
    try:
        return Path(pfad).read_text().strip()
    except OSError:
        return standard


def anzeige_daten():
    """System- und Geschäftszahlen für die Statusanzeige. Bewusst ohne Kundennamen – der Bildschirm ist für jeden sichtbar."""
    import shutil
    import socket
    import subprocess
    st = systemstatus()
    d = {"version": VERSION, "inhaber": kern.INHABER_NAME, "zeit": dt.datetime.now().isoformat(timespec="seconds"), "warnungen": st["warnungen"],
         "sicherung": st["sicherung"], "speicher_frei_gb": st["speicher_frei_gb"]}
    du = shutil.disk_usage(kern.daten_ordner())
    d["speicher_gesamt_gb"] = round(du.total / 1e9, 1)
    t = _lies("/sys/class/thermal/thermal_zone0/temp")
    d["temperatur"] = round(int(t) / 1000, 1) if t and t.isdigit() else None
    up = _lies("/proc/uptime")
    d["laufzeit_system_s"] = int(float(up.split()[0])) if up else None
    d["laufzeit_server_s"] = int(time.time() - START)
    try:
        mem = dict(l.split(":", 1) for l in _lies("/proc/meminfo", "").splitlines() if ":" in l)
        gesamt, frei = int(mem["MemTotal"].split()[0]), int(mem["MemAvailable"].split()[0])
        d["ram_belegt_prozent"] = round(100 * (gesamt - frei) / gesamt)
    except (KeyError, ValueError, ZeroDivisionError):
        d["ram_belegt_prozent"] = None
    try:
        d["last"] = round(os.getloadavg()[0], 2)
    except (OSError, AttributeError):   # Windows kennt keine Systemlast
        d["last"] = None
    # Drosselung wegen Unterspannung/Hitze (nur Raspberry Pi)
    try:
        if os.name == "nt":
            raise OSError("kein Raspberry Pi")
        r = subprocess.run(["vcgencmd", "get_throttled"], capture_output=True, text=True, timeout=3).stdout
        wert = int(r.strip().split("=")[1], 16)
        d["unterspannung"] = bool(wert & 0x1)
        d["unterspannung_seit_start"] = bool(wert & 0x10000)
        d["gedrosselt"] = bool(wert & 0x4)
    except (OSError, ValueError, IndexError, subprocess.SubprocessError):
        d["unterspannung"] = d["unterspannung_seit_start"] = d["gedrosselt"] = None
    try:
        if os.name == "nt":   # Windows (Einzelplatz): „hostname -I“ gibt es dort nicht
            ips = sorted({ai[4][0] for ai in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET)})
        else:
            ips = subprocess.run(["hostname", "-I"], capture_output=True, text=True, timeout=3).stdout.split()
    except (OSError, subprocess.SubprocessError):
        ips = []
    d["name"] = socket.gethostname()
    d["ips"] = [i for i in ips if ":" not in i]
    d["ports"] = PORTS
    d["drucker"] = PARK.zustaende() if PARK else []
    db = neue_db()
    try:
        e = db.einstellungen()
        d["inhaber"] = (e.get("firma") or e.get("inhaber") or kern.INHABER_NAME or "").strip()
        q = lambda sql, *a: db.con.execute(sql, a).fetchone()[0] or 0
        stat = db.statistik()
        heute = dt.date.today()
        monat = heute.strftime("%Y-%m")
        d["geschaeft"] = {
            "jahr": stat["jahr"], "monat": kern.MONATE[heute.month - 1],
            "offen": stat["offen"], "offen_anzahl": q("SELECT COUNT(*) FROM v_rechnung WHERE status='Versendet'"),
            "ueberfaellig": stat["ueberfaellig"],
            "ueberfaellig_betrag": q("SELECT SUM(offen_betrag) FROM v_rechnung WHERE status='Versendet' AND faellig < date('now','localtime')"),
            "entwuerfe": q("SELECT COUNT(*) FROM rechnungen WHERE status='Entwurf'"),
            "angebote_offen": stat["angebote_offen"],
            "angebote_summe": q("SELECT SUM(netto+ust) FROM v_angebot WHERE status='Versendet' AND gueltig_bis >= date('now','localtime')"),
            "eingang_monat": q("SELECT SUM(betrag) FROM zahlungen WHERE substr(datum,1,7)=?", monat),
            "eingang_jahr": stat["bezahlt_jahr"],
            "ausgaben_monat": q("SELECT SUM(betrag) FROM ausgaben WHERE substr(datum,1,7)=?", monat),
            "ausgaben_jahr": q("SELECT SUM(betrag) FROM ausgaben WHERE substr(datum,1,4)=?", stat["jahr"]),
            "rechnungen_monat": q("SELECT COUNT(*) FROM rechnungen WHERE status IN ('Versendet','Bezahlt') AND substr(datum,1,7)=?", monat),
            "ohne_beleg": q("SELECT COUNT(*) FROM ausgaben WHERE (beleg_datei IS NULL OR beleg_datei='') AND substr(datum,1,4)=?", stat["jahr"]),
        }
        # Monatsverlauf der Zahlungseingänge (letzte 6 Monate) für das kleine Diagramm
        verlauf = []
        j, m = heute.year, heute.month
        for _ in range(6):
            verlauf.append({"monat": kern.MONATE[m - 1][:3], "betrag": q("SELECT SUM(betrag) FROM zahlungen WHERE substr(datum,1,7)=?", f"{j}-{m:02d}")})
            m -= 1
            if m == 0:
                j, m = j - 1, 12
        d["geschaeft"]["verlauf"] = verlauf[::-1]
        knapp = []
        for mat in db.materialien():
            rest = mat["spulen_gekauft"] * mat["spulengewicht"] - mat["verbrauch"]
            if mat["mindestbestand"] and rest < mat["mindestbestand"]:
                knapp.append({"name": " ".join(x for x in (mat["bezeichnung"], mat["farbe"]) if x), "rest_g": round(max(rest, 0))})
        d["material_knapp"] = sorted(knapp, key=lambda x: x["rest_g"])
        d["material_anzahl"] = len(db.materialien())
        # Letzte Aktivität: nur Zeit, Person und Art der Aktion – keine Inhalte
        d["aktivitaet"] = [{"zeit": r["zeit"], "wer": r["benutzer"] or "", "aktion": r["aktion"]}
                           for r in db.con.execute("SELECT zeit, benutzer, aktion FROM protokoll WHERE aktion NOT LIKE '%fehlgeschlagen%' "
                                                   "ORDER BY id DESC LIMIT 6")]
        fehl = db.con.execute("SELECT COUNT(*) FROM protokoll WHERE aktion LIKE '%fehlgeschlagen%' AND zeit >= ?",
                              ((dt.datetime.now() - dt.timedelta(hours=24)).isoformat(timespec="seconds"),)).fetchone()[0]
        d["fehlversuche_24h"] = fehl
    finally:
        db.con.close()
    return d


def anzeige_fuer(ich):
    """Statusanzeige für iPad/PC: wie am Pi, aber Geschäftszahlen, Aktivitäten und Anmeldeversuche nur für den Inhaber."""
    d = anzeige_daten()
    inhaber = ich["rolle"] == "Inhaber"
    if not inhaber:
        for k in ("geschaeft", "material_knapp", "material_anzahl", "aktivitaet", "fehlversuche_24h"):
            d.pop(k, None)
    d["ansicht"] = {"am_pi": False, "geschaeft": inhaber, "benutzer": ich["anzeigename"], "rolle": ich["rolle"]}
    return d


def log(text):
    print(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {text}", flush=True)


def benutzer_info(b):
    return {"id": b["id"], "name": b["name"], "anzeigename": b["anzeigename"] or b["name"], "rolle": b["rolle"]}


# --------------------------------------------------------------------------
# Benutzerverwaltung (nur Inhaber) und eigenes Passwort
# --------------------------------------------------------------------------
def benutzer_liste(db, ich):
    return [dict(id=b["id"], name=b["name"], anzeigename=b["anzeigename"], rolle=b["rolle"], aktiv=b["aktiv"], erstellt=b["erstellt"],
                 telefon=b["telefon"] or "", email=b["email"] or "")
            for b in db.con.execute("SELECT * FROM benutzer ORDER BY aktiv DESC, name COLLATE NOCASE")]


def benutzer_speichern(db, ich, d, bid=None):
    name = (d.get("name") or "").strip()
    anzeigename = (d.get("anzeigename") or "").strip() or name
    rolle = d.get("rolle")
    aktiv = 1 if d.get("aktiv", True) else 0
    passwort = d.get("passwort") or ""
    # 3.3: Kontaktdaten für „Ihr Kontakt“ auf Rechnungen/Angeboten (optional)
    telefon = " ".join(str(d.get("telefon") or "").split())[:40]
    email = str(d.get("email") or "").strip()[:120]
    if email and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("Die E-Mail-Adresse sieht nicht richtig aus.")
    pruefe_name(name)
    if rolle not in ROLLEN:
        raise ValueError("Bitte eine Rolle wählen.")
    con = db.con
    with con:
        if bid:
            alt = con.execute("SELECT * FROM benutzer WHERE id=?", (bid,)).fetchone()
            if not alt:
                raise ValueError("Unbekannter Benutzer.")
            # Mindestens ein aktiver Inhaber muss bleiben
            if alt["rolle"] == "Inhaber" and alt["aktiv"] and (rolle != "Inhaber" or not aktiv):
                n = con.execute("SELECT COUNT(*) FROM benutzer WHERE rolle='Inhaber' AND aktiv=1 AND id<>?", (bid,)).fetchone()[0]
                if n == 0:
                    raise ValueError("Es muss mindestens ein aktiver Inhaber bleiben.")
            version = alt["version"]
            salz, h = alt["salz"], alt["hash"]
            # ältere Programme schicken keine Kontaktdaten mit – dann bleiben die gespeicherten
            if "telefon" not in d:
                telefon = alt["telefon"] or ""
            if "email" not in d:
                email = alt["email"] or ""
            aenderungen = []
            if alt["name"] != name:
                aenderungen.append(f"Benutzername: {alt['name']} → {name}")
            if (alt["anzeigename"] or "") != anzeigename:
                aenderungen.append(f"Anzeigename: {alt['anzeigename']} → {anzeigename}")
            if (alt["telefon"] or "") != telefon or (alt["email"] or "") != email:
                aenderungen.append("Kontaktdaten geändert")
            if alt["rolle"] != rolle:
                aenderungen.append(f"Rolle: {alt['rolle']} → {rolle}")
                version += 1
            if alt["aktiv"] != aktiv:
                aenderungen.append("gesperrt" if not aktiv else "entsperrt")
                version += 1
            if passwort:
                pruefe_passwortregeln(passwort)
                salz, h = pw_hash(passwort)
                version += 1
                aenderungen.append("Passwort zurückgesetzt")
            try:
                con.execute("UPDATE benutzer SET name=?, anzeigename=?, rolle=?, aktiv=?, salz=?, hash=?, version=?, telefon=?, email=? "
                            "WHERE id=?", (name, anzeigename, rolle, aktiv, salz, h, version, telefon or None, email or None, bid))
            except sqlite3.IntegrityError:
                raise ValueError(f"Den Benutzernamen „{name}“ gibt es schon.")
            if aenderungen:
                schreibe_protokoll(con, ich["anzeigename"], "Benutzer geändert", name, "; ".join(aenderungen))
            return bid
        pruefe_passwortregeln(passwort)
        salz, h = pw_hash(passwort)
        try:
            cur = con.execute("INSERT INTO benutzer (name, anzeigename, rolle, salz, hash, aktiv, erstellt, telefon, email) "
                              "VALUES (?,?,?,?,?,?,?,?,?)",
                              (name, anzeigename, rolle, salz, h, aktiv, dt.datetime.now().isoformat(timespec="seconds"),
                               telefon or None, email or None))
        except sqlite3.IntegrityError:
            raise ValueError(f"Den Benutzernamen „{name}“ gibt es schon.")
        schreibe_protokoll(con, ich["anzeigename"], "Benutzer angelegt", name, f"Rolle: {rolle}")
        return cur.lastrowid


def passwort_aendern(db, ich, alt, neu):
    b = db.con.execute("SELECT * FROM benutzer WHERE id=?", (ich["id"],)).fetchone()
    if not pw_pruefen(b, alt or ""):
        raise ValueError("Das bisherige Passwort stimmt nicht.")
    pruefe_passwortregeln(neu or "")
    salz, h = pw_hash(neu)
    with db.con:
        db.con.execute("UPDATE benutzer SET salz=?, hash=?, version=version+1 WHERE id=?", (salz, h, b["id"]))
        schreibe_protokoll(db.con, ich["anzeigename"], "Eigenes Passwort geändert", b["name"])
    b = db.con.execute("SELECT * FROM benutzer WHERE id=?", (b["id"],)).fetchone()
    return {"token": token_fuer(b)}


def protokoll_lesen(db, ich, suche="", anzahl=200, ab=0):
    anzahl = max(1, min(int(anzahl or 200), 1000))
    sql, a = "SELECT * FROM protokoll", []
    if suche:
        sql += " WHERE benutzer LIKE ? OR aktion LIKE ? OR objekt LIKE ? OR details LIKE ?"
        a = [f"%{suche}%"] * 4
    sql += " ORDER BY id DESC LIMIT ? OFFSET ?"
    return db.con.execute(sql, a + [anzahl, int(ab or 0)]).fetchall()


# ---------- Drucker (Statusanzeige) ----------
PARK = None   # drucker.Druckerpark, wird in main() gestartet


def drucker_liste(db, ich):
    return drucker.ohne_codes(drucker.lade(kern.daten_ordner()))


def drucker_speichern(db, ich, liste):
    if not isinstance(liste, list):
        raise ValueError("Ungültige Druckerliste.")
    neu = drucker.speichere(kern.daten_ordner(), liste)
    if PARK:
        PARK.neu_laden()
    schreibe_protokoll(db.con, ich["anzeigename"], "Drucker eingerichtet", "", ", ".join(d["name"] for d in neu) or "keine")
    db.con.commit()
    return drucker.ohne_codes(neu)


def update_ordner():
    return kern.daten_ordner() / "Update"


def update_status_lesen():
    try:
        return json.loads((update_ordner() / "status.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"zustand": "keins"}


def update_status_schreiben(zustand, meldung, **mehr):
    u = update_ordner()
    u.mkdir(parents=True, exist_ok=True)
    (u / "status.json.teil").write_text(json.dumps(dict(zustand=zustand, meldung=meldung, seit=time.time(), **mehr)), encoding="utf-8")
    os.replace(u / "status.json.teil", u / "status.json")


def windows_paket_version():
    try:
        return (update_ordner() / "windows_version.txt").read_text(encoding="utf-8").strip()
    except OSError:
        return ""


def neu_beginnen(db, ich, d):
    """Testphase beenden (nur Inhaber, mit Passwort und Bestätigungswort). Vorher wird alles nach
    DATEN/Testphase_<Zeit>/ gesichert: Datenbank-Kopie, Rechnungsarchiv und Belege – gelöscht wird keine Datei."""
    d = d if isinstance(d, dict) else {}
    if (d.get("bestaetigung") or "").strip().upper() != "NEU BEGINNEN":
        raise ValueError("Zur Sicherheit bitte genau NEU BEGINNEN eintippen.")
    b = db.con.execute("SELECT * FROM benutzer WHERE id=?", (ich["id"],)).fetchone()
    if not pw_pruefen(b, d.get("passwort") or ""):
        raise ValueError("Das Passwort stimmt nicht.")
    material = d.get("material") or "behalten"
    if material not in ("behalten", "null"):
        raise ValueError("Ungültige Auswahl für den Materialbestand.")
    stempel = dt.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    ordner = kern.daten_ordner() / f"Testphase_{stempel}"
    ordner.mkdir(parents=True, exist_ok=False)
    bk = sqlite3.connect(ordner / "daten_vor_neubeginn.db")
    with bk:
        db.con.backup(bk)
    bk.close()
    for quelle, ziel in ((archiv_ordner(), "Rechnungsarchiv"), (belege_ordner(), "Belege"),
                         (kern.versand_ordner(), "Versandetiketten")):
        if quelle.exists() and any(quelle.iterdir()):
            quelle.replace(ordner / ziel)
            quelle.mkdir(parents=True, exist_ok=True)
    db.benutzer = ich["anzeigename"]
    anzahl = db.neu_beginnen(material)
    schreibe_protokoll(db.con, ich["anzeigename"], "Neu begonnen – Testdaten gelöscht", "",
                       f"{anzahl['rechnungen']} Rechnungen, {anzahl['angebote']} Angebote, {anzahl['kunden']} Kunden, "
                       f"{anzahl['ausgaben']} Ausgaben; Materialbestand {'übernommen' if material == 'behalten' else 'auf 0'}; "
                       f"Sicherung: {ordner.name}")
    db.con.commit()
    log(f"Neu begonnen von {ich['anzeigename']} – Sicherung in {ordner}")
    return dict(anzahl, ordner=ordner.name)


SONDER = {"benutzer_liste": benutzer_liste, "benutzer_speichern": benutzer_speichern,
          "passwort_aendern": passwort_aendern, "protokoll": protokoll_lesen,
          "drucker_liste": drucker_liste, "drucker_speichern": drucker_speichern, "neu_beginnen": neu_beginnen}


# --------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = "Druckverwaltung/" + VERSION

    def log_message(self, fmt, *args):  # nur Fehler protokollieren, nicht jede Anfrage
        pass

    def senden(self, code, body=b"", typ="application/json; charset=utf-8", kopf=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", typ)
        self.send_header("Content-Length", str(len(body)))
        if "Cache-Control" not in (kopf or {}):
            self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        for k, v in (kopf or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(body)

    def fehler(self, code, text):
        self.senden(code, {"fehler": text})

    def lese_json(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > 5_000_000:
            raise ValueError("Anfrage zu groß.")
        roh = self.rfile.read(n) if n else b"{}"
        return json.loads(roh.decode("utf-8") or "{}")

    def angemeldeter_benutzer(self):
        """Prüft das Anmelde-Token (Kopfzeile oder Cookie). Gesperrte Konten und alte Tokens werden abgelehnt."""
        token = ""
        auth = self.headers.get("Authorization", "")
        if auth.startswith("Bearer "):
            token = auth[7:].strip()
        else:
            c = cookies.SimpleCookie(self.headers.get("Cookie", ""))
            if "dv" in c:
                token = c["dv"].value
        teile = token.split(".")
        if len(teile) != 3 or not teile[0].isdigit() or not teile[1].isdigit():
            return None
        soll = hmac.new(geheimnis(), f"{teile[0]}.{teile[1]}".encode(), "sha256").hexdigest()
        if not hmac.compare_digest(soll, teile[2]):
            return None
        db = neue_db()
        try:
            b = db.con.execute("SELECT * FROM benutzer WHERE id=? AND aktiv=1", (int(teile[0]),)).fetchone()
        finally:
            db.con.close()
        if not b or b["version"] != int(teile[1]):
            return None
        return benutzer_info(b)

    # ---- GET ----
    def do_HEAD(self):
        self.do_GET()

    def do_GET(self):
        try:
            pfad = self.path.split("?", 1)[0]
            if pfad in ("/ca.crt", "/zertifikat"):
                ca = kern.daten_ordner() / "tls" / "ca.crt"
                if not ca.exists():
                    return self.senden(404, "Kein Zertifikat eingerichtet.", "text/plain; charset=utf-8")
                return self.senden(200, ca.read_bytes(), "application/x-x509-ca-cert",
                                   {"Content-Disposition": 'attachment; filename="Druckverwaltung-Zertifikat.crt"'})
            if pfad == "/anzeige":
                # Die Seite selbst enthält keine Daten – die holt sie über /api/anzeige
                return self.senden(200, (HIER / "anzeige.html").read_bytes(), "text/html; charset=utf-8")
            if pfad == "/api/anzeige":
                if self.client_address[0] in ("127.0.0.1", "::1", "::ffff:127.0.0.1"):
                    # Bildschirm am Pi selbst: ohne Anmeldung, alles
                    d = anzeige_daten()
                    d["ansicht"] = {"am_pi": True, "geschaeft": True, "benutzer": ""}
                    return self.senden(200, d)
                # iPad/PC im Heimnetz: nur angemeldet, Geschäftszahlen nur für den Inhaber
                ich = self.angemeldeter_benutzer()
                if not ich:
                    return self.fehler(401, "Bitte anmelden.")
                return self.senden(200, anzeige_fuer(ich))
            if pfad == "/api/status":
                return self.senden(200, {"ok": True, "version": VERSION, "angemeldet": bool(self.angemeldeter_benutzer()),
                                         "windows_version": "" if EINZELPLATZ else windows_paket_version(),
                                         "einzelplatz": EINZELPLATZ})
            if pfad.startswith("/api/"):
                ich = self.angemeldeter_benutzer()
                if not ich:
                    return self.fehler(401, "Bitte anmelden.")
                if pfad.startswith("/api/pdf/"):
                    return self.beleg_pdf("Rechnung", pfad[len("/api/pdf/"):])
                if pfad.startswith("/api/dokument/"):
                    art_kurz, _, rest = pfad[len("/api/dokument/"):].partition("/")
                    art = {"rechnung": "Rechnung", "angebot": "Angebot", "storno": "Stornorechnung", "mahnung": "Mahnung",
                           "versand": "Versandetikett"}.get(art_kurz)
                    if not art:
                        return self.fehler(404, "Unbekannte Belegart.")
                    return self.beleg_pdf(art, rest)
                if pfad == "/api/dhl_adressbuch.csv":
                    if ich["rolle"] != "Inhaber":
                        return self.fehler(403, "Das darf nur der Inhaber.")
                    db = neue_db()
                    try:
                        text = db.dhl_adressbuch_csv()
                        with db.con:
                            schreibe_protokoll(db.con, ich["anzeigename"], "Kundenadressen exportiert", "DHL-Adressbuch (CSV)",
                                               f"{text.count(chr(10)) - 1} Adressen")
                    except ValueError as ex:
                        return self.fehler(400, str(ex))
                    finally:
                        db.con.close()
                    return self.senden(200, ("\ufeff" + text).encode("utf-8"), "text/csv; charset=utf-8",
                                       {"Content-Disposition": 'attachment; filename="DHL-Adressbuch.csv"'})
                if pfad == "/api/update_status":
                    return self.senden(200, update_status_lesen())
                if pfad == "/api/update/windows.zip":
                    # Windows-Programm für die PCs (beim letzten Update vom Pi abgelegt) – für alle angemeldeten Benutzer
                    z = update_ordner() / "windows.zip"
                    if not z.exists():
                        return self.fehler(404, "Auf dem Pi liegt noch kein Windows-Paket.")
                    return self.senden(200, z.read_bytes(), "application/zip",
                                       {"Content-Disposition": 'attachment; filename="Windows-Setup.zip"'})
                if pfad.startswith("/api/erechnung/"):
                    return self.erechnung(pfad[len("/api/erechnung/"):])
                if pfad == "/api/verfahrensdoku.pdf" or pfad.startswith("/api/auskunft/"):
                    return self.dokumentation(pfad, ich)
                if pfad.startswith("/api/logo/"):
                    p = HIER / "logos" / ("logo" + re.sub(r"[^0-9]", "", pfad.rsplit("/", 1)[-1])[:1] + ".png")
                    if not p.exists():
                        return self.fehler(404, "Unbekanntes Logo.")
                    return self.senden(200, p.read_bytes(), "image/png")
                if pfad.startswith("/api/bericht/"):
                    return self.bericht(pfad[len("/api/bericht/"):], ich)
                if pfad.startswith("/api/beleg/"):
                    return self.beleg_holen(pfad[len("/api/beleg/"):])
                if pfad == "/api/sicherung":
                    if ich["rolle"] != "Inhaber":
                        return self.fehler(403, "Nur der Inhaber darf eine komplette Sicherung herunterladen.")
                    return self.sicherung(ich)
                return self.fehler(404, "Unbekannte Adresse.")
            return self.statisch(pfad)
        except Exception as ex:
            log("FEHLER " + "".join(traceback.format_exception(ex)))
            self.fehler(500, "Interner Fehler auf dem Server.")

    def statisch(self, pfad):
        if pfad in ("/", ""):
            pfad = "/index.html"
        datei = (WEB / pfad.lstrip("/")).resolve()
        if WEB.resolve() not in datei.parents or not datei.is_file():
            return self.senden(404, "Nicht gefunden", "text/plain; charset=utf-8")
        # PDF-Anzeige (pdf.js, gut 1,8 MB) darf das iPad zwischenspeichern; alles andere immer frisch
        kopf = {"Cache-Control": "public, max-age=604800"} if pfad.startswith("/pdfjs/") else None
        self.senden(200, datei.read_bytes(), MIME.get(datei.suffix, "application/octet-stream"), kopf)

    def beleg_pdf(self, art, teil):
        try:
            bid = int(teil.split("/")[0].split(".")[0])
        except ValueError:
            return self.fehler(404, "Unbekannter Beleg.")
        db = neue_db()
        try:
            # Verschickte Belege: immer die archivierte Fassung ausliefern
            ziel = archiv_ziel(db, art, bid)
            if ziel and not ziel.exists():
                try:
                    archiviere(db, bid, art=art)
                except Exception as ex:
                    log(f"Archivieren fehlgeschlagen: {ex}")
            if ziel and ziel.exists():
                daten, name = ziel.read_bytes(), ziel.name
            else:
                with tempfile.TemporaryDirectory() as tmp:
                    datei = belege_pdf.erzeuge_beleg_pdf(db, art, bid, tmp)
                    daten, name = datei.read_bytes(), datei.name
            self.senden(200, daten, "application/pdf", {"Content-Disposition": f'inline; filename="{name}"'})
        except ValueError as ex:
            self.fehler(404, str(ex))
        finally:
            db.con.close()

    def erechnung(self, teil):
        storno = teil.startswith("storno/")
        try:
            rid = int(teil.split("/")[-1].split(".")[0])
        except ValueError:
            return self.fehler(404, "Unbekannte Rechnung.")
        db = neue_db()
        try:
            name, xml = erechnung.erzeuge_xrechnung(db, rid, storno=storno)
            self.senden(200, xml, "application/xml; charset=utf-8", {"Content-Disposition": f'attachment; filename="{name}"'})
        except ValueError as ex:
            self.fehler(400, str(ex))
        finally:
            db.con.close()

    def dokumentation(self, pfad, ich):
        db = neue_db()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                if pfad == "/api/verfahrensdoku.pdf":
                    if ich["rolle"] not in ("Inhaber", "Nur ansehen"):
                        return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
                    s = systemstatus().get("sicherung") or {}
                    datei = doku.verfahrensdokumentation_pdf(db, Path(tmp) / "Verfahrensdokumentation.pdf", VERSION, s.get("zeit"))
                else:
                    if ich["rolle"] != "Inhaber":
                        return self.fehler(403, "Eine Datenauskunft darf nur der Inhaber erstellen.")
                    kid = int(re.sub(r"[^0-9]", "", pfad.rsplit("/", 1)[-1].split(".")[0]) or 0)
                    k = db.kunde(kid)
                    if not k:
                        return self.fehler(404, "Unbekannter Kunde.")
                    datei = doku.auskunft_pdf(db, kid, Path(tmp) / f"Datenauskunft_{k['kdnr']}.pdf")
                    schreibe_protokoll(db.con, ich["anzeigename"], "Datenauskunft erstellt", k["kdnr"])
                    db.con.commit()
                daten = datei.read_bytes()
            self.senden(200, daten, "application/pdf", {"Content-Disposition": f'inline; filename="{datei.name}"'})
        finally:
            db.con.close()

    def bericht(self, teil, ich):
        jahr, _, endung = teil.partition(".")
        if not (jahr.isdigit() and len(jahr) == 4):
            return self.fehler(404, "Unbekanntes Jahr.")
        db = neue_db()
        try:
            d = db.bericht_daten(jahr)
            if endung == "csv":
                return self.senden(200, kern.bericht_csv(d), "text/csv; charset=utf-8",
                                   {"Content-Disposition": f'attachment; filename="Einnahmen_Ausgaben_{jahr}.csv"'})
            with tempfile.TemporaryDirectory() as tmp:
                daten = kern.erzeuge_bericht_pdf(d, Path(tmp) / "b.pdf").read_bytes()
            self.senden(200, daten, "application/pdf", {"Content-Disposition": f'inline; filename="Umsatzuebersicht_{jahr}.pdf"'})
        finally:
            db.con.close()

    def beleg_holen(self, teil):
        try:
            aid = int(teil.split("/")[0].split(".")[0])
        except ValueError:
            return self.fehler(404, "Unbekannter Beleg.")
        db = neue_db()
        try:
            a = db.ausgabe(aid)
        finally:
            db.con.close()
        if not a or not a["beleg_datei"]:
            return self.fehler(404, "Zu dieser Ausgabe ist kein Beleg hinterlegt.")
        p = beleg_pfad(a["beleg_datei"])
        if not p.exists():
            return self.fehler(404, "Die Belegdatei fehlt auf dem Pi.")
        if p.suffix.lower() == ".xml" and "roh=1" not in (urllib.parse.urlparse(self.path).query or ""):
            # E-Rechnung: lesbar anzeigen (die XML-Datei selbst gibt es mit ?roh=1)
            try:
                d = kern.xrechnung_lesen(p.read_bytes())
                return self.senden(200, kern.xrechnung_html(d, f"E-Rechnung {d.get('nr', '')}").encode("utf-8"),
                                   "text/html; charset=utf-8")
            except ValueError:
                pass
        typ = {v: k for k, v in BELEG_TYPEN.items()}.get(p.suffix.lower(), "application/octet-stream")
        self.senden(200, p.read_bytes(), typ, {"Content-Disposition": f'inline; filename="{p.name}"'})

    def beleg_hochladen(self, teil, ich):
        if ich["rolle"] not in ("Inhaber", "Mitarbeiter"):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
        try:
            aid = int(teil)
        except ValueError:
            return self.fehler(404, "Unbekannte Ausgabe.")
        typ = (self.headers.get("Content-Type") or "").split(";")[0].strip().lower()
        endung = BELEG_TYPEN.get(typ)
        if not endung:
            return self.fehler(400, "Bitte ein Foto (JPG, PNG, HEIC), eine PDF-Datei oder eine E-Rechnung (XML) wählen.")
        n = int(self.headers.get("Content-Length") or 0)
        if n <= 0 or n > 20_000_000:
            return self.fehler(400, "Die Datei ist leer oder größer als 20 MB.")
        daten = self.rfile.read(n)
        if endung == ".xml":
            try:
                kern.xrechnung_lesen(daten)       # nur echte E-Rechnungen annehmen
            except ValueError as ex:
                return self.fehler(400, str(ex))
        with schreib_sperre:
            db = neue_db()
            try:
                a = db.ausgabe(aid)
                if not a:
                    return self.fehler(404, "Unbekannte Ausgabe.")
                ordner = kern.monatsordner(belege_ordner(), a["datum"])
                slug = re.sub(r"[^A-Za-z0-9]+", "-", a["lieferant"]).strip("-")[:30] or "Beleg"
                ziel = ordner / f"{a['datum']}_{aid}_{slug}{endung}"
                if a["beleg_datei"]:
                    beleg_beiseite(a["beleg_datei"], "_ersetzt")
                tmp = ziel.with_suffix(".tmp")
                tmp.write_bytes(daten)
                tmp.replace(ziel)
                rel = str(ziel.relative_to(belege_ordner()))
                db.setze_beleg(aid, rel)
                schreibe_protokoll(db.con, ich["anzeigename"], "Beleg hinterlegt" if not a["beleg_datei"] else "Beleg ersetzt",
                                   f"{kern.datum_de(a['datum'])} {a['lieferant']}", ziel.name)
                db.con.commit()
            finally:
                db.con.close()
        self.senden(200, {"ok": True, "datei": rel})

    def versand_etikett_hochladen(self, teil, ich):
        """Paketschein (PDF/PNG/JPG), den man bei DHL, Hermes oder DPD gekauft hat, zur Rechnung legen.
        Er wird danach auf die Etikett-Hälfte des A4-Versandblatts gesetzt."""
        if ich["rolle"] not in ("Inhaber", "Mitarbeiter"):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
        try:
            rid = int(teil)
        except ValueError:
            return self.fehler(404, "Unbekannte Rechnung.")
        q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        dienst = (q.get("dienst") or [""])[0] or None
        ausschnitt = (q.get("ausschnitt") or ["auto"])[0]
        n = int(self.headers.get("Content-Length") or 0)
        if n <= 0 or n > kern.ETIKETT_MAX:
            return self.fehler(400, "Die Datei ist leer oder größer als 15 MB.")
        daten = self.rfile.read(n)
        try:
            endung = kern.etikett_typ_pruefen(daten, self.headers.get("Content-Type"))
        except ValueError as ex:
            return self.fehler(400, str(ex))
        with schreib_sperre:
            db = neue_db()
            db.benutzer = ich["anzeigename"]
            try:
                r = db.rechnung(rid)
                if not r:
                    return self.fehler(404, "Unbekannte Rechnung.")
                ordner = kern.versand_ordner()
                name = f"{re.sub(r'[^A-Za-z0-9_-]', '_', r['nr'])}_{dt.datetime.now():%Y%m%d-%H%M%S}{endung}"
                ziel = ordner / name
                tmp = ziel.with_suffix(".tmp")
                tmp.write_bytes(daten)
                tmp.replace(ziel)
                try:
                    belege_pdf.etikett_bild(ziel, ausschnitt if ausschnitt in kern.ETIKETT_AUSSCHNITTE else "auto")  # lesbar?
                    alt = db.sendung(rid) or {}
                    db.versand_speichern(rid, dienst or alt.get("dienst") or db.einstellungen().get("versand_dienst") or "DHL",
                                         alt.get("sendungsnummer") or "", ausschnitt)
                    vorher = db.versand_etikett_setzen(rid, name)
                except ValueError as ex:
                    ziel.unlink(missing_ok=True)
                    return self.fehler(400, str(ex))
                if vorher and vorher != name:
                    (ordner / vorher).unlink(missing_ok=True)
                schreibe_protokoll(db.con, ich["anzeigename"], "Paketschein eingelesen", r["nr"],
                                   f"{db.sendung(rid)['dienst']}, {kern.ETIKETT_AUSSCHNITTE.get(ausschnitt, ausschnitt)}")
                db.con.commit()
            finally:
                db.con.close()
        self.senden(200, {"ok": True})

    def sicherung(self, ich):
        db = neue_db()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                ziel = Path(tmp) / "kopie.db"
                bk = sqlite3.connect(ziel)
                with bk:
                    db.con.backup(bk)
                bk.close()
                daten = ziel.read_bytes()
            schreibe_protokoll(db.con, ich["anzeigename"], "Sicherung heruntergeladen")
            db.con.commit()
        finally:
            db.con.close()
        name = f"druckverwaltung_{dt.datetime.now():%Y-%m-%d_%H-%M}.db"
        self.senden(200, daten, "application/octet-stream", {"Content-Disposition": f'attachment; filename="{name}"'})

    def update_hochladen(self, ich):
        """Update-Paket annehmen (nur Inhaber, mit Passwort). Installiert wird es vom getrennten Systemdienst
        druckverwaltung-update (root), der auf die Datei auftrag.json wartet – der Server selbst hat keine Admin-Rechte."""
        if ich["rolle"] != "Inhaber":
            return self.fehler(403, "Updates darf nur der Inhaber einspielen.")
        if EINZELPLATZ:
            return self.fehler(400, "Ohne Raspberry Pi wird eine neue Version einfach mit Setup.bat aus dem neuen Paket installiert.")
        n = int(self.headers.get("Content-Length") or 0)
        if n <= 0 or n > kern.UPDATE_MAX:
            return self.fehler(400, "Die Datei ist leer oder zu groß.")
        try:
            import base64
            pw = base64.b64decode(self.headers.get("X-Passwort") or "").decode("utf-8")
        except Exception:
            pw = ""
        daten = self.rfile.read(n)
        db = neue_db()
        try:
            b = db.con.execute("SELECT * FROM benutzer WHERE id=?", (ich["id"],)).fetchone()
            if not pw_pruefen(b, pw):
                time.sleep(1.5)
                return self.fehler(400, "Das Passwort stimmt nicht.")
            st = update_status_lesen()
            if st.get("zustand") in ("wartet", "laeuft") and time.time() - st.get("seit", 0) < 1800:
                return self.fehler(409, "Es läuft bereits ein Update. Bitte warten.")
            try:
                info = kern.update_paket_pruefen(daten)
            except ValueError as ex:
                return self.fehler(400, str(ex))
            if kern.version_tupel(info["version"]) < kern.version_tupel(VERSION):
                return self.fehler(400, f"Das Paket hat Version {info['version']}, auf dem Pi läuft schon {VERSION}. "
                                        "Ältere Versionen werden nicht eingespielt.")
            u = update_ordner()
            u.mkdir(parents=True, exist_ok=True)
            tmp = u / "paket.zip.teil"
            tmp.write_bytes(daten)
            os.replace(tmp, u / "paket.zip")
            update_status_schreiben("wartet", f"Version {info['version']} wird gleich installiert …", version=info["version"])
            auftrag = {"version": info["version"], "von": ich["anzeigename"], "zeit": dt.datetime.now().isoformat(timespec="seconds")}
            (u / "auftrag.json.teil").write_text(json.dumps(auftrag), encoding="utf-8")
            os.replace(u / "auftrag.json.teil", u / "auftrag.json")   # erst jetzt startet der Update-Dienst
            with db.con:
                schreibe_protokoll(db.con, ich["anzeigename"], "Update hochgeladen", f"Version {info['version']}",
                                   f"vorher {VERSION}")
        finally:
            db.con.close()
        return self.senden(200, {"ok": True, "version": info["version"], "vorher": VERSION})

    # ---- POST ----
    def do_POST(self):
        try:
            pfad = self.path.split("?", 1)[0]
            if pfad == "/api/login":
                return self.login()
            if pfad == "/api/logout":
                return self.senden(200, {"ok": True}, kopf={"Set-Cookie": "dv=; Path=/; Max-Age=0; HttpOnly; SameSite=Strict"})
            ich = self.angemeldeter_benutzer()
            if not ich:
                return self.fehler(401, "Bitte anmelden.")
            if pfad == "/api/rpc":
                return self.rpc(ich)
            if pfad.startswith("/api/beleg/"):
                return self.beleg_hochladen(pfad[len("/api/beleg/"):], ich)
            if pfad.startswith("/api/versand_etikett/"):
                return self.versand_etikett_hochladen(pfad[len("/api/versand_etikett/"):], ich)
            if pfad == "/api/3mf_lesen":
                # Bambu-Studio-Datei lesen (nur zum Ausfüllen einer Rechnungsposition – gespeichert wird nichts)
                if ich["rolle"] not in ("Inhaber", "Mitarbeiter"):
                    return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
                n = int(self.headers.get("Content-Length") or 0)
                if n <= 0 or n > 200_000_000:
                    return self.fehler(400, "Die Datei ist leer oder größer als 200 MB.")
                name = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query).get("name", [""])[0][:200]
                try:
                    d = kern.bambu_3mf_lesen(self.rfile.read(n), name)
                except ValueError as ex:
                    return self.fehler(400, str(ex))
                db = neue_db()
                try:
                    mats = db.materialien()
                finally:
                    db.con.close()
                for pl in d["platten"]:
                    f = pl["filamente"][0] if pl["filamente"] else {}
                    pl["material_id"] = kern.material_vorschlag(mats, f.get("typ"), f.get("farbe"))
                    pl["zeit"] = kern.druckzeit_text(pl["minuten"])
                return self.senden(200, d)
            if pfad == "/api/server_beenden":
                # Einzelplatz: Server für die Wiederherstellung einer Sicherung anhalten (nur am PC selbst, nur Inhaber)
                if not EINZELPLATZ or self.client_address[0] not in ("127.0.0.1", "::1") or ich["rolle"] != "Inhaber":
                    return self.fehler(403, "Nicht erlaubt.")
                self.senden(200, {"ok": True})
                threading.Thread(target=lambda: (time.sleep(0.5), SRV.shutdown()), daemon=True).start()
                return
            if pfad == "/api/update_hochladen":
                return self.update_hochladen(ich)
            if pfad == "/api/erechnung_lesen":
                # E-Rechnung eines Lieferanten lesen (nur zum Vorausfüllen – gespeichert wird nichts)
                if ich["rolle"] not in ("Inhaber", "Mitarbeiter"):
                    return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
                n = int(self.headers.get("Content-Length") or 0)
                if n <= 0 or n > 5_000_000:
                    return self.fehler(400, "Die Datei ist leer oder zu groß.")
                try:
                    d = kern.xrechnung_lesen(self.rfile.read(n))
                except ValueError as ex:
                    return self.fehler(400, str(ex))
                d["beschreibung"] = kern.xrechnung_beschreibung(d)
                return self.senden(200, d)
            self.fehler(404, "Unbekannte Adresse.")
        except json.JSONDecodeError:
            self.fehler(400, "Ungültige Anfrage.")
        except Exception as ex:
            log("FEHLER " + "".join(traceback.format_exception(ex)))
            self.fehler(500, "Interner Fehler auf dem Server.")

    def login(self):
        ip = self.client_address[0]
        if zu_viele_versuche(ip):
            return self.fehler(429, "Zu viele Fehlversuche. Bitte 5 Minuten warten.")
        d = self.lese_json()
        name = str(d.get("benutzer", "")).strip()
        if not name:
            return self.fehler(403, "Bitte den Benutzernamen eingeben.")
        db = neue_db()
        try:
            b = db.con.execute("SELECT * FROM benutzer WHERE name=? COLLATE NOCASE", (name,)).fetchone()
            if not pw_pruefen(b, str(d.get("passwort", ""))) or not b["aktiv"]:
                fehlversuch(ip)
                schreibe_protokoll(db.con, name[:30], "Anmeldung fehlgeschlagen", "", f"von {ip}")
                db.con.commit()
                time.sleep(1)
                return self.fehler(403, "Benutzername oder Passwort falsch (oder Konto gesperrt).")
            fehlversuche.pop(ip, None)
            schreibe_protokoll(db.con, b["anzeigename"] or b["name"], "Anmeldung", "", f"von {ip}")
            db.con.commit()
            t = token_fuer(b)
        finally:
            db.con.close()
        self.senden(200, {"ok": True, "token": t, "benutzer": benutzer_info(b)},
                    kopf={"Set-Cookie": f"dv={t}; Path=/; Max-Age=31536000; HttpOnly; SameSite=Strict"})

    def rpc(self, ich):
        d = self.lese_json()
        methode, args = d.get("methode"), d.get("args") or []
        if not isinstance(methode, str) or not isinstance(args, list):
            return self.fehler(400, "Ungültige Anfrage.")
        bekannt = LESEND | SCHREIBEND | set(SONDER) | {"ich", "mail_texte", "mail_texte_beleg", "letzte_sicherung", "konstanten",
                                                       "systemstatus", "stand", "drucker_status"}
        if methode not in bekannt:
            return self.fehler(400, "Unbekannte Funktion.")
        if not darf(ich["rolle"], methode, args):
            return self.fehler(403, f"Dafür fehlt dir die Berechtigung (Rolle: {ich['rolle']}).")
        if methode == "ich":
            return self.senden(200, {"ergebnis": ich})
        if methode == "kategorien":
            return self.senden(200, {"ergebnis": kern.KATEGORIEN})
        if methode == "konstanten":
            return self.senden(200, {"ergebnis": {"zahlungsarten": kern.ZAHLUNGSARTEN, "mahnstufen": kern.MAHNSTUFEN,
                                                  "angebot_status": kern.ANGEBOT_STATUS, "verbrauch_gruende": kern.VERBRAUCH_GRUENDE,
                                                  "logo_modi": kern.LOGO_MODI, "version": VERSION}})
        if methode == "systemstatus":
            return self.senden(200, {"ergebnis": systemstatus()})
        if methode == "drucker_status":
            return self.senden(200, {"ergebnis": PARK.zustaende() if PARK else []})
        if methode == "stand":
            # Änderungsstand: jede Änderung landet im Protokoll – so muss ein Programm nur neu laden, wenn sich etwas getan hat
            db = neue_db()
            try:
                return self.senden(200, {"ergebnis": db.con.execute("SELECT COALESCE(MAX(id), 0) FROM protokoll").fetchone()[0]})
            finally:
                db.con.close()
        if methode == "letzte_sicherung":
            f = kern.daten_ordner() / "letzte_onedrive_sicherung.txt"
            return self.senden(200, {"ergebnis": f.read_text(encoding="utf-8").strip() if f.exists() else None})
        db = neue_db()
        db.benutzer = ich["anzeigename"]
        db.benutzer_id = ich["id"]
        try:
            if methode == "mail_texte":
                return self.senden(200, {"ergebnis": list(kern.mail_texte(db, int(args[0])))})
            if methode == "mail_texte_beleg":
                return self.senden(200, {"ergebnis": list(belege_pdf.mail_texte_beleg(db, str(args[0]), int(args[1])))})
            if methode in SONDER:
                with schreib_sperre:
                    return self.senden(200, {"ergebnis": nach_json(SONDER[methode](db, ich, *args))})
            if methode in SCHREIBEND:
                with schreib_sperre:
                    vorher = vorher_lesen(db, methode, args)
                    if (methode == "setze_status" and ich["rolle"] != "Inhaber" and len(args) > 1 and args[1] == "Versendet"
                            and vorher and vorher.get("status") == "Bezahlt"):
                        return self.fehler(403, "Zahlungen zurücknehmen darf nur der Inhaber.")
                    ergebnis = getattr(db, methode)(*args)
                    if methode == "loesche_ausgabe" and vorher and vorher.get("beleg_datei"):
                        beleg_beiseite(vorher["beleg_datei"], "_geloeschte_Ausgaben")
                    try:
                        protokolliere_aenderung(db, ich["anzeigename"], methode, args, vorher, ergebnis)
                    except Exception as ex:
                        log(f"Protokoll fehlgeschlagen: {ex}")
                archiv = []
                if methode == "setze_status" and len(args) > 1 and args[1] != "Entwurf":
                    archiv.append(("Rechnung", int(args[0])))
                    if args[1] == "Storniert":
                        archiv.append(("Stornorechnung", int(args[0])))
                if methode == "stornieren":
                    archiv += [("Rechnung", int(args[0])), ("Stornorechnung", int(args[0]))]
                if methode == "mahnung_erstellen":
                    archiv.append(("Mahnung", int(ergebnis)))
                if methode == "setze_angebot_status" and len(args) > 1 and args[1] != "Entwurf":
                    archiv.append(("Angebot", int(args[0])))
                for art, bid in archiv:
                    try:
                        archiviere(db, bid, art=art)
                    except Exception as ex:  # Archiv darf das Speichern nie verhindern
                        log(f"Archivieren fehlgeschlagen ({art} {bid}): {ex}")
            else:
                ergebnis = getattr(db, methode)(*args)
            if methode == "versand_speichern":
                ergebnis = {k: v for k, v in ergebnis.items() if k != "vorher"}
            self.senden(200, {"ergebnis": nach_json(ergebnis)})
        except (ValueError, TypeError, KeyError) as ex:
            self.fehler(400, str(ex) or "Ungültige Eingabe.")
        except sqlite3.IntegrityError:
            self.fehler(400, "Das widerspricht vorhandenen Daten (z. B. doppelte Nummer).")
        finally:
            db.con.close()


# --------------------------------------------------------------------------
# Kommandozeile
# --------------------------------------------------------------------------
def konto_einrichten(rolle_standard="Inhaber"):
    """Interaktiv: Konto anlegen oder Passwort eines Kontos neu setzen (Notfall, z. B. Passwort vergessen)."""
    import getpass
    kern.oeffne_db(init=True).con.close()
    migration_benutzer()
    db = neue_db()
    try:
        name = input("Benutzername (z. B. vorname): ").strip()
        pruefe_name(name)
        b = db.con.execute("SELECT * FROM benutzer WHERE name=? COLLATE NOCASE", (name,)).fetchone()
        if b:
            print(f"Konto „{b['name']}“ gibt es schon (Rolle {b['rolle']}) – es wird ein neues Passwort gesetzt.")
        anzeige = (b["anzeigename"] if b else "") or input("Anzeigename (z. B. Vor- und Nachname): ").strip() or name
        while True:
            pw = getpass.getpass("Passwort (mind. 8 Zeichen): ")
            try:
                pruefe_passwortregeln(pw)
            except ValueError as ex:
                print(ex)
                continue
            if getpass.getpass("Passwort wiederholen: ") == pw:
                break
            print("Die Passwörter stimmen nicht überein.")
        salz, h = pw_hash(pw)
        with db.con:
            if b:
                db.con.execute("UPDATE benutzer SET salz=?, hash=?, aktiv=1, version=version+1 WHERE id=?", (salz, h, b["id"]))
                schreibe_protokoll(db.con, "System (Pi)", "Passwort zurückgesetzt", b["name"], "über die Kommandozeile")
            else:
                db.con.execute("INSERT INTO benutzer (name, anzeigename, rolle, salz, hash, erstellt) VALUES (?,?,?,?,?,?)",
                               (name, anzeige, rolle_standard, salz, h, dt.datetime.now().isoformat(timespec="seconds")))
                schreibe_protokoll(db.con, "System (Pi)", "Benutzer angelegt", name, f"Rolle: {rolle_standard}")
        print("Gespeichert.")
    finally:
        db.con.close()


def main():
    ap = argparse.ArgumentParser(description="3D-Druck-Verwaltung Server")
    ap.add_argument("--port", type=int, default=int(os.environ.get("DRUCKVERWALTUNG_PORT", 8080)))
    ap.add_argument("--konto", action="store_true", help="Inhaber-Konto anlegen oder Passwort eines Kontos neu setzen")
    ap.add_argument("--passwort-setzen", action="store_true", help=argparse.SUPPRESS)  # alter Name
    ap.add_argument("--hat-konto", action="store_true", help=argparse.SUPPRESS)
    ap.add_argument("--archivieren", action="store_true", help="Fehlende PDFs verschickter Rechnungen ins Archiv legen")
    ap.add_argument("--https-port", type=int, default=int(os.environ.get("DRUCKVERWALTUNG_HTTPS_PORT", 8443)))
    ap.add_argument("--einzelplatz", action="store_true", help="Ohne Raspberry Pi: läuft auf dem PC, sichert in den OneDrive-Ordner")
    ap.add_argument("--im-netz", action="store_true", help="Einzelplatz: auch für iPad/Handy im Heimnetz erreichbar machen")
    ap.add_argument("--daten", help="Datenordner (statt DRUCKVERWALTUNG_DATEN)")
    a = ap.parse_args()
    if a.daten:
        os.environ["DRUCKVERWALTUNG_DATEN"] = a.daten
    global EINZELPLATZ, SRV
    EINZELPLATZ = a.einzelplatz
    if EINZELPLATZ and sys.stdout is None:   # pythonw.exe hat keine Konsole: Meldungen in eine Logdatei
        sys.stdout = sys.stderr = open(kern.daten_ordner() / "server.log", "a", encoding="utf-8", buffering=1)
    if a.konto or a.passwort_setzen:
        return konto_einrichten()
    kern.oeffne_db(init=True).con.close()  # Tabellen anlegen bzw. aktualisieren
    if migration_benutzer():
        log("Bisheriges Passwort wurde zum Konto „inhaber“ (Rolle Inhaber).")
    if a.hat_konto:
        sys.exit(0 if hat_benutzer() else 1)
    if a.archivieren:
        print(f"{archiviere_alle()} Rechnung(en) neu archiviert.")
        return
    if not hat_benutzer():
        sys.exit("Es gibt noch kein Inhaber-Konto. Bitte zuerst: python3 server.py --konto")
    geheimnis()
    global PARK
    PARK = drucker.Druckerpark(kern.daten_ordner(), log)
    PORTS["http"] = a.port
    adresse = "127.0.0.1" if EINZELPLATZ and not a.im_netz else "0.0.0.0"
    srv = ThreadingHTTPServer((adresse, a.port), Handler)
    srv.daemon_threads = True
    SRV = srv
    if EINZELPLATZ:
        log(f"Einzelplatz-Modus ({'auch im Heimnetz erreichbar' if a.im_netz else 'nur auf diesem PC'})")
        threading.Thread(target=sicherungs_takt, daemon=True).start()
    log(f"3D-Druck-Verwaltung {VERSION} läuft auf Port {a.port}, Daten: {kern.daten_ordner()}")
    tls = kern.daten_ordner() / "tls"
    if (tls / "server.crt").exists() and (tls / "server.key").exists():
        import ssl
        ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        ctx.minimum_version = ssl.TLSVersion.TLSv1_2
        ctx.load_cert_chain(tls / "server.crt", tls / "server.key")
        sicher = ThreadingHTTPServer(("0.0.0.0", a.https_port), Handler)
        sicher.daemon_threads = True
        sicher.socket = ctx.wrap_socket(sicher.socket, server_side=True)
        threading.Thread(target=sicher.serve_forever, daemon=True).start()
        PORTS["https"] = a.https_port
        log(f"Verschlüsselte Verbindung (HTTPS) auf Port {a.https_port}")
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
