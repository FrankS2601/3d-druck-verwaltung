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

VERSION = "3.54"
WEB = HIER / "web"
MIME = {".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".mjs": "text/javascript; charset=utf-8", ".css": "text/css; charset=utf-8",
        ".png": "image/png", ".webmanifest": "application/manifest+json", ".ico": "image/x-icon", ".svg": "image/svg+xml"}

# Methoden der Datenbank, die Web-App und Windows-Programm aufrufen dürfen
LESEND = {"absage_text", "website_fotos", "einstellungen", "kunden", "kunde", "naechste_nr", "materialien", "material", "kalkuliere", "rechnungen",
          "rechnung", "positionen", "naechste_rechnungsnr", "statistik", "ausgaben", "ausgabe", "jahre", "bericht_daten",
          "kategorien", "zahlungen", "mahnungen", "mahnung", "angebote", "angebot", "angebot_positionen", "naechste_angebotsnr",
          "materialbuchungen", "kunde_loeschbar", "dhl_daten", "versand_daten",
          "briefe", "brief", "briefvorlagen", "naechste_briefnr", "kunde_anschrift", "versandarten", "euer_daten", "kontoauszug_offen", "widerruf_arten",
          "einkaufsliste", "auftragstafel", "auftragsdateien", "lagerartikel", "lagerartikel_eins", "lagerbuchungen",
          "naechste_artnr", "wartung_uebersicht",
          "fahrten", "fahrt", "fahrtziele", "fahrt_vorschlaege", "fahrt_kunde_info", "fahrtenbuch_daten",
          "arbeitszeiten", "auftrag_auswertung", "arbeitszeit_jahr", "ku_pruefung", "auswertung", "druckdauer", "anfragen", "anfrage"}
SCHREIBEND = {"speichere_einstellungen", "speichere_kunde", "loesche_kunde", "speichere_material", "spulen_nachkaufen",
              "loesche_material", "speichere_rechnung", "setze_status", "loesche_rechnung", "speichere_ausgabe",
              "loesche_ausgabe", "zahlung_erfassen", "zahlung_loeschen", "stornieren", "mahnung_erstellen", "mahnung_versendet",
              "speichere_angebot", "setze_angebot_status", "loesche_angebot", "angebot_in_rechnung", "materialbuchung",
              "bestand_korrigieren", "materialkauf", "kunde_anonymisieren", "importieren", "versand_speichern",
              "versand_etikett_entfernen", "speichere_brief", "loesche_brief", "brief_versendet",
              "speichere_briefvorlage", "loesche_briefvorlage", "speichere_versandart", "loesche_versandart",
              "kontoauszug_einlesen", "kontoauszug_buchen",
              "material_bestellt", "wareneingang", "auftrag_stufe", "als_angebot_kopieren", "auftragsdatei_loeschen", "auftragsdatei_website",
              "speichere_lagerartikel", "loesche_lagerartikel", "lager_zugang", "lager_korrektur",
              "wartung_erledigt", "speichere_wartung", "loesche_wartung", "druckerstunden_setzen",
              "speichere_fahrt", "loesche_fahrt", "speichere_fahrtziel", "loesche_fahrtziel", "fahrt_vorschlag_ignorieren",
              "arbeitszeit_speichern", "arbeitszeit_loeschen", "auftrag_drucker", "auftrag_verschieben",
              "anfrage_status", "anfrage_zu_angebot"}
NUR_INHABER = {"speichere_versandart", "loesche_versandart", "speichere_einstellungen", "stornieren", "zahlung_loeschen", "kunde_anonymisieren", "importieren", "neu_beginnen"}
ROLLEN = ["Inhaber", "Mitarbeiter", "Nur ansehen"]

# 3.23: Einzelrechte. Die Rolle gibt die Grundeinstellung vor; für Mitarbeiter und „Nur ansehen“ kann der Inhaber
# jedes Recht einzeln geben oder nehmen (auch Inhaber-Rechte). Das Inhaber-Konto hat immer alle Rechte.
RECHTE = [
    ("kunden", "Kunden", "Kunden anlegen und ändern"),
    ("kunden_loeschen", "Kunden", "Kunden löschen (ohne Rechnungen)"),
    ("datenschutz", "Kunden", "Datenauskunft und Kundendaten löschen (anonymisieren)"),
    ("kunden_export", "Kunden", "Kundenadressen exportieren (DHL-Adressbuch)"),
    ("angebote", "Belege", "Angebote anlegen, ändern, senden, löschen"),
    ("rechnungen", "Belege", "Rechnungen anlegen, ändern, senden, Entwürfe löschen"),
    ("stornieren", "Belege", "Rechnungen stornieren"),
    ("zahlungen", "Geld", "Zahlungen erfassen und bestätigen"),
    ("zahlungen_loeschen", "Geld", "Zahlungen löschen, Rechnung „wieder offen“"),
    ("mahnungen", "Geld", "Zahlungserinnerungen und Mahnungen erstellen und senden"),
    ("versand", "Versand", "Versand: Paketschein, Sendungsnummer, Versandbestätigung"),
    ("material", "Material", "Material pflegen, Spulen, Verbrauch, Inventur, Lager, Drucker-Wartung"),
    ("ausgaben", "Geld", "Ausgaben erfassen, ändern, löschen, Fahrtenbuch"),
    ("briefe", "Belege", "Briefe schreiben und senden, Briefvorlagen ändern"),
    ("uebersicht", "Geld", "Übersicht: Einnahmen, Ausgaben, Gewinn, Export für die Steuerberatung"),
    ("einstellungen", "Verwaltung", "Einstellungen, Logo, Drucker, Versandarten"),
    ("benutzer", "Verwaltung", "Benutzer und Rechte verwalten"),
    ("protokoll", "Verwaltung", "Änderungsprotokoll ansehen"),
    ("doku", "Verwaltung", "Verfahrensdokumentation"),
    ("sicherung", "Verwaltung", "Sicherung herunterladen, Updates einspielen"),
    ("datenverwaltung", "Verwaltung", "Altdaten importieren, „Neu beginnen“"),
]
ALLE_RECHTE = [r[0] for r in RECHTE]
ROLLEN_RECHTE = {
    "Inhaber": set(ALLE_RECHTE),
    "Mitarbeiter": {"kunden", "kunden_loeschen", "angebote", "rechnungen", "zahlungen", "mahnungen", "versand", "material",
                    "ausgaben", "briefe", "uebersicht"},
    "Nur ansehen": {"uebersicht", "protokoll", "doku"},
}
METHODE_RECHT = {
    "speichere_kunde": "kunden", "loesche_kunde": "kunden_loeschen", "kunde_anonymisieren": "datenschutz",
    "speichere_material": "material", "loesche_material": "material", "spulen_nachkaufen": "material",
    "materialbuchung": "material", "bestand_korrigieren": "material", "materialkauf": "material",
    "speichere_rechnung": "rechnungen", "loesche_rechnung": "rechnungen",
    "speichere_ausgabe": "ausgaben", "loesche_ausgabe": "ausgaben",
    "zahlung_erfassen": "zahlungen", "zahlung_loeschen": "zahlungen_loeschen", "stornieren": "stornieren",
    "mahnung_erstellen": "mahnungen", "mahnung_versendet": "mahnungen",
    "speichere_angebot": "angebote", "setze_angebot_status": "angebote", "loesche_angebot": "angebote",
    "importieren": "datenverwaltung", "neu_beginnen": "datenverwaltung",
    "versand_speichern": "versand", "versand_etikett_entfernen": "versand",
    "speichere_brief": "briefe", "loesche_brief": "briefe", "brief_versendet": "briefe",
    "speichere_briefvorlage": "briefe", "loesche_briefvorlage": "briefe",
    "speichere_einstellungen": "einstellungen", "speichere_versandart": "einstellungen", "loesche_versandart": "einstellungen",
    "drucker_speichern": "einstellungen", "benutzer_liste": "benutzer", "benutzer_speichern": "benutzer",
    "protokoll": "protokoll", "bericht_daten": "uebersicht", "drucker_liste": "einstellungen",
    "euer_daten": "uebersicht", "kontoauszug_einlesen": "zahlungen", "kontoauszug_offen": "zahlungen",
    # 3.27
    "material_bestellt": "material", "speichere_lagerartikel": "material", "loesche_lagerartikel": "material",
    "lager_zugang": "material", "lager_korrektur": "material", "wartung_erledigt": "material", "speichere_wartung": "material",
    "loesche_wartung": "material", "druckerstunden_setzen": "material", "als_angebot_kopieren": "angebote",
    # 3.28: Fahrtenbuch (bucht Ausgaben)
    "speichere_fahrt": "ausgaben", "loesche_fahrt": "ausgaben", "speichere_fahrtziel": "ausgaben", "loesche_fahrtziel": "ausgaben",
    "fahrt_vorschlag_ignorieren": "ausgaben",
}


def rechte_von(b):
    """Wirksame Rechte eines Benutzerkontos (Datenbankzeile oder dict)."""
    rolle = b["rolle"]
    if rolle == "Inhaber":
        return set(ALLE_RECHTE)
    roh = b["rechte"] if "rechte" in b.keys() else None
    if roh:
        try:
            return {r for r in json.loads(roh) if r in ALLE_RECHTE}
        except ValueError:
            pass
    return set(ROLLEN_RECHTE.get(rolle, set()))


def hat(ich, recht):
    return recht in (ich.get("rechte") or ())
schreib_sperre = threading.Lock()


def darf(ich, methode, args=()):
    """Rechte je Benutzer (3.23: Einzelrechte) – wird bei JEDER Anfrage auf dem Server geprüft."""
    if methode in ("bericht_daten", "euer_daten", "auswertung"):
        return hat(ich, "uebersicht")
    if methode in ("fahrten", "fahrt", "fahrt_vorschlaege", "fahrtenbuch_daten"):
        return hat(ich, "ausgaben") or hat(ich, "uebersicht")
    if methode == "kontoauszug_offen":
        return hat(ich, "zahlungen")
    if methode == "kontoauszug_buchen":
        # 3.25: Zahlungen zuordnen braucht „Zahlungen“, Abgänge als Ausgabe buchen zusätzlich „Ausgaben“
        arten = {a.get("art") for a in (args[0] if args and isinstance(args[0], list) else []) if isinstance(a, dict)}
        return hat(ich, "zahlungen") and ("ausgabe" not in arten or hat(ich, "ausgaben"))
    if methode in LESEND or methode in ("ich", "mail_texte", "mail_texte_beleg", "mail_absender", "letzte_sicherung", "passwort_aendern",
                                         "konstanten", "systemstatus", "stand", "drucker_status", "rechte_liste", "warteschlange"):
        return True
    if methode in ("arbeitszeit_speichern", "arbeitszeit_loeschen"):     # 3.38
        return hat(ich, "rechnungen") or hat(ich, "angebote")
    if methode in ("ntfy_test", "sicherung_pruefen"):
        return hat(ich, "einstellungen")
    if methode in ("onedrive_sicherungen", "wiederherstellung_status"):     # 3.39
        return hat(ich, "sicherung")
    if methode == "drucker_licht":       # 3.35
        return hat(ich, "material") or hat(ich, "einstellungen")
    if methode == "wareneingang":
        mit_ausgabe = bool(len(args) > 1 and isinstance(args[1], dict) and args[1].get("als_ausgabe"))
        return hat(ich, "material") and (not mit_ausgabe or hat(ich, "ausgaben"))
    if methode in ("anfragen", "anfrage", "anfrage_status"):          # 3.43
        return hat(ich, "angebote") or hat(ich, "rechnungen")
    if methode == "anfrage_zu_angebot":
        return hat(ich, "angebote")
    if methode in ("website_status", "website_abrufen"):
        return hat(ich, "einstellungen")
    if methode in ("auftragsdatei_website", "website_fotos"):         # 3.50: Galerie der Website
        return hat(ich, "einstellungen")
    if methode in ("auftrag_stufe", "auftragsdatei_loeschen", "auftrag_drucker", "auftrag_verschieben"):
        return hat(ich, "rechnungen") or hat(ich, "angebote") or hat(ich, "versand")
    if methode == "angebot_in_rechnung":
        return hat(ich, "angebote") and hat(ich, "rechnungen")
    if methode == "setze_status":
        ziel = args[1] if len(args) > 1 else ""
        return hat(ich, "stornieren" if ziel == "Storniert" else "rechnungen")
    recht = METHODE_RECHT.get(methode)
    return bool(recht) and hat(ich, recht)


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
             "belegnr": "Beleg-Nr.", "empfaenger": "Empfänger", "betreff": "Betreff", "text": "Text"}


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
    elif methode == "speichere_brief":
        b = zeile(db.brief(ergebnis))
        objekt = f"{b['nr']} {b['betreff']}"
        empf = (b["empfaenger"].splitlines() or [""])[0]
        if vorher:
            diff = unterschiede({k: vorher.get(k) for k in ("datum", "empfaenger", "betreff", "text")},
                                {k: b.get(k) for k in ("datum", "empfaenger", "betreff", "text")})
            if diff:
                schreibe_protokoll(con, wer, "Brief geändert", objekt, diff)
        else:
            schreibe_protokoll(con, wer, "Brief angelegt", objekt, f"an {empf}")
    elif methode == "loesche_brief" and vorher:
        schreibe_protokoll(con, wer, "Brief gelöscht", f"{vorher['nr']} {vorher['betreff']}")
    elif methode == "brief_versendet" and vorher and not vorher.get("versendet_am"):
        schreibe_protokoll(con, wer, "Brief versendet", f"{vorher['nr']} {vorher['betreff']}")
    elif methode == "speichere_briefvorlage":
        schreibe_protokoll(con, wer, "Briefvorlage gespeichert", str(args[0].get("name") or ""))
    elif methode == "loesche_briefvorlage" and vorher:
        schreibe_protokoll(con, wer, "Briefvorlage gelöscht", vorher["name"])
    elif methode == "speichere_versandart":
        schreibe_protokoll(con, wer, "Versandart gespeichert", str(args[0].get("name") or ""),
                           f"{args[0].get('dienst')}, {kern.euro(kern.zahl(args[0].get('preis'), 0))}")
    elif methode == "loesche_versandart":
        schreibe_protokoll(con, wer, "Versandart gelöscht", f"Nr. {args[0]}")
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
    elif methode == "material_bestellt":
        m = db.material(args[0])
        schreibe_protokoll(con, wer, "Material bestellt" if kern.zahl(args[1], 0) > 0 else "Bestell-Merker entfernt",
                           f"{m['matnr']} {m['bezeichnung']}" if m else "", f"{args[1]} Spule(n)" if kern.zahl(args[1], 0) > 0 else "")
    elif methode == "wareneingang":
        m = db.material(args[0])
        schreibe_protokoll(con, wer, "Wareneingang Filament", f"{m['matnr']} {m['bezeichnung']}" if m else "",
                           f"{args[1].get('anzahl')} Spule(n)" + (f", Ausgabe {kern.euro(kern.zahl(args[1].get('betrag')))}"
                                                                  if args[1].get("als_ausgabe") else ""))
    elif methode == "anfrage_zu_angebot":
        schreibe_protokoll(con, wer, "Angebot aus Anfrage", f"Angebot {ergebnis['nr']}",
                           "neuer Kunde angelegt" if ergebnis.get("kunde_neu") else "")
    elif methode == "anfrage_status":
        schreibe_protokoll(con, wer, "Anfrage", ergebnis, f"→ {args[1]}" + (f" ({args[2]})" if len(args) > 2 and args[2] else ""))
    elif methode == "auftrag_drucker":
        schreibe_protokoll(con, wer, "Warteschlange", f"{'Angebot' if args[0] == 'angebot' else 'Rechnung'} {ergebnis}",
                           f"→ {args[2]}" if args[2] else "Drucker entfernt")
    elif methode == "auftrag_stufe":
        schreibe_protokoll(con, wer, "Auftragstafel", f"{'Angebot' if args[0] == 'angebot' else 'Rechnung'} {ergebnis}", f"→ {args[2]}")
    elif methode == "als_angebot_kopieren":
        a = db.angebot(ergebnis)
        schreibe_protokoll(con, wer, "Nachbestellung angelegt", f"Angebot {a['nr']}",
                           f"aus {'Rechnung' if args[0] == 'rechnung' else 'Angebot'} Nr. {args[1]}")
    elif methode == "auftragsdatei_loeschen":
        schreibe_protokoll(con, wer, "Auftragsdatei gelöscht", "", ergebnis)
        _galerie_bald()
    elif methode == "auftragsdatei_website":
        schreibe_protokoll(con, wer, "Foto für Website freigegeben" if args[1] else "Foto von Website genommen",
                           ergebnis.get("name") or "", ergebnis.get("website_titel") or "")
        _galerie_bald()
    elif methode in ("speichere_lagerartikel", "loesche_lagerartikel", "lager_zugang", "lager_korrektur"):
        lid = ergebnis if methode == "speichere_lagerartikel" else args[0]
        a = db.lagerartikel_eins(lid)
        name = f"{a['artnr']} {a['bezeichnung']}" if a else ""
        text = {"speichere_lagerartikel": ("Lagerartikel gespeichert", ""),
                "loesche_lagerartikel": ("Lagerartikel " + str(ergebnis), ""),
                "lager_zugang": ("Lagerzugang", f"+{kern.zahl_de(ergebnis, 0)} Stück"),
                "lager_korrektur": ("Lager-Inventur", f"{'+' if (ergebnis or 0) > 0 else ''}{kern.zahl_de(ergebnis or 0, 0)} Stück")}[methode]
        schreibe_protokoll(con, wer, text[0], name, text[1])
    elif methode == "speichere_fahrt":
        f = db.fahrt(ergebnis)
        schreibe_protokoll(con, wer, "Fahrt " + ("geändert" if args[1:] and args[1] else "eingetragen"),
                           f"{kern.datum_de(f['datum'])} {f['ziel']}", f"{f['zweck']}, {kern.zahl_de(f['km'], 1)} km")
    elif methode == "loesche_fahrt":
        schreibe_protokoll(con, wer, "Fahrt gelöscht", ergebnis, "")
    elif methode in ("speichere_fahrtziel", "loesche_fahrtziel"):
        schreibe_protokoll(con, wer, "Fahrtziel " + ("gespeichert" if methode == "speichere_fahrtziel" else "entfernt"),
                           (args[0].get("name") if isinstance(args[0], dict) else ""), "")
    elif methode == "fahrt_vorschlag_ignorieren":
        schreibe_protokoll(con, wer, "Paketfahrt-Vorschlag ausgeblendet", str(args[0]), "")
    elif methode in ("wartung_erledigt", "speichere_wartung", "loesche_wartung", "druckerstunden_setzen"):
        if methode == "wartung_erledigt":
            schreibe_protokoll(con, wer, "Wartung erledigt", ergebnis, "")
        elif methode == "druckerstunden_setzen":
            schreibe_protokoll(con, wer, "Druckstunden gesetzt", args[0], f"{kern.zahl_de(ergebnis, 1)} h → {args[1]} h")
        else:
            schreibe_protokoll(con, wer, "Wartungsaufgabe " + ("gespeichert" if methode == "speichere_wartung" else "entfernt"), "", "")
    elif methode == "kontoauszug_einlesen" and ergebnis:
        schreibe_protokoll(con, wer, "Kontoauszug eingelesen", str(args[1] or "").replace("\\", "/").rsplit("/", 1)[-1][:80] if len(args) > 1 else "",
                           f"{len(ergebnis['umsaetze'])} Umsätze, davon {ergebnis['neu']} neu")
    elif methode == "kontoauszug_buchen" and ergebnis:
        teile = [f"{ergebnis['zahlungen']} Zahlung(en)", f"{ergebnis['ausgaben']} Ausgabe(n)", f"{ergebnis['ignoriert']} privat/ignoriert"]
        schreibe_protokoll(con, wer, "Kontoauszug abgeglichen", "", ", ".join(teile) +
                           (": " + "; ".join(ergebnis["details"]) if ergebnis["details"] else ""))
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
        if methode == "speichere_brief" and len(args) > 1 and args[1]:
            return zeile(db.brief(args[1]))
        if methode in ("loesche_brief", "brief_versendet"):
            return zeile(db.brief(args[0]))
        if methode == "loesche_briefvorlage":
            r = db.con.execute("SELECT * FROM briefvorlagen WHERE id=?", (args[0],)).fetchone()
            return dict(r) if r else None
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
    if art == "Quittung":     # 3.54: Quittung einer Barzahlung – einmal erzeugt, dann archiviert
        z = db.con.execute("SELECT datum, betrag FROM zahlungen WHERE id=?", (bid,)).fetchone()
        if not z or z["betrag"] <= 0:
            return None
        return kern.monatsordner(archiv_ordner(), z["datum"]) / belege_pdf.quittung_daten(db, bid)["dateiname"]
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
    # 3.38: Prüfung der Sicherung und Kleinunternehmer-Grenze
    p = pruefung_lesen()
    st["pruefung"] = p
    if p and not p.get("ok") and not p.get("laeuft"):
        warnungen.append(f"Prüfung der OneDrive-Sicherung ({p.get('zeit', '')}): {p.get('meldung', 'fehlgeschlagen')}")
    try:
        db = neue_db()
        try:
            warnungen += db.ku_pruefung()["warnungen"]
        finally:
            db.con.close()
    except Exception:
        pass
    st["warnungen"] = warnungen
    return st


# --------------------------------------------------------------------------
# 3.38: Benachrichtigungen aufs Handy (ntfy) – ohne Kundennamen, das Thema ist nur durch seinen Namen geschützt
# --------------------------------------------------------------------------
def ntfy_senden(titel, text, prio=3, tags=None, test=False):
    import urllib.request
    db = neue_db()
    try:
        e = db.einstellungen()
    finally:
        db.con.close()
    thema = (e.get("ntfy_thema") or "").strip()
    server = (e.get("ntfy_server") or "https://ntfy.sh").strip().rstrip("/")
    if not thema:
        return False, "Kein Thema eingetragen (Einstellungen → Benachrichtigungen)."
    if not re.fullmatch(r"[A-Za-z0-9_-]{8,64}", thema):
        return False, "Das Thema darf nur Buchstaben, Ziffern, - und _ enthalten (8–64 Zeichen)."
    daten = json.dumps({"topic": thema, "title": titel, "message": text, "priority": prio, "tags": tags or []}).encode("utf-8")
    try:
        req = urllib.request.Request(server, data=daten, headers={"Content-Type": "application/json"}, method="POST")
        with urllib.request.urlopen(req, timeout=15) as r:
            r.read()
        return True, f"Gesendet an {server}/{thema}"
    except Exception as ex:
        if not test:
            log(f"Benachrichtigung nicht gesendet: {ex}")
        return False, f"Senden fehlgeschlagen: {ex}"


def _benachrichtigungen():
    """Alle 20 Sekunden: Druck fertig, Störung/Pause, Sicherung fehlgeschlagen → Nachricht (einmal je Ereignis)."""
    alt = {}
    gemeldet_fehler = {}
    letzte_sicherung = None
    while True:
        time.sleep(20)
        try:
            db = neue_db()
            try:
                e = db.einstellungen()
            finally:
                db.con.close()
            if not (e.get("ntfy_thema") or "").strip():
                continue
            for d in drucker_zustaende():
                name, st = d.get("name", ""), d.get("status")
                vorher = alt.get(name)
                wofuer = f" ({d['auftrag']})" if d.get("auftrag") else ""
                if e.get("ntfy_fertig") == "1" and st == "FINISH" and vorher in ("RUNNING", "PAUSE", "PREPARE"):
                    ntfy_senden(f"{name}: Druck fertig", f"Druck fertig{wofuer} – Druckplatte abnehmen.", 4, ["white_check_mark"])
                if e.get("ntfy_stoerung") == "1" and d.get("verbunden"):
                    neu = set(d.get("fehlercodes") or []) - gemeldet_fehler.get(name, set())
                    texte = {f["code"]: f["text"] for f in d.get("fehler_texte") or []}
                    for c in neu:
                        ntfy_senden(f"{name}: Störung", (texte.get(c) or "Fehler am Drucker") + f" ({c})", 5, ["warning"])
                    gemeldet_fehler[name] = set(d.get("fehlercodes") or [])
                    if st == "FAILED" and vorher not in ("FAILED", None):
                        ntfy_senden(f"{name}: Druck abgebrochen", f"Der Druck wurde abgebrochen{wofuer}.", 5, ["x"])
                    if st == "PAUSE" and vorher != "PAUSE" and (d.get("phase") or "").startswith("Pause"):
                        ntfy_senden(f"{name}: {d['phase']}", f"Der Drucker wartet{wofuer}.", 4, ["pause_button"])
                if d.get("verbunden"):
                    alt[name] = st
            if e.get("ntfy_sicherung") == "1":
                s = systemstatus().get("sicherung") or {}
                if s and not s.get("ok") and s.get("zeit") != letzte_sicherung:
                    ntfy_senden("Sicherung fehlgeschlagen", s.get("meldung") or "Die OneDrive-Sicherung hat nicht geklappt.", 4, ["floppy_disk"])
                letzte_sicherung = s.get("zeit") if s and not s.get("ok") else None
        except Exception as ex:
            log(f"Benachrichtigungen: {ex}")


# --------------------------------------------------------------------------
# 3.38: Sicherung prüfen – lässt sich die OneDrive-Sicherung wirklich zurückspielen?
# --------------------------------------------------------------------------
PRUEF_DATEI = "sicherungspruefung.json"


def pruefung_lesen():
    try:
        return json.loads((kern.daten_ordner() / PRUEF_DATEI).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def _pruefung_schreiben(d):
    p = kern.daten_ordner() / PRUEF_DATEI
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(p)


_PRUEF_SPERRE = threading.Lock()


def sicherung_pruefen():
    """Neueste Datenbank-Sicherung aus OneDrive holen und prüfen; Belege und Rechnungs-PDFs auf Vollständigkeit prüfen."""
    import shutil
    import subprocess
    import tempfile
    if not _PRUEF_SPERRE.acquire(blocking=False):
        return
    jetzt = dt.datetime.now()
    erg = {"zeit": jetzt.strftime("%d.%m.%Y %H:%M"), "zeitstempel": time.time(), "ok": False, "punkte": [], "meldung": ""}
    try:
        _pruefung_schreiben(dict(erg, laeuft=True, meldung="Prüfung läuft …"))
        if EINZELPLATZ:
            return _sicherung_pruefen_einzelplatz(erg, jetzt)
        rclone = shutil.which("rclone")
        ziel = os.environ.get("RCLONE_ZIEL", "onedrive:3D-Druck-Verwaltung")
        if not rclone:
            raise RuntimeError("rclone ist nicht installiert – OneDrive-Sicherung nicht eingerichtet?")
        def rc(*args, timeout=900):
            return subprocess.run([rclone, *args], capture_output=True, text=True, timeout=timeout)
        r = rc("lsf", "-R", "--files-only", "--include", "daten_*.db", f"{ziel}/Sicherungen")
        if r.returncode != 0:
            raise RuntimeError("OneDrive nicht erreichbar: " + (r.stderr.strip().splitlines() or ["?"])[-1][:200])
        dateien = [z.strip() for z in r.stdout.splitlines() if z.strip().endswith(".db")]
        if not dateien:
            raise RuntimeError("In OneDrive liegt keine Datenbank-Sicherung.")
        neueste = max(dateien, key=lambda z: os.path.basename(z))
        m = re.search(r"(\d{4}-\d{2}-\d{2})", os.path.basename(neueste))
        alter = (jetzt.date() - dt.date.fromisoformat(m.group(1))).days if m else None
        erg["punkte"].append(f"Neueste Sicherung: {os.path.basename(neueste)}" + (f" ({alter} Tag(e) alt)" if alter is not None else ""))
        probleme = []
        if alter is not None and alter > 3:
            probleme.append(f"die neueste Sicherung ist {alter} Tage alt")
        with tempfile.TemporaryDirectory() as tmp:
            test = Path(tmp) / "test.db"
            r = rc("copyto", f"{ziel}/Sicherungen/{neueste}", str(test))
            if r.returncode != 0 or not test.exists():
                raise RuntimeError("Sicherung ließ sich nicht herunterladen.")
            con = sqlite3.connect(str(test))
            try:
                ic = con.execute("PRAGMA integrity_check").fetchone()[0]
                if ic != "ok":
                    probleme.append(f"Datenbank beschädigt ({ic[:80]})")
                zahlen = {t: con.execute(f"SELECT COUNT(*), COALESCE(MAX(id),0) FROM {t}").fetchone() for t in ("rechnungen", "kunden", "ausgaben")}
            finally:
                con.close()
            db = neue_db()
            try:
                for t, (anz, maxid) in zahlen.items():
                    live = db.con.execute(f"SELECT COUNT(*) FROM {t} WHERE id<=?", (maxid,)).fetchone()[0]
                    erg["punkte"].append(f"{t.capitalize()}: {anz} in der Sicherung")
                    if live and anz < live * 0.95:
                        probleme.append(f"in der Sicherung fehlen {t} ({anz} statt {live})")
            finally:
                db.con.close()
            erg["punkte"].append("Datenbank lässt sich öffnen und ist unbeschädigt" if ic == "ok" else "Datenbank beschädigt")
        for lokal, entfernt, name, extra in ((belege_ordner(), f"{ziel}/Belege", "Belege", []),
                                              (archiv_ordner(), f"{ziel}/Rechnungen", "Rechnungs-PDFs", ["--include", "*.{pdf,xml}"])):
            if not Path(lokal).exists():
                continue
            r = rc("check", str(lokal), entfernt, "--one-way", "--size-only", *extra)
            fehlt = len(re.findall(r"not in|ERROR", r.stderr))
            if r.returncode == 0:
                erg["punkte"].append(f"{name}: vollständig in OneDrive")
            else:
                probleme.append(f"{name}: {fehlt or 'einige'} Datei(en) fehlen in OneDrive")
        erg["ok"] = not probleme
        erg["meldung"] = "Sicherung in Ordnung – sie ließe sich zurückspielen." if not probleme else "; ".join(probleme)
    except Exception as ex:
        erg["meldung"] = str(ex)[:300]
    finally:
        _pruefung_schreiben(erg)
        _PRUEF_SPERRE.release()
        if not erg["ok"]:
            log(f"Sicherungsprüfung: {erg['meldung']}")
            try:
                db = neue_db()
                try:
                    an = db.einstellungen().get("ntfy_sicherung") == "1"
                finally:
                    db.con.close()
                if an:
                    ntfy_senden("Sicherung nicht in Ordnung", erg["meldung"], 4, ["floppy_disk"])
            except Exception:
                pass


def _sicherung_pruefen_einzelplatz(erg, jetzt):
    """Ohne Raspberry Pi: die Kopie im OneDrive-Ordner dieses PCs prüfen (statt über rclone)."""
    od = onedrive_ordner()
    if not od or not (od / "3D-Druck-Verwaltung" / "Sicherungen").is_dir():
        raise RuntimeError("Im OneDrive-Ordner dieses PCs liegt noch keine Sicherung (OneDrive angemeldet?).")
    z = od / "3D-Druck-Verwaltung"
    dateien = sorted((z / "Sicherungen").glob("daten_*.db"))
    if not dateien:
        raise RuntimeError("Im OneDrive-Ordner liegt keine Datenbank-Sicherung.")
    neueste = dateien[-1]
    m = re.search(r"(\d{4}-\d{2}-\d{2})", neueste.name)
    alter = (jetzt.date() - dt.date.fromisoformat(m.group(1))).days if m else None
    erg["punkte"].append(f"Neueste Sicherung: {neueste.name}" + (f" ({alter} Tag(e) alt)" if alter is not None else ""))
    probleme = []
    if alter is not None and alter > 3:
        probleme.append(f"die neueste Sicherung ist {alter} Tage alt")
    import shutil
    import tempfile
    with tempfile.TemporaryDirectory() as tmp:          # Kopie prüfen – im OneDrive-Ordner nichts anlegen
        test = Path(tmp) / "test.db"
        shutil.copy2(neueste, test)
        con = sqlite3.connect(str(test))
        try:
            ic = con.execute("PRAGMA integrity_check").fetchone()[0]
            if ic != "ok":
                probleme.append(f"Datenbank beschädigt ({ic[:80]})")
            zahlen = {t: con.execute(f"SELECT COUNT(*), COALESCE(MAX(id),0) FROM {t}").fetchone() for t in ("rechnungen", "kunden", "ausgaben")}
        finally:
            con.close()
    db = neue_db()
    try:
        for t, (anz, maxid) in zahlen.items():
            live = db.con.execute(f"SELECT COUNT(*) FROM {t} WHERE id<=?", (maxid,)).fetchone()[0]
            erg["punkte"].append(f"{t.capitalize()}: {anz} in der Sicherung")
            if live and anz < live * 0.95:
                probleme.append(f"in der Sicherung fehlen {t} ({anz} statt {live})")
    finally:
        db.con.close()
    erg["punkte"].append("Datenbank lässt sich öffnen und ist unbeschädigt" if ic == "ok" else "Datenbank beschädigt")
    for lokal, entfernt, name in ((belege_ordner(), z / "Belege", "Belege"), (archiv_ordner(), z / "Rechnungen", "Rechnungs-PDFs")):
        lokal = Path(lokal)
        if not lokal.exists():
            continue
        fehlt = sum(1 for f in lokal.rglob("*") if f.is_file() and not (entfernt / f.relative_to(lokal)).exists())
        if fehlt:
            probleme.append(f"{name}: {fehlt} Datei(en) fehlen im OneDrive-Ordner")
        else:
            erg["punkte"].append(f"{name}: vollständig im OneDrive-Ordner")
    erg["ok"] = not probleme
    erg["meldung"] = "Sicherung in Ordnung – sie ließe sich zurückholen." if not probleme else "; ".join(probleme)


def _sicherung_woechentlich():
    while True:
        p = pruefung_lesen()
        if not p or time.time() - p.get("zeitstempel", 0) > 7 * 86400 or (p.get("laeuft") and time.time() - p.get("zeitstempel", 0) > 3600):
            # ein paar Minuten nach dem Start bzw. nachts nach der Sicherung (02:30)
            if dt.datetime.now().hour in (4, 5, 6) or not p:
                sicherung_pruefen()
        time.sleep(1800)


# --------------------------------------------------------------------------
# 3.43: Anfragen von der Website abholen (das Formular auf der Website legt sie dort ab)
# --------------------------------------------------------------------------
WEBSITE_STATUS = {"letzter_abruf": "", "meldung": "", "ok": None, "neu": 0}
_WEBSITE_SPERRE = threading.Lock()


def _website_zugang_datei():
    return kern.daten_ordner() / "website_zugang.json"


def _website_zugang():
    try:
        return json.loads(_website_zugang_datei().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def _website_zugang_schreiben(d):
    f = _website_zugang_datei()
    tmp = f.with_suffix(".tmp")
    tmp.write_text(json.dumps(d), encoding="utf-8")
    try:
        os.chmod(tmp, 0o600)
    except OSError:
        pass
    tmp.replace(f)


def website_status():
    z = _website_zugang()
    db = neue_db()
    try:
        neu = db.con.execute("SELECT COUNT(*) FROM anfragen WHERE status='Neu'").fetchone()[0]
        url = db.einstellungen().get("website_anfragen_url") or ""
        fotos = db.con.execute("SELECT COUNT(*) FROM auftragsdateien WHERE website=1").fetchone()[0]
    finally:
        db.con.close()
    return dict(WEBSITE_STATUS, eingerichtet=bool(z.get("token")), erstellt=z.get("erstellt", ""), url=url, offen=neu, galerie_fotos=fotos)


def _website_post(url, felder, timeout=30):
    import urllib.request
    daten = urllib.parse.urlencode(felder).encode("ascii")
    req = urllib.request.Request(url, data=daten, method="POST",
                                 headers={"Content-Type": "application/x-www-form-urlencoded", "User-Agent": f"3D-Druck-Verwaltung/{VERSION}"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def anfragen_abholen(manuell=False):
    """Neue Anfragen holen, eintragen, auf dem Webspace löschen. Gibt {"neu": n, "meldung": …} zurück."""
    import urllib.error
    z = _website_zugang()
    if not z.get("token"):
        if manuell:
            raise ValueError("Noch nicht eingerichtet: zuerst die Zugangsdatei herunterladen und auf den Webspace laden.")
        return {"neu": 0, "meldung": "nicht eingerichtet"}
    db = neue_db()
    try:
        url = (db.einstellungen().get("website_anfragen_url") or "").strip()
    finally:
        db.con.close()
    if not url.startswith(("https://", "http://127.0.0.1:", "http://localhost:")):
        raise ValueError("Die Adresse der Abholstelle muss mit https:// beginnen.") if manuell else ValueError("keine https-Adresse")
    if not _WEBSITE_SPERRE.acquire(blocking=False):
        return {"neu": 0, "meldung": "läuft schon"}
    neu, fehler = 0, ""
    try:
        try:
            antwort = json.loads(_website_post(url, {"token": z["token"], "aktion": "liste"}).decode("utf-8"))
        except urllib.error.HTTPError as ex:
            fehler = {403: "Schlüssel passt nicht – Zugangsdatei neu herunterladen und hochladen.",
                      503: "Auf dem Webspace fehlt die Zugangsdatei anfragen/konfig.php.",
                      404: "Abholstelle nicht gefunden – ist anfrage-abholen.php hochgeladen?"}.get(ex.code, f"Webspace meldet Fehler {ex.code}.")
            antwort = None
        except Exception as ex:
            fehler = f"Website nicht erreichbar: {ex}"[:200]
            antwort = None
        for a in (antwort or {}).get("anfragen", []):
            ext = str(a.get("id") or "")
            if not re.fullmatch(r"\d{8}-\d{6}-[0-9a-f]{8}", ext):
                continue
            daten = None
            if a.get("datei"):
                try:
                    daten = _website_post(url, {"token": z["token"], "aktion": "datei", "id": ext}, timeout=120)
                except Exception as ex:
                    fehler = f"Datei zu einer Anfrage nicht geladen: {ex}"[:200]
                    continue                       # beim nächsten Mal noch einmal versuchen
            db = neue_db()
            try:
                qid = db.anfrage_eintragen(a, daten)
                if qid:
                    neu += 1
                    with db.con:
                        schreibe_protokoll(db.con, "Website", "Neue Anfrage", a.get("name") or "", (a.get("wunsch") or "")[:120])
            finally:
                db.con.close()
            try:
                _website_post(url, {"token": z["token"], "aktion": "quittung", "id": ext})
            except Exception as ex:
                fehler = f"Anfrage abgeholt, aber auf dem Webspace nicht gelöscht: {ex}"[:200]
        if neu:
            db = neue_db()
            try:
                an = db.einstellungen().get("ntfy_anfrage") == "1"
            finally:
                db.con.close()
            if an:
                ntfy_senden("Neue Anfrage", f"{neu} neue Anfrage{'n' if neu > 1 else ''} über die Website – Aufträge → Angefragt",
                            prio=3, tags=["envelope"])
        WEBSITE_STATUS.update(letzter_abruf=dt.datetime.now().isoformat(timespec="seconds"), ok=not fehler,
                              meldung=fehler or (f"{neu} neue Anfrage(n) abgeholt." if neu else "Keine neuen Anfragen."), neu=neu)
        if fehler:
            log(f"Website-Anfragen: {fehler}")
        return {"neu": neu, "meldung": WEBSITE_STATUS["meldung"], "ok": not fehler}
    finally:
        _WEBSITE_SPERRE.release()


# --------------------------------------------------------------------------
# 3.50: Galerie der Website – freigegebene Auftragsfotos nach galerie.php hochladen
# --------------------------------------------------------------------------
_GALERIE_SPERRE = threading.Lock()


def _multipart_post(url, felder, dateien, timeout=60):
    import urllib.request
    import uuid
    grenze = "----dv" + uuid.uuid4().hex
    teile = []
    for k, v in felder.items():
        teile.append(f'--{grenze}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode("utf-8"))
    for k, (name, daten, typ) in dateien.items():
        teile.append(f'--{grenze}\r\nContent-Disposition: form-data; name="{k}"; filename="{name}"\r\nContent-Type: {typ}\r\n\r\n'.encode("utf-8")
                     + daten + b"\r\n")
    teile.append(f"--{grenze}--\r\n".encode())
    req = urllib.request.Request(url, data=b"".join(teile), method="POST",
                                 headers={"Content-Type": f"multipart/form-data; boundary={grenze}", "User-Agent": f"3D-Druck-Verwaltung/{VERSION}"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def _webbild(pfad):
    """Foto für die Website: max. 1600 px, JPEG – ohne EXIF (keine GPS-Daten, kein Handymodell)."""
    import io
    from PIL import Image, ImageOps
    with Image.open(pfad) as b:
        b = ImageOps.exif_transpose(b)
        if b.mode in ("RGBA", "LA", "P"):
            b = b.convert("RGBA")
            g = Image.new("RGB", b.size, (255, 255, 255))
            g.paste(b, mask=b.split()[-1])
            b = g
        elif b.mode != "RGB":
            b = b.convert("RGB")
        b.thumbnail((1600, 1600), Image.LANCZOS)
        puffer = io.BytesIO()
        b.save(puffer, "JPEG", quality=82, optimize=True, progressive=True)
        return puffer.getvalue()


def _galerie_stand(f):
    import hashlib
    return hashlib.sha256(f"{f['id']}|{f['datei']}|{f.get('website_titel') or ''}|{f.get('website_material') or ''}".encode("utf-8")).hexdigest()[:16]


def galerie_abgleichen(manuell=False):
    """Freigegebene Fotos hochladen, geänderte ersetzen, zurückgenommene/gelöschte auf dem Webspace entfernen."""
    import urllib.error
    z = _website_zugang()
    if not z.get("token"):
        return {"ok": False, "meldung": "nicht eingerichtet"}
    db = neue_db()
    try:
        url = (db.einstellungen().get("website_anfragen_url") or "").strip()
        fotos = db.website_fotos()
        pfade = {f["id"]: db.auftragsdatei_pfad(f["id"])[1] for f in fotos}
    finally:
        db.con.close()
    if not url.startswith(("https://", "http://127.0.0.1:", "http://localhost:")):
        return {"ok": False, "meldung": "keine https-Adresse"}
    gurl = url.rsplit("/", 1)[0] + "/galerie.php"
    if not _GALERIE_SPERRE.acquire(blocking=False):
        return {"ok": True, "meldung": "läuft schon"}
    hoch = weg = 0
    fehler = ""
    try:
        try:
            liste = json.loads(_website_post(gurl, {"token": z["token"], "aktion": "liste"}).decode("utf-8")).get("bilder", [])
        except urllib.error.HTTPError as ex:
            fehler = {404: "galerie.php fehlt auf dem Webspace – Website-Paket hochladen.",
                      403: "Schlüssel passt nicht – Zugangsdatei neu herunterladen und hochladen.",
                      503: "Auf dem Webspace fehlt die Zugangsdatei anfragen/konfig.php."}.get(ex.code, f"Webspace meldet Fehler {ex.code}.")
            liste = None
        except Exception as ex:
            fehler = f"Website nicht erreichbar: {ex}"[:200]
            liste = None
        if liste is not None:
            dort = {str(b.get("id")): b.get("stand") for b in liste if isinstance(b, dict)}
            soll = {str(f["id"]): f for f in fotos[:30]}
            for fid in dort:
                if fid not in soll:
                    try:
                        _website_post(gurl, {"token": z["token"], "aktion": "loeschen", "id": fid})
                        weg += 1
                    except Exception as ex:
                        fehler = f"Foto auf der Website nicht entfernt: {ex}"[:200]
            for pos, (fid, f) in enumerate(soll.items()):
                stand = _galerie_stand(f)
                if dort.get(fid) == stand:
                    continue
                p = pfade.get(f["id"])
                if not p or not p.exists():
                    continue
                try:
                    _multipart_post(gurl, {"token": z["token"], "aktion": "hochladen", "id": fid, "stand": stand,
                                           "titel": f["website_titel"] or "", "material": f["website_material"] or "", "pos": str(pos)},
                                    {"bild": (f"{fid}.jpg", _webbild(p), "image/jpeg")}, timeout=120)
                    hoch += 1
                except Exception as ex:
                    fehler = f"Foto „{f['website_titel']}“ nicht hochgeladen: {ex}"[:200]
        text = fehler or (f"Galerie: {len(fotos[:30])} Foto(s) auf der Website" + (f" ({hoch} neu, {weg} entfernt)" if hoch or weg else "") + ".")
        WEBSITE_STATUS.update(galerie=text, galerie_ok=not fehler, galerie_zeit=dt.datetime.now().isoformat(timespec="seconds"))
        if fehler:
            log(f"Website-Galerie: {fehler}")
        return {"ok": not fehler, "meldung": text, "hoch": hoch, "weg": weg}
    finally:
        _GALERIE_SPERRE.release()


def _galerie_bald():
    """Nach einer Freigabe gleich im Hintergrund abgleichen (nicht erst in 5 Minuten)."""
    def lauf():
        time.sleep(2)
        try:
            galerie_abgleichen()
        except Exception as ex:
            log(f"Website-Galerie: {ex}")
    threading.Thread(target=lauf, daemon=True, name="galerie").start()


def _website_anfragen():
    """Alle 5 Minuten Anfragen abholen; einmal am Tag alte Anfragen ohne Auftrag löschen (Datenschutz)."""
    time.sleep(60)
    zuletzt_aufgeraeumt = None
    while True:
        try:
            if _website_zugang().get("token"):
                anfragen_abholen()
                galerie_abgleichen()
            if zuletzt_aufgeraeumt != dt.date.today():
                db = neue_db()
                try:
                    n = db.anfragen_aufraeumen(180)
                    if n:
                        log(f"{n} alte Anfrage(n) ohne Auftrag gelöscht (Datenschutz, 6 Monate).")
                finally:
                    db.con.close()
                zuletzt_aufgeraeumt = dt.date.today()
        except Exception as ex:
            log(f"Website-Anfragen: {ex}")
        time.sleep(300)


# --------------------------------------------------------------------------
# 3.39: Sicherung einspielen (Knopf in Programm und Web-App; das Skript wiederherstellen.sh gibt es weiterhin)
# --------------------------------------------------------------------------
_WH_SPERRE = threading.Lock()
WH_STATUS = {"laeuft": False, "meldung": ""}


def wh_ordner():
    return kern.daten_ordner() / "Wiederherstellung"


def _rclone():
    import shutil
    r = shutil.which("rclone")
    if not r:
        raise ValueError("rclone ist nicht installiert – OneDrive ist auf diesem Pi nicht eingerichtet.")
    return r, os.environ.get("RCLONE_ZIEL", "onedrive:3D-Druck-Verwaltung")


def onedrive_sicherungen():
    import subprocess
    rclone, ziel = _rclone()
    r = subprocess.run([rclone, "lsf", "-R", "--files-only", "--include", "daten_*.db", f"{ziel}/Sicherungen"],
                       capture_output=True, text=True, timeout=120)
    if r.returncode != 0:
        raise ValueError("OneDrive nicht erreichbar: " + (r.stderr.strip().splitlines() or ["?"])[-1][:200])
    l = sorted({z.strip() for z in r.stdout.splitlines() if z.strip().endswith(".db")}, key=os.path.basename, reverse=True)
    return [{"datei": z, "name": os.path.basename(z)} for z in l[:40]]


def sicherung_untersuchen(pfad):
    """Prüft eine Datenbank-Sicherung und liefert eine kurze Zusammenfassung (ValueError, wenn unbrauchbar)."""
    try:
        con = sqlite3.connect(f"file:{pfad}?mode=ro", uri=True)
    except sqlite3.Error:
        raise ValueError("Die Datei lässt sich nicht öffnen.")
    try:
        try:
            ic = con.execute("PRAGMA integrity_check").fetchone()[0]
        except sqlite3.DatabaseError:
            raise ValueError("Das ist keine Datenbank-Sicherung der 3D-Druck-Verwaltung.")
        if ic != "ok":
            raise ValueError("Die Sicherung ist beschädigt.")
        tab = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
        if not {"rechnungen", "kunden", "einstellungen", "benutzer"} <= tab:
            raise ValueError("Das ist keine Datenbank-Sicherung der 3D-Druck-Verwaltung.")
        try:
            inh = con.execute("SELECT COUNT(*) FROM benutzer WHERE aktiv=1 AND rolle='Inhaber'").fetchone()[0]
        except sqlite3.Error:
            inh = 0
        if not inh:
            raise ValueError("In der Sicherung gibt es kein aktives Inhaber-Konto – danach könnte sich niemand mehr anmelden.")
        zahl = lambda t: con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0] if t in tab else 0
        stand = ""
        if "protokoll" in tab:
            z = con.execute("SELECT MAX(zeit) FROM protokoll").fetchone()[0]
            try:
                stand = dt.datetime.fromisoformat(z).strftime("%d.%m.%Y %H:%M") if z else ""
            except ValueError:
                stand = str(z)[:16]
        letzte = con.execute("SELECT nr, datum FROM rechnungen ORDER BY datum DESC, id DESC LIMIT 1").fetchone()
        return {"stand": stand, "rechnungen": zahl("rechnungen"), "angebote": zahl("angebote"), "kunden": zahl("kunden"),
                "ausgaben": zahl("ausgaben"), "letzte_rechnung": f"{letzte[0]} vom {kern.datum_de(letzte[1])}" if letzte else ""}
    finally:
        con.close()


def wh_vorbereiten(quelle, datei=None, daten=None):
    """Sicherung aus OneDrive holen bzw. hochgeladene Datei ablegen und prüfen – eingespielt wird noch nichts."""
    import subprocess
    o = wh_ordner()
    o.mkdir(parents=True, exist_ok=True)
    for alt in o.glob("*.db"):                     # Reste älter als 1 Stunde wegräumen
        if time.time() - alt.stat().st_mtime > 3600:
            alt.unlink(missing_ok=True)
    wid = secrets.token_hex(8)
    ziel_datei = o / f"{wid}.db"
    if quelle == "onedrive":
        erlaubt = {x["datei"]: x["name"] for x in onedrive_sicherungen()}
        if datei not in erlaubt:
            raise ValueError("Diese Sicherung gibt es in OneDrive nicht (mehr).")
        rclone, ziel = _rclone()
        r = subprocess.run([rclone, "copyto", f"{ziel}/Sicherungen/{datei}", str(ziel_datei)], capture_output=True, text=True, timeout=600)
        if r.returncode != 0 or not ziel_datei.exists():
            raise ValueError("Die Sicherung ließ sich nicht aus OneDrive laden.")
        name = erlaubt[datei]
    else:
        if not daten or len(daten) > 500_000_000:
            raise ValueError("Die Datei ist leer oder zu groß.")
        if not daten.startswith(b"SQLite format 3\x00"):
            raise ValueError("Das ist keine Datenbank-Sicherung (.db) der 3D-Druck-Verwaltung.")
        ziel_datei.write_bytes(daten)
        name = os.path.basename(datei or "hochgeladene Sicherung.db")[:100]
    try:
        info = sicherung_untersuchen(ziel_datei)
    except ValueError:
        ziel_datei.unlink(missing_ok=True)
        raise
    (o / f"{wid}.name").write_text(name, encoding="utf-8")
    return dict(info, id=wid, name=name)


def _wh_dateien_ergaenzen(wer):
    """Fehlende Belege und Rechnungs-PDFs aus OneDrive holen – vorhandene Dateien bleiben unverändert."""
    import subprocess
    WH_STATUS.update(laeuft=True, meldung="Belege und Rechnungs-PDFs werden aus OneDrive ergänzt …")
    try:
        rclone, ziel = _rclone()
        fehler = []
        for entfernt, lokal, name in ((f"{ziel}/Belege", belege_ordner(), "Belege"), (f"{ziel}/Rechnungen", archiv_ordner(), "Rechnungs-PDFs")):
            Path(lokal).mkdir(parents=True, exist_ok=True)
            r = subprocess.run([rclone, "copy", entfernt, str(lokal), "--ignore-existing"], capture_output=True, text=True, timeout=7200)
            if r.returncode != 0:
                fehler.append(name)
        WH_STATUS["meldung"] = ("Belege und Rechnungs-PDFs ergänzt." if not fehler
                                else "Nicht vollständig ergänzt: " + ", ".join(fehler) + " (OneDrive prüfen)")
    except Exception as ex:
        WH_STATUS["meldung"] = f"Ergänzen fehlgeschlagen: {ex}"[:300]
    finally:
        WH_STATUS["laeuft"] = False
        try:
            db = neue_db()
            with db.con:
                schreibe_protokoll(db.con, wer, "Dateien aus OneDrive ergänzt", "", WH_STATUS["meldung"])
            db.con.close()
        except Exception:
            pass


def wh_einspielen(wid, wer, dateien=False):
    if not re.fullmatch(r"[0-9a-f]{16}", wid or ""):
        raise ValueError("Ungültige Anfrage.")
    quelle = wh_ordner() / f"{wid}.db"
    if not quelle.exists():
        raise ValueError("Die vorbereitete Sicherung ist abgelaufen – bitte noch einmal auswählen.")
    name = (wh_ordner() / f"{wid}.name").read_text(encoding="utf-8") if (wh_ordner() / f"{wid}.name").exists() else quelle.name
    if not _WH_SPERRE.acquire(blocking=False):
        raise ValueError("Es wird gerade schon eine Sicherung eingespielt.")
    try:
        sicherung_untersuchen(quelle)
        ordner = kern.daten_ordner() / "Sicherungen"
        ordner.mkdir(parents=True, exist_ok=True)
        vorher = ordner / f"vor_wiederherstellung_{dt.datetime.now():%Y-%m-%d_%H-%M-%S}.db"
        live = sqlite3.connect(kern.DB_DATEI(), timeout=30)
        try:
            bk = sqlite3.connect(vorher)
            live.backup(bk)                         # 1. jetzigen Stand sichern
            bk.close()
            src = sqlite3.connect(f"file:{quelle}?mode=ro", uri=True)
            src.backup(live)                        # 2. Sicherung einspielen (sicher, auch während der Server läuft)
            src.close()
        finally:
            live.close()
        db = kern.oeffne_db(init=True)              # 3. ältere Sicherung auf den aktuellen Stand bringen
        try:
            with db.con:
                schreibe_protokoll(db.con, wer, "Sicherung eingespielt", name, f"vorheriger Stand gesichert als {vorher.name}")
        finally:
            db.con.close()
        log(f"Sicherung eingespielt: {name} (von {wer}), vorher: {vorher.name}")
    finally:
        _WH_SPERRE.release()
        quelle.unlink(missing_ok=True)
        (wh_ordner() / f"{wid}.name").unlink(missing_ok=True)
    if dateien:
        threading.Thread(target=_wh_dateien_ergaenzen, args=(wer,), daemon=True, name="wh-dateien").start()
    return {"vorher": vorher.name, "dateien": bool(dateien)}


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
        ziel.execute("PRAGMA journal_mode=DELETE")     # eigenständige Datei ohne -wal/-shm (wichtig für OneDrive)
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


def drucker_zustaende():
    """3.32: Druckerstatus plus Zuordnung zum Auftrag (über den Namen der Druckdatei in „Fotos & Druckdateien“).
    Nur Belegart und Nummer – keine Kundennamen, die Anzeige ist für jeden sichtbar."""
    liste = PARK.zustaende() if PARK else []
    gesucht = {(d.get("datei") or "").strip().lower() for d in liste if d.get("datei")}
    if not gesucht:
        return liste
    treffer = {}
    db = neue_db()
    try:
        for r in db.con.execute("SELECT f.art, f.name, CASE f.art WHEN 'rechnung' THEN (SELECT nr FROM rechnungen WHERE id=f.beleg_id) "
                                "WHEN 'angebot' THEN (SELECT nr FROM angebote WHERE id=f.beleg_id) END AS nr "
                                "FROM auftragsdateien f ORDER BY f.id DESC"):
            stamm = re.sub(r"(\.gcode)?\.3mf$|\.(b?gcode|gco|g|ctb|goo)$", "", r["name"] or "", flags=re.I).strip().lower()
            if stamm in gesucht and stamm not in treffer and r["nr"]:
                treffer[stamm] = f"{'Rechnung' if r['art'] == 'rechnung' else 'Angebot'} {r['nr']}"
    except Exception:
        pass
    finally:
        db.con.close()
    for d in liste:
        d["auftrag"] = treffer.get((d.get("datei") or "").strip().lower(), "")
    return liste


def drucker_licht_schalten(args, wer):
    """3.35: Kammerlicht eines Druckers an/aus (ohne Eintrag im Änderungsprotokoll)."""
    if not PARK or len(args) < 2 or not isinstance(args[0], int):
        raise ValueError("Drucker nicht gefunden.")
    PARK.licht(args[0], bool(args[1]))
    return True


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
    d["drucker"] = drucker_zustaende()
    d["naechste"] = warteschlange_naechste() if d["drucker"] else {}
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
            "ohne_beleg": q("SELECT COUNT(*) FROM ausgaben WHERE (beleg_datei IS NULL OR beleg_datei='') AND quelle IS NULL AND substr(datum,1,4)=?", stat["jahr"]),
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


# --------------------------------------------------------------------------
# 3.48: Detailfenster der Statusanzeige (Kachel antippen)
# --------------------------------------------------------------------------
_MESSWERTE = []          # (zeit, temperatur, last, ram %, unterspannung, gedrosselt) – alle 5 Minuten, 24 Stunden im Speicher
_GROESSEN = {"zeit": 0, "werte": None}


def _messen():
    import subprocess
    while True:
        try:
            t = _lies("/sys/class/thermal/thermal_zone0/temp")
            temp = round(int(t) / 1000, 1) if t and t.isdigit() else None
            try:
                last = round(os.getloadavg()[0], 2)
            except (OSError, AttributeError):
                last = None
            try:
                mem = dict(l.split(":", 1) for l in _lies("/proc/meminfo", "").splitlines() if ":" in l)
                g, f = int(mem["MemTotal"].split()[0]), int(mem["MemAvailable"].split()[0])
                ram = round(100 * (g - f) / g)
            except (KeyError, ValueError, ZeroDivisionError):
                ram = None
            unter = gedr = None
            try:
                r = subprocess.run(["vcgencmd", "get_throttled"], capture_output=True, text=True, timeout=3).stdout
                w = int(r.strip().split("=")[1], 16)
                unter, gedr = bool(w & 0x1), bool(w & 0x4)
            except (OSError, ValueError, IndexError, subprocess.SubprocessError):
                pass
            _MESSWERTE.append((time.time(), temp, last, ram, unter, gedr))
            del _MESSWERTE[:-288]
        except Exception:
            pass
        time.sleep(300)


def _ordnergroesse(p):
    gesamt = 0
    try:
        for wurzel, _, dateien in os.walk(p):
            for f in dateien:
                try:
                    gesamt += os.path.getsize(os.path.join(wurzel, f))
                except OSError:
                    pass
    except OSError:
        pass
    return gesamt


def _mb(b):
    return f"{b / 1e9:.1f} GB".replace(".", ",") if b >= 1e9 else f"{b / 1e6:.1f} MB".replace(".", ",") if b >= 1e5 else f"{round(b / 1e3)} KB"


def _verlauf(index, einheit):
    """Messwerte der letzten 24 Stunden als Stundenmittel für das Diagramm."""
    stunden = {}
    for m in _MESSWERTE:
        if m[index] is None:
            continue
        h = dt.datetime.fromtimestamp(m[0]).strftime("%H")
        stunden.setdefault(h, []).append(float(m[index]))
    reihe, gesehen = [], set()
    for m in _MESSWERTE:
        h = dt.datetime.fromtimestamp(m[0]).strftime("%H")
        if h in stunden and h not in gesehen:
            gesehen.add(h)
            reihe.append([h + " Uhr", round(sum(stunden[h]) / len(stunden[h]), 1)])
    return {"t": "verlauf", "punkte": reihe, "einheit": einheit}


def _de_datum(iso):
    try:
        return dt.date.fromisoformat(str(iso)[:10]).strftime("%d.%m.%Y")
    except ValueError:
        return str(iso or "")


class UnbekannteKachel(Exception):
    pass


def anzeige_detail(k, geschaeft=True, aktivitaet=True):
    """Inhalt des Detailfensters einer Kachel – {titel, abschnitte:[…], knopf?}."""
    eu = kern.euro
    A = []
    if k in ("server", "adr"):
        d = anzeige_daten()
        ip = (d["ips"] or [""])[0]
        A.append({"t": "werte", "zeilen": [
            ["Version", VERSION], ["Server läuft seit", dt.datetime.fromtimestamp(START).strftime("%d.%m.%Y %H:%M")],
            ["Pi läuft seit", (dt.datetime.now() - dt.timedelta(seconds=d["laufzeit_system_s"] or 0)).strftime("%d.%m.%Y %H:%M")
             if d["laufzeit_system_s"] else "–"],
            ["Name im Netz", d["name"] + ".local"], ["IP-Adressen", ", ".join(d["ips"]) or "–"],
            ["Web-App (iPad)", f"https://{ip or d['name'] + '.local'}:{PORTS['https']}" if PORTS.get("https") else f"http://{ip or d['name'] + '.local'}:{PORTS['http']}"],
            ["Statusanzeige", f"…/anzeige"],
            ["Drucker eingerichtet", str(len(d["drucker"]))], ["Python", sys.version.split()[0]]]})
        A.append({"t": "text", "text": "Auf dem iPad die Web-App-Adresse in Safari öffnen und „Zum Home-Bildschirm“ wählen. "
                                       "Das PC-Programm findet den Pi über die IP-Adresse oder den Namen."})
        return {"titel": "Server und Adressen", "abschnitte": A}
    if k == "sicherung":
        st = systemstatus()
        s, p = st.get("sicherung"), st.get("pruefung")
        if not s:
            A.append({"t": "text", "klasse": "warn", "text": "Es wurde noch keine Sicherung nach OneDrive erstellt."})
        else:
            A.append({"t": "werte", "zeilen": [["Letzte Sicherung", s.get("zeit") or "–", "" if s.get("ok") else "bad"],
                                               ["Ergebnis", "erfolgreich" if s.get("ok") else (s.get("meldung") or "fehlgeschlagen"),
                                                "ok" if s.get("ok") else "bad"],
                                               *([["Alter", f"{s['alter_stunden']:.0f} Std.", "warn" if s["alter_stunden"] > 36 else ""]]
                                                 if s.get("alter_stunden") is not None else [])]})
        if p:
            A.append({"t": "titel", "text": "Prüfung der Sicherung"})
            A.append({"t": "werte", "zeilen": [["Geprüft am", p.get("zeit") or "–"],
                                               ["Ergebnis", p.get("meldung") or "–", "" if p.get("laeuft") else ("ok" if p.get("ok") else "bad")]]})
            if p.get("punkte"):
                A.append({"t": "punkte", "zeilen": p["punkte"]})
        ordner = kern.daten_ordner() / "Sicherungen"
        lokal = sorted((f for f in ordner.glob("*.db") if f.is_file()), key=lambda f: f.stat().st_mtime, reverse=True) if ordner.exists() else []
        if lokal:
            A.append({"t": "titel", "text": "Sicherungen auf dem Pi"})
            A.append({"t": "tabelle", "kopf": ["Datei", "Stand", "Größe"], "rechts": [2],
                      "zeilen": [[f.name, dt.datetime.fromtimestamp(f.stat().st_mtime).strftime("%d.%m.%Y %H:%M"), _mb(f.stat().st_size)]
                                 for f in lokal[:8]]})
        return {"titel": "OneDrive-Sicherung", "abschnitte": A,
                "knopf": {"text": "Sicherung jetzt prüfen", "aktion": "pruefen"} if not (p or {}).get("laeuft") else None}
    if k in ("temp", "strom"):
        d = anzeige_daten()
        if k == "temp":
            A.append({"t": "werte", "zeilen": [["Jetzt", f"{d['temperatur']} °C".replace(".", ",") if d["temperatur"] is not None else "–",
                                                "bad" if (d["temperatur"] or 0) >= 80 else "warn" if (d["temperatur"] or 0) >= 70 else "ok"],
                                               ["Last (1 Min.)", str(d["last"]).replace(".", ",") if d["last"] is not None else "–"],
                                               ["Heruntergeregelt", "ja – zu heiß oder zu wenig Strom" if d["gedrosselt"] else "nein" if d["gedrosselt"] is not None else "–",
                                                "warn" if d["gedrosselt"] else ""]]})
            A.append({"t": "titel", "text": "Verlauf (Stundenmittel)"})
            A.append(_verlauf(1, "°C"))
            A.append({"t": "text", "text": "Bis 70 °C ist alles normal, ab 80 °C regelt der Pi herunter."})
            return {"titel": "Temperatur", "abschnitte": A}
        A.append({"t": "werte", "zeilen": [["Jetzt", "Unterspannung!" if d["unterspannung"] else "in Ordnung" if d["unterspannung"] is not None else "nicht messbar",
                                            "bad" if d["unterspannung"] else "ok" if d["unterspannung"] is not None else ""],
                                           ["Seit dem Start", "es gab kurz Unterspannung" if d["unterspannung_seit_start"] else "keine Unterspannung"
                                            if d["unterspannung_seit_start"] is not None else "–", "warn" if d["unterspannung_seit_start"] else ""],
                                           ["Heruntergeregelt", "ja" if d["gedrosselt"] else "nein" if d["gedrosselt"] is not None else "–"]]})
        ereignisse = [m for m in _MESSWERTE if m[4] or m[5]]
        A.append({"t": "titel", "text": "Letzte 24 Stunden"})
        A.append({"t": "punkte", "zeilen": [f"{dt.datetime.fromtimestamp(m[0]):%d.%m. %H:%M} – " + ("Unterspannung" if m[4] else "heruntergeregelt")
                                            for m in ereignisse[-10:]] or ["Keine Unterspannung gemessen (Messung alle 5 Minuten seit Serverstart)."]})
        A.append({"t": "text", "text": "Bei Unterspannung das offizielle Netzteil (5,1 V / 3 A) verwenden – ein schwaches Netzteil kann den Stick beschädigen."})
        return {"titel": "Stromversorgung", "abschnitte": A}
    if k == "speicher":
        import shutil
        if time.time() - _GROESSEN["zeit"] > 120 or not _GROESSEN["werte"]:
            dbo = kern.daten_ordner()
            teile = []
            dbd = sum(f.stat().st_size for f in dbo.glob("daten.db*") if f.is_file())
            teile.append(["Datenbank", dbd])
            for name, pfad in (("Fotos & Druckdateien", dbo / "Auftragsdateien"), ("Rechnungs-PDFs (Archiv)", archiv_ordner()),
                               ("Belege (Ausgaben)", belege_ordner()), ("Sicherungen auf dem Pi", dbo / "Sicherungen"),
                               ("Paketscheine", kern.versand_ordner())):
                try:
                    teile.append([name, _ordnergroesse(pfad) if Path(pfad).exists() else 0])
                except Exception:
                    teile.append([name, 0])
            _GROESSEN.update(zeit=time.time(), werte=teile)
        du = shutil.disk_usage(kern.daten_ordner())
        teile = _GROESSEN["werte"]
        A.append({"t": "werte", "zeilen": [["Frei", _mb(du.free), "bad" if du.free < 1e9 else "warn" if du.free < 5e9 else "ok"],
                                           ["Belegt", _mb(du.used)], ["Gesamt", _mb(du.total)]]})
        A.append({"t": "titel", "text": "Davon Daten der 3D-Druck-Verwaltung"})
        mx = max([t[1] for t in teile] + [1])
        A.append({"t": "balken", "zeilen": [[n, round(100 * b / mx), _mb(b)] for n, b in sorted(teile, key=lambda t: -t[1])]})
        A.append({"t": "text", "text": "Der Rest ist das Betriebssystem. Fotos werden seit 3.46 automatisch verkleinert."})
        return {"titel": "Speicher", "abschnitte": A}
    if k == "ram":
        try:
            mem = {a: int(b.split()[0]) for a, b in (l.split(":", 1) for l in _lies("/proc/meminfo", "").splitlines() if ":" in l)}
        except ValueError:
            mem = {}
        rss = 0
        try:
            rss = int(next(l for l in _lies("/proc/self/status", "").splitlines() if l.startswith("VmRSS")).split()[1])
        except (StopIteration, ValueError, IndexError):
            pass
        z = []
        if mem.get("MemTotal"):
            z += [["Gesamt", _mb(mem["MemTotal"] * 1024)], ["Verfügbar", _mb(mem.get("MemAvailable", 0) * 1024)],
                  ["Davon Server", _mb(rss * 1024)]]
            if mem.get("SwapTotal"):
                z.append(["Auslagerung", f"{_mb((mem['SwapTotal'] - mem.get('SwapFree', 0)) * 1024)} von {_mb(mem['SwapTotal'] * 1024)}"])
        A.append({"t": "werte", "zeilen": z or [["Arbeitsspeicher", "nicht messbar"]]})
        A.append({"t": "titel", "text": "Belegung (Stundenmittel)"})
        A.append(_verlauf(3, "%"))
        return {"titel": "Arbeitsspeicher", "abschnitte": A}
    if k == "akt":
        if not aktivitaet:
            raise PermissionError
        db = neue_db()
        try:
            z = [[_zeit_kurz(r["zeit"]), r["benutzer"] or "", r["aktion"]]
                 for r in db.con.execute("SELECT zeit, benutzer, aktion FROM protokoll ORDER BY id DESC LIMIT 40")]
        finally:
            db.con.close()
        A.append({"t": "tabelle", "kopf": ["Zeit", "Wer", "Was"], "zeilen": z, "warn_wenn": "fehlgeschlagen"})
        return {"titel": "Letzte Aktivität", "abschnitte": A}
    # ---- Geschäft (nur Inhaber / am Pi) ----
    if not geschaeft:
        raise PermissionError
    db = neue_db()
    try:
        heute = dt.date.today()
        if k in ("offen", "ueber"):
            sql = "SELECT * FROM v_rechnung WHERE status='Versendet'" + (" AND faellig < date('now','localtime')" if k == "ueber" else "") + " ORDER BY faellig"
            rows = db.con.execute(sql).fetchall()
            z = []
            for r in rows:
                tage = (heute - dt.date.fromisoformat(r["faellig"])).days if r["faellig"] else 0
                z.append([r["nr"], r["kunde"], eu(r["offen_betrag"]), _de_datum(r["faellig"]),
                          (f"{tage} Tg. über" if tage > 0 else f"in {-tage} Tg.") + (f" · {r['mahnstufe']}. Mahnung" if r["mahnstufe"] else "")])
            A.append({"t": "werte", "zeilen": [["Summe", eu(sum(r["offen_betrag"] for r in rows)), "bad" if k == "ueber" and rows else ""],
                                               ["Anzahl", str(len(rows))]]})
            A.append({"t": "tabelle", "kopf": ["Nr.", "Kunde", "Offen", "Fällig", ""], "rechts": [2], "zeilen": z,
                      "leer": "Keine." if k == "offen" else "Nichts überfällig."})
            return {"titel": "Überfällige Rechnungen" if k == "ueber" else "Offene Rechnungen", "abschnitte": A}
        if k == "monat":
            monat = heute.strftime("%Y-%m")
            z = [[_de_datum(r["datum"]), r["nr"] or "", r["kunde"] or "", eu(r["betrag"])]
                 for r in db.con.execute("SELECT z.datum, z.betrag, r.nr, k.name AS kunde FROM zahlungen z LEFT JOIN rechnungen r ON r.id=z.rechnung_id "
                                         "LEFT JOIN kunden k ON k.id=r.kunde_id WHERE substr(z.datum,1,7)=? ORDER BY z.datum DESC", (monat,))]
            aus = [[r["kategorie"], eu(r["s"])] for r in db.con.execute("SELECT kategorie, SUM(betrag) AS s FROM ausgaben WHERE substr(datum,1,7)=? "
                                                                       "GROUP BY kategorie ORDER BY s DESC", (monat,))]
            A.append({"t": "titel", "text": f"Zahlungseingänge {kern.MONATE[heute.month - 1]}"})
            A.append({"t": "tabelle", "kopf": ["Datum", "Rechnung", "Kunde", "Betrag"], "rechts": [3], "zeilen": z, "leer": "Noch keine Zahlungen."})
            A.append({"t": "titel", "text": "Ausgaben nach Kategorie"})
            A.append({"t": "werte", "zeilen": aus or [["–", "keine Ausgaben"]]})
            return {"titel": f"Eingang {kern.MONATE[heute.month - 1]}", "abschnitte": A}
        if k == "jahr":
            j = str(heute.year)
            ku = db.ku_pruefung()
            punkte = []
            for m in range(1, 13):
                v = db.con.execute("SELECT COALESCE(SUM(betrag),0) FROM zahlungen WHERE substr(datum,1,7)=?", (f"{j}-{m:02d}",)).fetchone()[0]
                punkte.append([kern.MONATE[m - 1][:3], round(v, 2)])
            ein = db.con.execute("SELECT COALESCE(SUM(betrag),0) FROM zahlungen WHERE substr(datum,1,4)=?", (j,)).fetchone()[0]
            aus = db.con.execute("SELECT COALESCE(SUM(betrag),0) FROM ausgaben WHERE substr(datum,1,4)=?", (j,)).fetchone()[0]
            A.append({"t": "werte", "zeilen": [["Zahlungseingänge", eu(ein)], ["Ausgaben", eu(aus)], ["Saldo", eu(ein - aus), "ok" if ein >= aus else "bad"]]})
            A.append({"t": "titel", "text": f"Eingänge je Monat {j}"})
            A.append({"t": "saeulen", "punkte": punkte})
            if ku.get("aktiv"):
                gr = ku["grenze_vorjahr"]
                A.append({"t": "titel", "text": "Kleinunternehmer-Grenze"})
                A.append({"t": "balken", "zeilen": [[f"Umsatz {j} (Rechnungen)", min(100, round(100 * ku["umsatz"] / gr)) if gr else 0,
                                                     f"{eu(ku['umsatz'])} von {eu(gr)}"]]})
                A.append({"t": "text", "text": f"Noch {eu(max(0, gr - ku['umsatz']))} bis {eu(gr)}. Grenze im laufenden Jahr: {eu(ku['grenze_laufend'])}.",
                          "klasse": "warn" if ku["warnungen"] else ""})
            return {"titel": f"Eingang {j}", "abschnitte": A}
        if k == "ang":
            rows = db.con.execute("SELECT * FROM v_angebot WHERE status='Versendet' AND gueltig_bis >= date('now','localtime') ORDER BY gueltig_bis").fetchall()
            A.append({"t": "tabelle", "kopf": ["Nr.", "Kunde", "Summe", "Gültig bis"], "rechts": [2],
                      "zeilen": [[r["nr"], r["kunde"], eu(r["netto"] + r["ust"]), _de_datum(r["gueltig_bis"])] for r in rows],
                      "leer": "Keine offenen Angebote."})
            ent = db.con.execute("SELECT COUNT(*) FROM angebote WHERE status='Entwurf'").fetchone()[0]
            if ent:
                A.append({"t": "text", "text": f"Dazu {ent} Angebots-Entwurf/Entwürfe, noch nicht verschickt."})
            return {"titel": "Offene Angebote", "abschnitte": A}
        if k == "todo":
            anf = db.anfragen("Neu")
            if anf:
                A.append({"t": "titel", "text": "Neue Anfragen von der Website"})
                A.append({"t": "tabelle", "kopf": ["Eingang", "Name", "Wunsch"],
                          "zeilen": [[_de_datum(a["eingang"]), a["name"] or "", (a["wunsch"] or "")[:60]] for a in anf[:10]]})
            ent = db.con.execute("SELECT * FROM v_rechnung WHERE status='Entwurf' ORDER BY datum").fetchall()
            A.append({"t": "titel", "text": "Rechnungs-Entwürfe (noch nicht verschickt)"})
            A.append({"t": "tabelle", "kopf": ["Nr.", "Kunde", "Betrag", "vom"], "rechts": [2],
                      "zeilen": [[r["nr"], r["kunde"], eu(r["netto"] + r["ust"]), _de_datum(r["datum"])] for r in ent], "leer": "Keine."})
            ob = db.con.execute("SELECT datum, lieferant, betrag FROM ausgaben WHERE (beleg_datei IS NULL OR beleg_datei='') AND quelle IS NULL "
                                "AND substr(datum,1,4)=? ORDER BY datum DESC", (str(heute.year),)).fetchall()
            A.append({"t": "titel", "text": "Ausgaben ohne Beleg"})
            A.append({"t": "tabelle", "kopf": ["Datum", "Lieferant", "Betrag"], "rechts": [2],
                      "zeilen": [[_de_datum(r["datum"]), r["lieferant"], eu(r["betrag"])] for r in ob[:15]], "leer": "Alle Belege da."})
            return {"titel": "Zu erledigen", "abschnitte": A}
        if k == "mat":
            el = db.einkaufsliste()["liste"]
            A.append({"t": "tabelle", "kopf": ["Material", "Rest", "Mindest", "Bestellt"], "rechts": [1, 2],
                      "zeilen": [[" ".join(v for v in (x["bezeichnung"], x["farbe"], x["typ"]) if v), f"{kern.zahl_de(x['rest'], 0)} g",
                                  f"{kern.zahl_de(x['mindestbestand'], 0)} g",
                                  f"{_de_datum(x['bestellt_am'])} ({kern.zahl_de(x['bestellt_spulen'] or 0, 0)} Sp.)" if x["bestellt_am"]
                                  else f"nein – Vorschlag {x['vorschlag']} Sp."] for x in el],
                      "leer": "Alle Materialien ausreichend vorrätig."})
            return {"titel": "Material unter Mindestbestand", "abschnitte": A}
    finally:
        db.con.close()
    raise UnbekannteKachel(k)


def _zeit_kurz(iso):
    try:
        return dt.datetime.fromisoformat(iso).strftime("%d.%m. %H:%M")
    except (TypeError, ValueError):
        return str(iso or "")[:16]


def warteschlange_naechste():
    """3.48: je Drucker der nächste Auftrag aus der Warteschlange (nur Nummer und Inhalt, kein Kundenname)."""
    try:
        db = neue_db()
        try:
            w = db.warteschlange(drucker_zustaende())
        finally:
            db.con.close()
    except Exception:
        return {}
    aus = {}
    for d in w["drucker"]:
        n = next((k for k in d["karten"] if not k.get("laeuft")), None)
        if n:
            aus[d["name"]] = {"label": f"{'Rechnung' if n['art'] == 'rechnung' else 'Angebot'} {n['nr']}", "inhalt": n.get("inhalt") or "",
                              "stunden": n.get("stunden") or 0, "anzahl": sum(1 for k in d["karten"] if not k.get("laeuft"))}
    return aus


def anzeige_fuer(ich):
    """Statusanzeige für iPad/PC: wie am Pi, aber Geschäftszahlen, Aktivitäten und Anmeldeversuche nur für den Inhaber."""
    d = anzeige_daten()
    inhaber = hat(ich, "uebersicht")
    if not inhaber:
        for k in ("geschaeft", "material_knapp", "material_anzahl", "aktivitaet", "fehlversuche_24h"):
            d.pop(k, None)
    d["ansicht"] = {"am_pi": False, "geschaeft": inhaber, "benutzer": ich["anzeigename"], "rolle": ich["rolle"],
                    "licht": hat(ich, "material") or hat(ich, "einstellungen")}
    return d


def log(text):
    print(f"{dt.datetime.now():%Y-%m-%d %H:%M:%S} {text}", flush=True)


def benutzer_info(b):
    return {"id": b["id"], "name": b["name"], "anzeigename": b["anzeigename"] or b["name"], "rolle": b["rolle"],
            "rechte": sorted(rechte_von(b))}


# --------------------------------------------------------------------------
# Benutzerverwaltung (nur Inhaber) und eigenes Passwort
# --------------------------------------------------------------------------
def benutzer_liste(db, ich):
    return [dict(id=b["id"], name=b["name"], anzeigename=b["anzeigename"], rolle=b["rolle"], aktiv=b["aktiv"], erstellt=b["erstellt"],
                 telefon=b["telefon"] or "", email=b["email"] or "", rechte=sorted(rechte_von(b)), individuell=bool(b["rechte"]))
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
    ich_inhaber = ich.get("rolle") == "Inhaber"
    meine = set(ich.get("rechte") or ())
    # 3.23: Einzelrechte (None = wie die Rolle; Liste = genau diese Rechte). Inhaber haben immer alle.
    rechte_neu = d.get("rechte", "unverändert")
    if rechte_neu not in ("unverändert", None):
        rechte_neu = sorted({r for r in rechte_neu if r in ALLE_RECHTE})
    if not ich_inhaber:
        # Wer Benutzer verwalten darf, aber nicht Inhaber ist: keine Inhaber-Konten, nur Rechte, die er selbst hat
        if rolle == "Inhaber":
            raise ValueError("Nur ein Inhaber kann Inhaber-Konten anlegen oder ändern.")
        wunsch = set(rechte_neu) if isinstance(rechte_neu, list) else set(ROLLEN_RECHTE.get(rolle, set()))
        if not wunsch <= meine:
            raise ValueError("Du kannst nur Rechte vergeben, die du selbst hast.")
    con = db.con
    with con:
        if bid:
            alt = con.execute("SELECT * FROM benutzer WHERE id=?", (bid,)).fetchone()
            if not alt:
                raise ValueError("Unbekannter Benutzer.")
            if not ich_inhaber and alt["rolle"] == "Inhaber":
                raise ValueError("Nur ein Inhaber kann Inhaber-Konten ändern.")
            if not ich_inhaber and alt["id"] == ich.get("id") and rechte_neu != "unverändert":
                raise ValueError("Die eigenen Rechte kann nur der Inhaber ändern.")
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
            if rechte_neu != "unverändert" and rolle != "Inhaber":
                vorher = rechte_von(alt)
                gespeichert = json.dumps(rechte_neu) if isinstance(rechte_neu, list) else None
                nachher = set(rechte_neu) if isinstance(rechte_neu, list) else set(ROLLEN_RECHTE.get(rolle, set()))
                if gespeichert != alt["rechte"]:
                    con.execute("UPDATE benutzer SET rechte=? WHERE id=?", (gespeichert, bid))
                    namen = dict((k, t) for k, _, t in RECHTE)
                    plus, minus = sorted(nachher - vorher), sorted(vorher - nachher)
                    teile = ([("+ " + ", ".join(namen[r] for r in plus))] if plus else []) + \
                            ([("− " + ", ".join(namen[r] for r in minus))] if minus else [])
                    aenderungen.append("Rechte: " + ("; ".join(teile) if teile else ("wie Rolle" if gespeichert is None else "angepasst")))
            elif rolle == "Inhaber" and alt["rechte"]:
                con.execute("UPDATE benutzer SET rechte=NULL WHERE id=?", (bid,))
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
            cur = con.execute("INSERT INTO benutzer (name, anzeigename, rolle, salz, hash, aktiv, erstellt, telefon, email, rechte) "
                              "VALUES (?,?,?,?,?,?,?,?,?,?)",
                              (name, anzeigename, rolle, salz, h, aktiv, dt.datetime.now().isoformat(timespec="seconds"),
                               telefon or None, email or None,
                               json.dumps(rechte_neu) if isinstance(rechte_neu, list) and rolle != "Inhaber" else None))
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

    def kamera_strom(self, nr, hoechstens=600):
        """3.49: MJPEG (multipart/x-mixed-replace) – der Browser zeigt es direkt im <img>. Endet nach 10 Minuten
        oder wenn der Browser die Verbindung schließt; die Seite verbindet sich dann bei Bedarf neu."""
        try:
            live = PARK.kamera_live(nr)
            start = live.nummer - 1 if (live._thread is not None and live.bild) else live.nummer   # laufend: sofort das aktuelle Bild
            nummer, bild = live.warte(start, timeout=12)
        except Exception as ex:
            return self.fehler(503, f"Kamera nicht erreichbar: {ex}"[:200])
        self.close_connection = True
        self.send_response(200)
        self.send_header("Content-Type", "multipart/x-mixed-replace; boundary=rahmen")
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Connection", "close")
        self.end_headers()
        ende = time.time() + hoechstens
        try:
            while True:
                self.wfile.write(b"--rahmen\r\nContent-Type: image/jpeg\r\nContent-Length: " + str(len(bild)).encode() + b"\r\n\r\n" + bild + b"\r\n")
                self.wfile.flush()
                if time.time() > ende:
                    break
                nummer, bild = live.warte(nummer, timeout=15)
        except (OSError, ConnectionError, TimeoutError, ValueError):
            pass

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
            if pfad == "/api/anzeige/licht-zustand":
                # 3.48: hat das letzte Antippen den Bildschirm nur geweckt? (bildschirm.sh schreibt /tmp/druckanzeige-licht)
                try:
                    zustand, zeit = (_lies("/tmp/druckanzeige-licht", "") or "").split()[:2]
                    return self.senden(200, {"zustand": zustand, "vor_s": round(time.time() - float(zeit), 2)})
                except (ValueError, TypeError):
                    return self.senden(200, {"zustand": "", "vor_s": None})
            if pfad == "/api/anzeige/detail":
                # 3.48: Detailfenster einer Kachel – am Pi alles, auf iPad/PC Geschäft und Aktivität nur für den Inhaber
                k = (urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query).get("k") or [""])[0]
                if self.client_address[0] in ("127.0.0.1", "::1", "::ffff:127.0.0.1"):
                    erlaubt = True
                else:
                    ich = self.angemeldeter_benutzer()
                    if not ich:
                        return self.fehler(401, "Bitte anmelden.")
                    erlaubt = hat(ich, "uebersicht")
                try:
                    return self.senden(200, anzeige_detail(k, geschaeft=erlaubt, aktivitaet=erlaubt))
                except PermissionError:
                    return self.fehler(403, "Diese Details sieht nur der Inhaber.")
                except UnbekannteKachel:
                    return self.fehler(404, "Unbekannte Kachel.")
                except Exception as ex:
                    log(f"Anzeige-Detail {k}: {ex!r}")
                    return self.fehler(500, "Details konnten nicht geladen werden.")
            if pfad.startswith("/api/drucker/") and pfad.endswith("/live.mjpg"):
                # 3.49: Livebild als MJPEG-Strom – wie die Anzeige: am Pi ohne, sonst mit Anmeldung
                if self.client_address[0] not in ("127.0.0.1", "::1", "::ffff:127.0.0.1") and not self.angemeldeter_benutzer():
                    return self.fehler(401, "Bitte anmelden.")
                teil = pfad[len("/api/drucker/"):].split("/")
                if not (PARK and teil[0].isdigit()):
                    return self.fehler(404, "Drucker nicht gefunden.")
                return self.kamera_strom(int(teil[0]))
            if pfad.startswith("/api/drucker/") and (pfad.endswith("/vorschau.png") or pfad.endswith("/kamera.jpg")):
                # 3.32: Vorschaubild des Drucks / Kamerabild – wie die Anzeige: am Pi ohne, sonst mit Anmeldung
                if self.client_address[0] not in ("127.0.0.1", "::1", "::ffff:127.0.0.1") and not self.angemeldeter_benutzer():
                    return self.fehler(401, "Bitte anmelden.")
                teil = pfad[len("/api/drucker/"):].split("/")
                if not (PARK and teil[0].isdigit()):
                    return self.fehler(404, "Drucker nicht gefunden.")
                try:
                    if teil[1] == "vorschau.png":
                        bild = PARK.vorschau(int(teil[0]))
                        if not bild:
                            return self.fehler(404, "Noch kein Vorschaubild.")
                        return self.senden(200, bild, "image/png", {"Cache-Control": "no-store"})
                    bild = PARK.kamerabild(int(teil[0]))
                    return self.senden(200, bild, "image/jpeg", {"Cache-Control": "no-store"})
                except Exception as ex:
                    return self.fehler(503, f"Kamera nicht erreichbar: {ex}"[:200])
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
                           "versand": "Versandetikett", "brief": "Brief", "umschlag": "Briefumschlag",
                           "quittung": "Quittung"}.get(art_kurz)
                    if not art:
                        return self.fehler(404, "Unbekannte Belegart.")
                    return self.beleg_pdf(art, rest)
                if pfad == "/api/dhl_adressbuch.csv":
                    if not hat(ich, "kunden_export"):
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
                if pfad.startswith("/api/euer/"):
                    return self.euer(pfad[len("/api/euer/"):], ich)
                if pfad.startswith("/api/steuerberater/"):
                    return self.steuerberater(pfad[len("/api/steuerberater/"):], ich)
                if pfad.startswith("/api/fahrtenbuch/"):
                    return self.fahrtenbuch(pfad[len("/api/fahrtenbuch/"):], ich)
                if pfad.startswith("/api/auftragsdatei/"):
                    return self.auftragsdatei_holen(pfad[len("/api/auftragsdatei/"):])
                if pfad.startswith("/api/anfragedatei/"):          # 3.43
                    return self.anfragedatei_holen(pfad[len("/api/anfragedatei/"):], ich)
                if pfad == "/api/website-konfig.php":
                    return self.website_konfig(ich)
                if pfad.startswith("/api/beleg/"):
                    return self.beleg_holen(pfad[len("/api/beleg/"):])
                if pfad == "/api/sicherung":
                    if not hat(ich, "sicherung"):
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
                    if not hat(ich, "doku"):
                        return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
                    s = systemstatus().get("sicherung") or {}
                    datei = doku.verfahrensdokumentation_pdf(db, Path(tmp) / "Verfahrensdokumentation.pdf", VERSION, s.get("zeit"))
                else:
                    if not hat(ich, "datenschutz"):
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
        if not hat(ich, "uebersicht"):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung – bitte den Inhaber fragen.")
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

    def auftragsdatei_hochladen(self, teil, ich):
        """3.27: Foto oder Druckdatei zu einem Angebot/einer Rechnung ablegen.  POST /api/auftragsdatei/<art>/<id>?name=…"""
        if not (hat(ich, "rechnungen") or hat(ich, "angebote") or hat(ich, "versand")):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
        art, _, bid = teil.partition("/")
        try:
            bid = int(bid)
        except ValueError:
            return self.fehler(404, "Unbekannter Beleg.")
        name = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query).get("name", ["Datei"])[0]
        n = int(self.headers.get("Content-Length") or 0)
        if n <= 0 or n > 200_000_000:
            return self.fehler(400, "Die Datei ist leer oder größer als 200 MB.")
        daten = self.rfile.read(n)
        typ = (self.headers.get("Content-Type") or "").split(";")[0].strip().lower()
        with schreib_sperre:
            db = neue_db()
            try:
                db.benutzer = ich["anzeigename"]
                erg = db.auftragsdatei_speichern(art, bid, name, daten, typ)
                schreibe_protokoll(db.con, ich["anzeigename"], "Auftragsdatei hinzugefügt",
                                   f"{'Angebot' if art == 'angebot' else 'Rechnung'} {erg['nr']}", erg["name"])
                db.con.commit()
            except ValueError as ex:
                return self.fehler(400, str(ex))
            finally:
                db.con.close()
        self.senden(200, {"ok": True, **erg})

    def anfragedatei_holen(self, teil, ich):
        if not (hat(ich, "angebote") or hat(ich, "rechnungen")):
            return self.fehler(403, "Keine Berechtigung.")
        try:
            qid = int(teil.split("/")[0])
        except ValueError:
            return self.fehler(404, "Unbekannt.")
        db = neue_db()
        try:
            q, p = db.anfrage_datei_pfad(qid)
        finally:
            db.con.close()
        if not p:
            return self.fehler(404, "Datei nicht gefunden.")
        daten = p.read_bytes()
        name = q["datei_name"] or p.name
        self.send_response(200)
        self.send_header("Content-Type", "application/octet-stream")
        self.send_header("Content-Length", str(len(daten)))
        self.send_header("Content-Disposition", "attachment; filename*=UTF-8''" + urllib.parse.quote(name))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(daten)

    def website_konfig(self, ich):
        """3.43: neuen Schlüssel erzeugen und die Zugangsdatei konfig.php für den Webspace ausliefern."""
        if not hat(ich, "einstellungen"):
            return self.fehler(403, "Keine Berechtigung.")
        token = secrets.token_urlsafe(32)
        _website_zugang_schreiben({"token": token, "erstellt": dt.datetime.now().isoformat(timespec="seconds")})
        import hashlib
        db = neue_db()
        try:
            e = db.einstellungen()
            mail = (e.get("absender_email") or e.get("email") or "").strip()
            firma = re.sub(r"[^\w .,&+()-]", "", (e.get("firma") or "").strip())[:80]
            with db.con:
                schreibe_protokoll(db.con, ich["anzeigename"], "Website-Anfragen", "Zugangsdatei", "neuer Schlüssel erzeugt")
        finally:
            db.con.close()
        if not re.fullmatch(r"[^@\s'\\]+@[^@\s'\\]+", mail):
            return self.fehler(400, "Bitte zuerst unter Einstellungen → Firmendaten eine E-Mail-Adresse eintragen – an sie gehen die Hinweise auf neue Anfragen.")
        inhalt = ("<?php\n// Zugangsdatei für die Abholung der Anfragen – erzeugt von der 3D-Druck-Verwaltung "
                  f"am {dt.datetime.now():%d.%m.%Y %H:%M}.\n// Gehört in den Ordner „anfragen“ auf dem Webspace. Enthält nur einen Prüfwert, nicht den Schlüssel.\n"
                  f"return ['token_hash' => '{hashlib.sha256(token.encode()).hexdigest()}', 'mail' => '{mail}', 'firma' => '{firma}'];\n").encode("utf-8")
        self.send_response(200)
        self.send_header("Content-Type", "application/octet-stream")
        self.send_header("Content-Length", str(len(inhalt)))
        self.send_header("Content-Disposition", 'attachment; filename="konfig.php"')
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(inhalt)

    def auftragsdatei_holen(self, teil):
        try:
            fid = int(teil.split("/")[0].split("?")[0])
        except ValueError:
            return self.fehler(404, "Unbekannte Datei.")
        db = neue_db()
        try:
            f, p = db.auftragsdatei_pfad(fid)
        finally:
            db.con.close()
        if not f or not p or not p.exists():
            return self.fehler(404, "Die Datei gibt es nicht (mehr).")
        endung = p.suffix.lower()
        typ = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".heic": "image/heic", ".webp": "image/webp",
               ".gif": "image/gif", ".pdf": "application/pdf", ".txt": "text/plain; charset=utf-8"}.get(endung, "application/octet-stream")
        art = "inline" if typ != "application/octet-stream" else "attachment"
        name_ascii = re.sub(r"[^A-Za-z0-9._-]", "_", f["name"])
        self.senden(200, p.read_bytes(), typ,
                    {"Content-Disposition": f"{art}; filename=\"{name_ascii}\"; filename*=UTF-8''{urllib.parse.quote(f['name'])}"})

    def euer(self, teil, ich):
        if not hat(ich, "uebersicht"):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung – bitte den Inhaber fragen.")
        jahr = teil.partition(".")[0]
        if not (jahr.isdigit() and len(jahr) == 4):
            return self.fehler(404, "Unbekanntes Jahr.")
        db = neue_db()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                daten = kern.erzeuge_euer_pdf(db.euer_daten(jahr), Path(tmp) / "e.pdf").read_bytes()
            self.senden(200, daten, "application/pdf", {"Content-Disposition": f'inline; filename="Anlage_EUER_{jahr}.pdf"'})
        finally:
            db.con.close()

    def steuerberater(self, teil, ich):
        """3.38: ZIP für die Steuerberatung – DATEV-Buchungsstapel, einfache Liste, Anlage EÜR, Fahrtenbuch,
        Rechnungs-PDFs und Belege des Jahres."""
        import io
        import zipfile
        if not hat(ich, "uebersicht"):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung – bitte den Inhaber fragen.")
        jahr = teil.partition(".")[0]
        if not (jahr.isdigit() and len(jahr) == 4):
            return self.fehler(404, "Unbekanntes Jahr.")
        db = neue_db()
        try:
            d = db.datev_buchungen(jahr)
            puffer = io.BytesIO()
            with zipfile.ZipFile(puffer, "w", zipfile.ZIP_DEFLATED) as z, tempfile.TemporaryDirectory() as tmp:
                z.writestr(f"EXTF_Buchungsstapel_{jahr}.csv", kern.datev_csv(d))
                z.writestr(f"Einnahmen_Ausgaben_{jahr}.csv", kern.einnahmen_ausgaben_csv(d))
                try:
                    z.write(kern.erzeuge_euer_pdf(db.euer_daten(jahr), Path(tmp) / "e.pdf"), f"Anlage_EUER_{jahr}.pdf")
                except Exception as ex:
                    log(f"Steuerberater-Paket: EÜR fehlt ({ex})")
                if db.fahrten(jahr):
                    z.write(kern.erzeuge_fahrtenbuch_pdf(db.fahrtenbuch_daten(jahr), Path(tmp) / "f.pdf"), f"Fahrtenbuch_{jahr}.pdf")
                arch = archiv_ordner() / jahr
                if arch.exists():
                    for f in sorted(arch.rglob("*")):
                        if f.is_file() and f.suffix.lower() in (".pdf", ".xml"):
                            z.write(f, f"Rechnungen/{f.relative_to(arch)}")
                for a in db.ausgaben(jahr):
                    if a["beleg_datei"]:
                        pf = beleg_pfad(a["beleg_datei"])
                        if pf and pf.exists():
                            z.write(pf, f"Belege/{a['datum']}_{re.sub(r'[^A-Za-z0-9._-]+', '_', a['lieferant'] or 'Beleg')[:40]}_{a['id']}{pf.suffix}")
                z.writestr("LIES-MICH.txt", (f"Unterlagen {jahr} – {d['firma']}\r\n\r\n"
                    "EXTF_Buchungsstapel: DATEV-Import (Buchungsstapel). Kontenrahmen SKR" + d["skr"] + ", Kontenzuordnung ist ein Vorschlag.\r\n"
                    "Einnahmen_Ausgaben: dieselben Buchungen als einfache Liste (Excel).\r\n"
                    "Einnahmen = Zahlungseingänge (Zuflussprinzip), Ausgaben = erfasste Ausgaben mit Beleg im Ordner Belege.\r\n"
                    "Fahrtkosten aus dem Fahrtenbuch sind als Privateinlage gegengebucht.\r\n").encode("utf-8"))
            self.senden(200, puffer.getvalue(), "application/zip", {"Content-Disposition": f'attachment; filename="Steuerberater_{jahr}.zip"'})
        finally:
            db.con.close()

    def fahrtenbuch(self, teil, ich):
        if not (hat(ich, "ausgaben") or hat(ich, "uebersicht")):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung – bitte den Inhaber fragen.")
        jahr = teil.partition(".")[0]
        if not (jahr.isdigit() and len(jahr) == 4):
            return self.fehler(404, "Unbekanntes Jahr.")
        db = neue_db()
        try:
            with tempfile.TemporaryDirectory() as tmp:
                daten = kern.erzeuge_fahrtenbuch_pdf(db.fahrtenbuch_daten(jahr), Path(tmp) / "f.pdf").read_bytes()
            self.senden(200, daten, "application/pdf", {"Content-Disposition": f'inline; filename="Fahrtenbuch_{jahr}.pdf"'})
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
        if not hat(ich, "ausgaben"):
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
        if not hat(ich, "versand"):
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
        if not hat(ich, "sicherung"):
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

    def wiederherstellen(self, ich):
        """3.39: Sicherung einspielen. Schritt 1 „vorbereiten“ (OneDrive oder hochgeladene .db prüfen), Schritt 2 „einspielen“ (mit Passwort)."""
        if not hat(ich, "sicherung"):
            return self.fehler(403, "Sicherungen darf nur der Inhaber einspielen.")
        if EINZELPLATZ:
            return self.fehler(400, "Ohne Raspberry Pi holst du eine Sicherung im Windows-Programm zurück: Einstellungen → „Sicherung zurückholen …“.")
        q = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        arg = lambda k: q.get(k, [""])[0]
        n = int(self.headers.get("Content-Length") or 0)
        if n > 500_000_000:
            return self.fehler(400, "Die Datei ist zu groß.")
        daten = self.rfile.read(n) if n > 0 else b""
        try:
            if arg("schritt") == "vorbereiten":
                return self.senden(200, wh_vorbereiten(arg("quelle"), arg("datei"), daten))
            if arg("schritt") != "einspielen":
                return self.fehler(400, "Ungültige Anfrage.")
            try:
                import base64
                pw = base64.b64decode(self.headers.get("X-Passwort") or "").decode("utf-8")
            except Exception:
                pw = ""
            db = neue_db()
            try:
                b = db.con.execute("SELECT * FROM benutzer WHERE id=?", (ich["id"],)).fetchone()
            finally:
                db.con.close()
            if not pw_pruefen(b, pw):
                time.sleep(1.5)
                return self.fehler(400, "Das Passwort stimmt nicht.")
            return self.senden(200, dict(wh_einspielen(arg("id"), ich["anzeigename"], arg("dateien") == "1"), ok=True))
        except (ValueError, OSError, sqlite3.Error) as ex:
            return self.fehler(400, str(ex) or "Das hat nicht geklappt.")

    # ---- POST ----
    def do_POST(self):
        try:
            pfad = self.path.split("?", 1)[0]
            if pfad == "/api/login":
                return self.login()
            if pfad == "/api/logout":
                return self.senden(200, {"ok": True}, kopf={"Set-Cookie": "dv=; Path=/; Max-Age=0; HttpOnly; SameSite=Strict"})
            if pfad == "/api/anzeige/pruefen":
                # 3.48: „Sicherung jetzt prüfen“ im Detailfenster – am Pi ohne Anmeldung, sonst Inhaber/Einstellungen
                if self.client_address[0] not in ("127.0.0.1", "::1", "::ffff:127.0.0.1"):
                    ich = self.angemeldeter_benutzer()
                    if not ich:
                        return self.fehler(401, "Bitte anmelden.")
                    if not (hat(ich, "uebersicht") or hat(ich, "einstellungen")):
                        return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
                p = pruefung_lesen() or {}
                if p.get("laeuft"):
                    return self.senden(200, {"ok": True, "meldung": "Die Prüfung läuft bereits."})
                if time.time() - (p.get("zeitstempel") or 0) < 600:
                    return self.senden(200, {"ok": True, "meldung": "Gerade erst geprüft – bitte in ein paar Minuten noch einmal."})
                threading.Thread(target=sicherung_pruefen, daemon=True, name="sicherung-pruefen").start()
                return self.senden(200, {"ok": True, "meldung": "Prüfung gestartet – dauert einige Minuten."})
            if pfad == "/api/anzeige/licht":
                # 3.35: Lichtschalter der Statusanzeige – am Pi-Bildschirm ohne Anmeldung, sonst mit Recht
                am_pi = self.client_address[0] in ("127.0.0.1", "::1", "::ffff:127.0.0.1")
                wer = "Anzeige am Pi"
                if not am_pi:
                    ich = self.angemeldeter_benutzer()
                    if not ich:
                        return self.fehler(401, "Bitte anmelden.")
                    if not (hat(ich, "material") or hat(ich, "einstellungen")):
                        return self.fehler(403, "Dafür fehlt dir die Berechtigung.")
                    wer = ich["anzeigename"]
                d = self.lese_json()
                try:
                    return self.senden(200, {"ok": drucker_licht_schalten([int(d.get("nr", -1)), bool(d.get("an"))], wer)})
                except (ValueError, OSError) as ex:
                    return self.fehler(400, str(ex))
            ich = self.angemeldeter_benutzer()
            if not ich:
                return self.fehler(401, "Bitte anmelden.")
            if pfad == "/api/rpc":
                return self.rpc(ich)
            if pfad.startswith("/api/beleg/"):
                return self.beleg_hochladen(pfad[len("/api/beleg/"):], ich)
            if pfad.startswith("/api/auftragsdatei/"):
                return self.auftragsdatei_hochladen(pfad[len("/api/auftragsdatei/"):], ich)
            if pfad.startswith("/api/versand_etikett/"):
                return self.versand_etikett_hochladen(pfad[len("/api/versand_etikett/"):], ich)
            if pfad == "/api/3mf_lesen":
                # Slicer-Datei (.3mf / .gcode) lesen (nur zum Ausfüllen einer Rechnungsposition – gespeichert wird nichts)
                if not (hat(ich, "rechnungen") or hat(ich, "angebote")):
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
                    for x in pl["filamente"]:
                        x["material_id"] = kern.material_vorschlag(mats, x.get("typ"), x.get("farbe"))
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
            if pfad == "/api/wiederherstellen":
                return self.wiederherstellen(ich)
            if pfad == "/api/erechnung_lesen":
                # E-Rechnung eines Lieferanten lesen (nur zum Vorausfüllen – gespeichert wird nichts)
                if not hat(ich, "ausgaben"):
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
        bekannt = LESEND | SCHREIBEND | set(SONDER) | {"ich", "rechte_liste", "mail_texte", "mail_texte_beleg", "mail_absender", "letzte_sicherung", "konstanten",
                                                       "systemstatus", "stand", "drucker_status", "drucker_licht", "warteschlange",
                                                       "ntfy_test", "sicherung_pruefen", "onedrive_sicherungen", "wiederherstellung_status",
                   "website_status", "website_abrufen"}
        if methode not in bekannt:
            return self.fehler(400, "Unbekannte Funktion.")
        if not darf(ich, methode, args):
            return self.fehler(403, "Dafür fehlt dir die Berechtigung – bitte den Inhaber fragen.")
        if methode == "ich":
            return self.senden(200, {"ergebnis": ich})
        if methode == "rechte_liste":
            return self.senden(200, {"ergebnis": {"rechte": [dict(key=k, bereich=b, text=t) for k, b, t in RECHTE],
                                                  "rollen": {r: sorted(v) for r, v in ROLLEN_RECHTE.items()}}})
        if methode == "kategorien":
            return self.senden(200, {"ergebnis": kern.KATEGORIEN})
        if methode == "konstanten":
            return self.senden(200, {"ergebnis": {"zahlungsarten": kern.ZAHLUNGSARTEN, "mahnstufen": kern.MAHNSTUFEN,
                                                  "angebot_status": kern.ANGEBOT_STATUS, "verbrauch_gruende": kern.VERBRAUCH_GRUENDE,
                                                  "logo_modi": kern.LOGO_MODI, "fahrt_zwecke": kern.FAHRT_ZWECKE,
                                                  "version": VERSION}})
        if methode == "systemstatus":
            return self.senden(200, {"ergebnis": systemstatus()})
        if methode == "drucker_status":
            return self.senden(200, {"ergebnis": drucker_zustaende()})
        if methode == "warteschlange":            # 3.42
            db = neue_db()
            try:
                return self.senden(200, {"ergebnis": db.warteschlange(drucker_zustaende())})
            finally:
                db.con.close()
        if methode == "ntfy_test":
            ok, text = ntfy_senden("Testnachricht", "Druckbüro: Benachrichtigungen funktionieren.", tags=["white_check_mark"], test=True)
            return self.senden(200, {"ergebnis": text}) if ok else self.fehler(400, text)
        if methode == "onedrive_sicherungen":
            try:
                return self.senden(200, {"ergebnis": onedrive_sicherungen()})
            except (ValueError, OSError) as ex:
                return self.fehler(400, str(ex))
            except Exception:
                return self.fehler(400, "OneDrive antwortet nicht.")
        if methode == "website_status":           # 3.43
            return self.senden(200, {"ergebnis": website_status()})
        if methode == "website_abrufen":
            try:
                erg = anfragen_abholen(manuell=True)
                try:
                    g = galerie_abgleichen(manuell=True)
                    erg = dict(erg, galerie=g.get("meldung"), meldung=f"{erg.get('meldung', '')} {g.get('meldung', '')}".strip())
                except Exception as ex:
                    erg = dict(erg, galerie=str(ex))
                return self.senden(200, {"ergebnis": erg})
            except ValueError as ex:
                return self.fehler(400, str(ex))
        if methode == "wiederherstellung_status":
            return self.senden(200, {"ergebnis": dict(WH_STATUS)})
        if methode == "sicherung_pruefen":
            threading.Thread(target=sicherung_pruefen, daemon=True, name="sicherung-pruefen").start()
            return self.senden(200, {"ergebnis": "gestartet"})
        if methode == "drucker_licht":
            try:
                return self.senden(200, {"ergebnis": drucker_licht_schalten(args, ich["anzeigename"])})
            except (ValueError, OSError) as ex:
                return self.fehler(400, str(ex) or "Licht konnte nicht geschaltet werden.")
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
            if methode == "mail_absender":
                return self.senden(200, {"ergebnis": kern.absender_mail(db.einstellungen(), str(args[0]))})
            if methode == "mail_texte_beleg":
                return self.senden(200, {"ergebnis": list(belege_pdf.mail_texte_beleg(db, str(args[0]), int(args[1])))})
            if methode in SONDER:
                with schreib_sperre:
                    return self.senden(200, {"ergebnis": nach_json(SONDER[methode](db, ich, *args))})
            if methode in SCHREIBEND:
                with schreib_sperre:
                    vorher = vorher_lesen(db, methode, args)
                    if (methode == "setze_status" and not hat(ich, "zahlungen_loeschen") and len(args) > 1 and args[1] == "Versendet"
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
    threading.Thread(target=_benachrichtigungen, daemon=True, name="benachrichtigungen").start()     # 3.38
    threading.Thread(target=_sicherung_woechentlich, daemon=True, name="sicherung-pruefen").start()
    threading.Thread(target=_website_anfragen, daemon=True, name="website-anfragen").start()       # 3.43
    threading.Thread(target=_messen, daemon=True, name="messwerte").start()                         # 3.48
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
