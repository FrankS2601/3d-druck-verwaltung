# -*- coding: utf-8 -*-
"""Kernfunktionen der 3D-Druck-Verwaltung: Datenbank, Kalkulation, PDF, Outlook."""
import datetime as dt
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from pathlib import Path

APP_NAME = "3D-Druck-Verwaltung"


# --------------------------------------------------------------------------
# Speicherorte
# --------------------------------------------------------------------------
def _dokumente() -> Path:
    """Echter Dokumente-Ordner (auch wenn er z. B. per OneDrive umgeleitet ist)."""
    if sys.platform.startswith("win"):
        try:
            import ctypes
            puffer = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, puffer) == 0 and puffer.value:
                return Path(puffer.value)
        except Exception:
            pass
    return Path.home() / "Documents"


def daten_ordner() -> Path:
    """Daten liegen unter Dokumente\\3D-Druck-Verwaltung (gut zu finden und zu sichern)."""
    basis = os.environ.get("DRUCKVERWALTUNG_DATEN")
    if basis:
        p = Path(basis)
    else:
        p = _dokumente() / APP_NAME
    p.mkdir(parents=True, exist_ok=True)
    (p / "Rechnungen").mkdir(exist_ok=True)
    (p / "Sicherungen").mkdir(exist_ok=True)
    return p


DB_DATEI = lambda: daten_ordner() / "daten.db"

# Für wen das Programm erstellt wurde (erscheint im Programm, in der Statusanzeige und als Autor der PDFs)
INHABER_NAME = ""   # leer = Name kommt aus den Einstellungen (Inhaber/in)

MATERIALHINWEIS_ALLGEMEIN = ("3D-gedruckte Teile sind keine Sicherheitsteile und – sofern nicht ausdrücklich vereinbart – nicht "
                             "für den Kontakt mit Lebensmitteln bestimmt.")
STANDARD_EINSTELLUNGEN = {
    "ntfy_server": "https://ntfy.sh", "ntfy_thema": "", "ntfy_fertig": "1", "ntfy_stoerung": "1", "ntfy_sicherung": "1",
    "ntfy_anfrage": "1", "website_anfragen_url": "",   # 3.43
    "datev_berater": "", "datev_mandant": "", "datev_skr": "03",
    "mindestpreis": "5,00",
    "materialhinweis_allgemein": MATERIALHINWEIS_ALLGEMEIN,
    "km_satz": "0.30",
    "firma": "",
    "inhaber": INHABER_NAME,
    "strasse": "",
    "plz_ort": "",
    "telefon": "",
    "email": "",
    "web": "",
    "steuernr": "",
    "bank": "",
    "iban": "",
    "bic": "",
    "ku": "1",
    "ust_satz": "19",
    "zahlungsziel": "14",
    "maschinensatz": "1,50",
    "aufschlag": "30",
    "mail_betreff": "Rechnung {NR} – {FIRMA}",
    "mail_text": "Guten Tag {NAME},\n\nvielen Dank für Ihren Auftrag! Anbei erhalten Sie die "
                 "Rechnung {NR} über {BETRAG} als PDF.\nBitte überweisen Sie den Betrag bis "
                 "zum {FAELLIG}.\n\nViele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}",
    "einleitung": "Vielen Dank für Ihren Auftrag. Ich berechne Ihnen folgende Leistungen:",
    "schluss": "Vielen Dank für Ihr Vertrauen!",
    "pdf_ordner": "",
    "ust_idnr": "",
    "logo_modus": "kein",
    "angebot_gueltig": "30",
    "einleitung_angebot": "Vielen Dank für Ihre Anfrage. Gerne biete ich Ihnen Folgendes an:",
    "schluss_angebot": "Ich freue mich auf Ihren Auftrag!",
    "mail_betreff_angebot": "Angebot {NR} – {FIRMA}",
    "mail_text_angebot": "Guten Tag {NAME},\n\nvielen Dank für Ihre Anfrage! Anbei erhalten Sie mein Angebot {NR} über "
                         "{BETRAG} als PDF. Das Angebot ist gültig bis {GUELTIG}.\n\nViele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}",
    "mail_betreff_storno": "Stornorechnung {NR} – {FIRMA}",
    "mail_text_storno": "Guten Tag {NAME},\n\nanbei erhalten Sie die Stornorechnung {NR} zur Rechnung {RECHNUNG}. "
                        "Die Rechnung {RECHNUNG} ist damit aufgehoben.\n\nViele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}",
    "mahnfrist": "7",
    # Verfahrensdokumentation: Angaben, die das Programm nicht selbst kennt (leer = im PDF rot „bitte ergänzen“)
    "vd_taetigkeit": "", "vd_steuerberatung": "", "vd_standort": "", "vd_bar": "", "vd_papier": "", "vd_wiederherstellung": "",
    "mahngebuehr": "0",
    "mail_betreff_mahnung": "{STUFE} zur Rechnung {RECHNUNG} – {FIRMA}",
    # 3.3: „Ihr Kontakt: …“ (wer die Rechnung / das Angebot angelegt hat) auf Belegen zeigen
    "ansprechpartner_zeigen": "1",
    # 3.10: GiroCode (EPC-QR-Code) auf Rechnungen und Mahnungen; Kontoinhaber leer = Inhaber/in
    "girocode": "1",
    "kontoinhaber": "",
    # 3.11: Versandetikett auf A4 – welche Hälfte ist das Klebeetikett ("oben" / "unten")
    "etikett_haelfte": "oben",
    "versand_dienst": "DHL",
    # 3.17: eigene Absender-Adressen je Belegart (leer = allgemeine E-Mail-Adresse)
    "mail_von_rechnung": "", "mail_von_angebot": "", "mail_von_mahnung": "",
    "mail_von_zahlung": "", "mail_von_versand": "",   # 3.19
    # 3.21: Briefe
    "mail_von_brief": "",
    # 3.22: Gewicht der Verpackung für den Versandvorschlag (Gramm)
    "verpackung_gramm": "150",
    "mail_betreff_brief": "{BETREFF} – {FIRMA}",
    "mail_text_brief": "Guten Tag {NAME},\n\nanbei erhalten Sie mein Schreiben „{BETREFF}“ als PDF.\n\n"
                       "Viele Grüße\n{INHABER}\n{FIRMA}",
    # 3.19: Zahlungs- und Versandbestätigung per E-Mail
    "mail_betreff_zahlung": "Zahlungseingang zur Rechnung {RECHNUNG} – {FIRMA}",
    "mail_text_zahlung": "Guten Tag {NAME},\n\nvielen Dank! Ihre Zahlung über {BETRAG} vom {DATUM} zur Rechnung {RECHNUNG} "
                         "ist bei mir eingegangen. {STAND}\n\nViele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}",
    "mail_betreff_versand": "Ihre Bestellung ist unterwegs – Rechnung {RECHNUNG} – {FIRMA}",
    "mail_text_versand": "Guten Tag {NAME},\n\nIhre Bestellung zur Rechnung {RECHNUNG} ist mit {DIENST} an Sie unterwegs.\n"
                         "Sendungsnummer: {SENDUNGSNUMMER}\nSendungsverfolgung: {LINK}\n\n"
                         "Viel Freude damit!\n\nViele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}",
    "mail_text_mahnung": "Guten Tag {NAME},\n\nsicher ist es Ihrer Aufmerksamkeit entgangen: Die Rechnung {RECHNUNG} "
                         "über {BETRAG} ist noch offen. Anbei erhalten Sie die {STUFE} als PDF. Bitte überweisen Sie den "
                         "offenen Betrag bis zum {FRIST}.\n\nSollte sich Ihre Zahlung mit diesem Schreiben überschnitten haben, "
                         "betrachten Sie es bitte als gegenstandslos.\n\nViele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}",
}

ZAHLUNGSARTEN = ["Überweisung", "Bar", "PayPal", "Karte / EC", "Sonstiges"]

# 3.22: Versandarten (Startliste; Preise = Porto laut Paketdienst, Stand siehe VERSANDARTEN_STAND – frei änderbar).
# (Name, Dienst, max. Gewicht in g, Maße/Größe, Preis)
VERSANDARTEN_STAND = "DHL: Online-Preise ab 01.01.2027 · Hermes: Online, ab 02.03.2026 · DPD: Paketshop, Stand April 2026"
VERSANDARTEN_START = [
    ("DHL Päckchen S", "DHL", 1000, "bis 35 × 25 × 5 cm", 4.49),
    ("DHL Päckchen M", "DHL", 1000, "bis 60 × 30 × 15 cm", 5.19),
    ("DHL Paket bis 2 kg", "DHL", 2000, "bis 60 × 30 × 15 cm", 6.19),
    ("DHL Paket bis 5 kg", "DHL", 5000, "bis 120 × 60 × 60 cm", 7.69),
    ("DHL Paket bis 10 kg", "DHL", 10000, "bis 120 × 60 × 60 cm", 11.49),
    ("DHL Paket bis 20 kg", "DHL", 20000, "bis 120 × 60 × 60 cm", 19.99),
    ("DHL Paket bis 31,5 kg", "DHL", 31500, "bis 120 × 60 × 60 cm", 24.99),
    ("Hermes Päckchen", "Hermes", 25000, "längste + kürzeste Seite bis 37 cm", 5.19),
    ("Hermes S-Paket", "Hermes", 25000, "längste + kürzeste Seite bis 50 cm", 5.79),
    ("Hermes M-Paket", "Hermes", 25000, "längste + kürzeste Seite bis 80 cm", 6.99),
    ("Hermes L-Paket", "Hermes", 25000, "längste + kürzeste Seite bis 120 cm", 10.99),
    ("Hermes XL-Paket (Abholung)", "Hermes", 31500, "Sperrgut, nur mit Abholung", 28.99),
    ("Hermes XXL-Paket (Abholung)", "Hermes", 31500, "Sperrgut, nur mit Abholung", 33.99),
    ("Hermes Päckchen an PaketShop", "Hermes", 25000, "bis 37 cm, Zustellung an PaketShop", 3.99),
    ("Hermes S-Paket an PaketShop", "Hermes", 25000, "bis 50 cm, Zustellung an PaketShop", 4.89),
    ("Hermes M-Paket an PaketShop", "Hermes", 25000, "bis 80 cm, Zustellung an PaketShop", 5.90),
    ("Hermes L-Paket an PaketShop", "Hermes", 25000, "bis 120 cm, Zustellung an PaketShop", 9.90),
    ("DPD XS-Paket", "DPD", 20000, "längste + kürzeste Seite bis 35 cm", 5.15),
    ("DPD S-Paket", "DPD", 20000, "längste + kürzeste Seite bis 50 cm", 5.45),
    ("DPD M-Paket", "DPD", 20000, "längste + kürzeste Seite bis 70 cm", 6.95),
    ("DPD L-Paket", "DPD", 20000, "längste + kürzeste Seite bis 90 cm", 10.95),
    ("DPD XL-Paket", "DPD", 20000, "bis maximales Gurtmaß", 18.69),
    ("DPD XS Shop2Shop", "DPD", 20000, "bis 35 cm, Zustellung an Paketshop", 3.59),
    ("DPD S Shop2Shop", "DPD", 20000, "bis 50 cm, Zustellung an Paketshop", 4.09),
    ("DPD M Shop2Shop", "DPD", 20000, "bis 70 cm, Zustellung an Paketshop", 5.78),
    ("DPD L Shop2Shop", "DPD", 20000, "bis 90 cm, Zustellung an Paketshop", 10.79),
]
# 3.24: Briefversand (Preise ab 01.01.2027, Genehmigung der Bundesnetzagentur vorbehalten). Briefe höchstens 3 cm hoch.
VERSANDARTEN_POST = [
    ("Deutsche Post Großbrief", "Deutsche Post", 1000, "bis 35,3 × 25 cm, höchstens 3 cm hoch, ohne Sendungsverfolgung", 2.35),
    ("Deutsche Post Maxibrief", "Deutsche Post", 2000, "höchstens 3 cm hoch, ohne Sendungsverfolgung", 5.00),
    ("Deutsche Post Warensendung bis 1 kg", "Deutsche Post", 1000, "Laufzeit ca. 4 Werktage, ohne Sendungsverfolgung", 3.10),
    ("Deutsche Post Warensendung bis 2 kg", "Deutsche Post", 2000, "Laufzeit ca. 4 Werktage, ohne Sendungsverfolgung", 4.00),
    ("Deutsche Post Großbrief + Einschreiben Einwurf", "Deutsche Post", 1000, "höchstens 3 cm hoch, mit Sendungsnummer", 4.70),
    ("Deutsche Post Maxibrief + Einschreiben Einwurf", "Deutsche Post", 2000, "höchstens 3 cm hoch, mit Sendungsnummer", 7.35),
]
VERSANDARTEN_STAND += " · Deutsche Post: Briefporto ab 01.01.2027"
VERSAND_PRAEFIX = "Versand: "
MINDEST_PRAEFIX = "Mindestauftragswert"   # 3.30: automatischer Aufschlag bis zum Mindestpreis
RABATT_PRAEFIX = "Nachlass"              # 3.42: automatische Nachlass-Position
RABATT_MUSTER = re.compile(r"^Nachlass( [0-9.,]+ %)?$")

# 3.21: Briefvorlagen (werden beim ersten Öffnen einmalig angelegt; danach frei änderbar).
# Platzhalter: {NAME} {FIRMA} {INHABER} {DATUM} {KDNR} {STEUERNR} – [eckige Klammern] = von Hand ausfüllen.
_GRUSS = "\n\nMit freundlichen Grüßen\n\n{INHABER}\n{FIRMA}"
BRIEFVORLAGEN = [
    ("Allgemeiner Brief", "[Betreff]", "Guten Tag {NAME},\n\n[Text]" + _GRUSS),
    ("Auftragsbestätigung", "Auftragsbestätigung",
     "Guten Tag {NAME},\n\nvielen Dank für Ihren Auftrag. Hiermit bestätige ich Ihnen:\n\n"
     "Teil(e): [Beschreibung]\nMenge: [Anzahl]\nMaterial und Farbe: [z. B. PLA, Schwarz]\nPreis: [Betrag] (laut Angebot [Nr.])\n"
     "Voraussichtliche Fertigstellung: [Datum]\nLieferung: [Versand / Abholung]\n\n"
     "Die Rechnung erhalten Sie mit der Lieferung. Bei Fragen erreichen Sie mich jederzeit per E-Mail." + _GRUSS),
    ("Rückfrage zum Auftrag", "Rückfrage zu Ihrer Anfrage",
     "Guten Tag {NAME},\n\nvielen Dank für Ihre Anfrage. Damit ich Ihren Auftrag umsetzen kann, benötige ich noch folgende Angaben:\n\n"
     "– [z. B. die Druckdatei als STL oder 3MF]\n– [z. B. die genauen Maße]\n– [z. B. die gewünschte Farbe]\n\n"
     "Sobald mir die Angaben vorliegen, melde ich mich mit einem Angebot." + _GRUSS),
    ("Absage einer Anfrage", "Ihre Anfrage",
     "Guten Tag {NAME},\n\nvielen Dank für Ihr Interesse an {FIRMA}. Leider kann ich Ihren Auftrag nicht übernehmen, weil "
     "[Grund, z. B. es sich um ein sicherheitsrelevantes Teil handelt / die Lizenz des Modells den Druck durch einen Druckdienst nicht "
     "erlaubt / das Teil größer als mein Bauraum ist].\n\nIch bitte um Ihr Verständnis und freue mich, wenn ich Ihnen bei einem "
     "anderen Projekt helfen kann." + _GRUSS),
    ("Lieferschein / Begleitschreiben", "Lieferschein zu Rechnung [Nr.]",
     "Guten Tag {NAME},\n\nanbei erhalten Sie Ihre Bestellung:\n\n[Pos. – Beschreibung – Menge]\n\n"
     "Hinweise zum Material: Teile aus PLA sind nicht für hohe Temperaturen (über ca. 50 °C), die Spülmaschine oder dauerhafte "
     "Sonneneinstrahlung geeignet. 3D-gedruckte Teile sind keine Sicherheitsteile.\n\n"
     "Bitte prüfen Sie die Lieferung nach Erhalt. Viel Freude damit!" + _GRUSS),
    ("Lizenzbestätigung des Kunden", "Bestätigung der Druckrechte",
     "Guten Tag {NAME},\n\nfür den Druck Ihrer Datei „[Dateiname / Modell]“ bitte ich Sie um eine kurze Bestätigung:\n\n"
     "Ich bestätige, dass ich die Rechte an der genannten Datei besitze bzw. die Lizenz den Druck durch einen Druckdienstleister "
     "erlaubt, und stelle {FIRMA} von Ansprüchen Dritter frei.\n\nQuelle / Lizenz: [z. B. MakerWorld, Standard Digital File License]\n\n"
     "Ort, Datum: ______________________\n\nUnterschrift: ______________________\n\n"
     "Bitte senden Sie mir die unterschriebene Bestätigung als Foto oder Scan zurück." + _GRUSS),
    ("Terminverschiebung", "Neuer Liefertermin für Ihren Auftrag",
     "Guten Tag {NAME},\n\nleider kann ich den vereinbarten Termin [alter Termin] nicht halten, weil [Grund]. "
     "Neuer voraussichtlicher Termin: [neuer Termin].\n\nIch bitte die Verzögerung zu entschuldigen. Wenn der neue Termin für Sie "
     "nicht passt, sagen Sie mir bitte Bescheid." + _GRUSS),
    ("Reklamation – berechtigt", "Ihre Reklamation vom [Datum]",
     "Guten Tag {NAME},\n\nvielen Dank für Ihre Nachricht und die Fotos. Sie haben recht, das Teil entspricht nicht der "
     "vereinbarten Qualität. Ich biete Ihnen an: [einen kostenlosen Ersatzdruck / eine Gutschrift über Betrag].\n\n"
     "[Ein bereits geliefertes Teil müssen Sie nicht zurücksenden.] Bitte teilen Sie mir kurz mit, ob das für Sie passt." + _GRUSS),
    ("Reklamation – abgelehnt", "Ihre Reklamation vom [Datum]",
     "Guten Tag {NAME},\n\nvielen Dank für Ihre Nachricht. Ich habe Ihre Reklamation sorgfältig geprüft. Leider kann ich sie nicht "
     "anerkennen, weil [Grund, z. B. das Teil den vereinbarten Angaben entspricht / der Schaden durch Hitze oder unsachgemäße Nutzung "
     "entstanden ist].\n\nIch habe Sie vor dem Auftrag darauf hingewiesen, dass 3D-gedruckte Teile nicht für sicherheitsrelevante "
     "Zwecke und nur im beschriebenen Rahmen geeignet sind. Gern unterbreite ich Ihnen ein Angebot für eine Neuanfertigung." + _GRUSS),
    ("Dankeschön / Bitte um Bewertung", "Vielen Dank für Ihren Auftrag",
     "Guten Tag {NAME},\n\nvielen Dank für Ihren Auftrag – ich hoffe, die Teile gefallen Ihnen!\n\n"
     "Wenn Sie zufrieden waren, freue ich mich sehr über eine kurze Bewertung: [Link]\n\n"
     "Für Ihr nächstes Projekt bin ich gern wieder für Sie da." + _GRUSS),
    ("Zahlungsvereinbarung", "Vereinbarung zur Zahlung der Rechnung [Nr.]",
     "Guten Tag {NAME},\n\nwie besprochen bestätige ich Ihnen folgende Vereinbarung zur Rechnung [Nr.] über [Betrag]:\n\n"
     "[Rate 1: Betrag bis Datum]\n[Rate 2: Betrag bis Datum]\n\nBitte geben Sie bei jeder Überweisung die Rechnungsnummer an. "
     "Wird eine Rate nicht pünktlich gezahlt, wird der gesamte Restbetrag sofort fällig." + _GRUSS),
    ("Gutschrift / Erstattung", "Erstattung zur Rechnung [Nr.]",
     "Guten Tag {NAME},\n\nhiermit bestätige ich Ihnen die Erstattung von [Betrag] zur Rechnung [Nr.]. Der Betrag wird am "
     "[Datum] auf Ihr Konto [IBAN, letzte 4 Stellen] überwiesen.\n\nGrund: [z. B. Rücknahme / Teilstorno]" + _GRUSS),
    ("Kündigung", "Kündigung [Vertrag / Kundennummer]",
     "Sehr geehrte Damen und Herren,\n\nhiermit kündige ich den [Vertrag / das Abo] mit der Vertrags- bzw. Kundennummer [Nr.] "
     "fristgerecht zum nächstmöglichen Zeitpunkt.\n\nBitte bestätigen Sie mir die Kündigung und den Beendigungszeitpunkt "
     "schriftlich." + _GRUSS),
    ("Schreiben an Behörden", "Steuernummer {STEUERNR} – [Anliegen]",
     "Sehr geehrte Damen und Herren,\n\n[Anliegen]\n\nFür Rückfragen erreichen Sie mich per E-Mail oder unter der oben "
     "genannten Anschrift." + _GRUSS),
]

# 3.52: Absage-Mail beim Ablehnen einer Anfrage / Rückmeldung bei abgelehntem Angebot
ABSAGE_GRUENDE = [
    ("kapazitaet", "Keine Kapazität / Termin nicht machbar",
     "ich den Auftrag zum gewünschten Termin leider nicht umsetzen kann"),
    ("lizenz", "Lizenz erlaubt den Druck nicht",
     "die Lizenz des Modells den Druck durch einen Druckdienst nicht erlaubt"),
    ("sicherheit", "Sicherheitsrelevantes Teil",
     "es sich um ein sicherheitsrelevantes Teil handelt, das ich grundsätzlich nicht drucke"),
    ("marke", "Geschützte Figur oder Marke",
     "das Motiv eine geschützte Figur oder Marke zeigt, die ich ohne Erlaubnis des Rechteinhabers nicht drucken darf"),
    ("technik", "Technisch nicht druckbar",
     "sich das Teil mit meinen Druckern nicht in der nötigen Größe, Genauigkeit oder im passenden Material herstellen lässt"),
    ("eigen", "Eigener Grund", "[Grund]"),
]
_ABSAGE_STANDARD = ("Guten Tag {NAME},\n\nvielen Dank für Ihr Interesse an {FIRMA}. Leider kann ich Ihren Auftrag nicht übernehmen, weil "
                    "[Grund].\n\nIch bitte um Ihr Verständnis und freue mich, wenn ich Ihnen bei einem anderen Projekt helfen kann." + _GRUSS)
_ANGEBOT_ABGELEHNT = ("Guten Tag {NAME},\n\nvielen Dank für Ihre Rückmeldung zu meinem Angebot {NR}. Schade, dass es diesmal nicht "
                      "gepasst hat. Wenn Sie mögen, sagen Sie mir gern kurz, woran es lag (zum Beispiel Preis, Termin oder Material) – "
                      "das hilft mir, meine Angebote zu verbessern.\n\nWenn Sie später wieder etwas gedruckt haben möchten, melden Sie "
                      "sich jederzeit gern." + _GRUSS)
MAHNSTUFEN = {1: "Zahlungserinnerung", 2: "1. Mahnung", 3: "2. Mahnung"}
ANGEBOT_STATUS = ["Entwurf", "Versendet", "Angenommen", "Abgelehnt"]
VERBRAUCH_GRUENDE = ["Fehldruck", "Testdruck", "Eigenbedarf", "Muster / Werbung", "Lager (auf Vorrat gedruckt)", "Sonstiges"]
LOGO_MODI = ["kein", "1", "2", "3", "zufall_rechnung", "zufall_kunde"]
AUFBEWAHRUNG_JAHRE = 8

STATUS = ["Entwurf", "Versendet", "Bezahlt", "Storniert"]

# --------------------------------------------------------------------------
# Eingehende E-Rechnungen (XRechnung / ZUGFeRD-XML) lesen – UBL und CII
# --------------------------------------------------------------------------
def _ln(tag):
    return tag.rsplit("}", 1)[-1]


def _kind(el, *namen):
    """Erstes Unterelement entlang der lokalen Namen (Namensräume egal)."""
    for name in namen:
        if el is None:
            return None
        el = next((c for c in el if _ln(c.tag) == name), None)
    return el


def _text(el, *namen):
    e = _kind(el, *namen) if namen else el
    return (e.text or "").strip() if e is not None and e.text else ""


def _betrag(t):
    try:
        return round(float(t), 2)
    except (TypeError, ValueError):
        return None


def _datum_cii(t):
    t = re.sub(r"\D", "", t or "")
    return f"{t[:4]}-{t[4:6]}-{t[6:8]}" if len(t) >= 8 else ""


def xrechnung_lesen(daten: bytes) -> dict:
    """Liest die wichtigsten Angaben einer E-Rechnung (XRechnung/ZUGFeRD-XML, Syntax UBL oder CII).
    Ergebnis: nr, datum, faellig, lieferant, ustid, kaeufer, netto, steuer, betrag, waehrung, iban, positionen[], art."""
    import xml.etree.ElementTree as ET
    if not daten or len(daten) > 5_000_000:
        raise ValueError("Die Datei ist leer oder zu groß für eine E-Rechnung.")
    if b"<!DOCTYPE" in daten[:2000].upper() or b"<!ENTITY" in daten[:4000].upper():
        raise ValueError("Diese XML-Datei wird aus Sicherheitsgründen nicht gelesen.")
    try:
        wurzel = ET.fromstring(daten)
    except ET.ParseError:
        raise ValueError("Die Datei ist keine gültige XML-Datei.")
    art = _ln(wurzel.tag)
    d = dict(nr="", datum="", faellig="", lieferant="", ustid="", kaeufer="", netto=None, steuer=None, betrag=None,
             waehrung="EUR", iban="", positionen=[], art="")
    if art in ("Invoice", "CreditNote"):                       # UBL
        d["art"] = "Gutschrift" if art == "CreditNote" else "Rechnung"
        d["nr"], d["datum"], d["faellig"] = _text(wurzel, "ID"), _text(wurzel, "IssueDate"), _text(wurzel, "DueDate")
        d["waehrung"] = _text(wurzel, "DocumentCurrencyCode") or "EUR"
        sp = _kind(wurzel, "AccountingSupplierParty", "Party")
        d["lieferant"] = _text(sp, "PartyLegalEntity", "RegistrationName") or _text(sp, "PartyName", "Name")
        d["ustid"] = _text(sp, "PartyTaxScheme", "CompanyID")
        kp = _kind(wurzel, "AccountingCustomerParty", "Party")
        d["kaeufer"] = _text(kp, "PartyLegalEntity", "RegistrationName") or _text(kp, "PartyName", "Name")
        mt = _kind(wurzel, "LegalMonetaryTotal")
        d["netto"] = _betrag(_text(mt, "TaxExclusiveAmount"))
        d["betrag"] = _betrag(_text(mt, "PayableAmount")) if _text(mt, "PayableAmount") else _betrag(_text(mt, "TaxInclusiveAmount"))
        d["steuer"] = _betrag(_text(wurzel, "TaxTotal", "TaxAmount"))
        d["iban"] = _text(wurzel, "PaymentMeans", "PayeeFinancialAccount", "ID")
        if not d["faellig"]:
            d["faellig"] = _text(wurzel, "PaymentMeans", "PaymentDueDate")
        for z in (c for c in wurzel if _ln(c.tag) in ("InvoiceLine", "CreditNoteLine")):
            menge = _kind(z, "InvoicedQuantity") if _kind(z, "InvoicedQuantity") is not None else _kind(z, "CreditedQuantity")
            d["positionen"].append(dict(name=_text(z, "Item", "Name") or _text(z, "Item", "Description"),
                                        menge=_betrag(_text(menge)), einheit=(menge.get("unitCode") if menge is not None else "") or "",
                                        betrag=_betrag(_text(z, "LineExtensionAmount"))))
    elif art == "CrossIndustryInvoice":                         # CII (auch ZUGFeRD/Factur-X)
        dok = _kind(wurzel, "ExchangedDocument")
        typ = _text(dok, "TypeCode")
        d["art"] = "Gutschrift" if typ in ("381", "261") else "Rechnung"
        d["nr"] = _text(dok, "ID")
        d["datum"] = _datum_cii(_text(dok, "IssueDateTime", "DateTimeString"))
        tr = _kind(wurzel, "SupplyChainTradeTransaction")
        ag = _kind(tr, "ApplicableHeaderTradeAgreement")
        sp = _kind(ag, "SellerTradeParty")
        d["lieferant"] = _text(sp, "Name")
        for reg in (c for c in (sp if sp is not None else []) if _ln(c.tag) == "SpecifiedTaxRegistration"):
            if _text(reg, "ID"):
                d["ustid"] = _text(reg, "ID")
                break
        d["kaeufer"] = _text(ag, "BuyerTradeParty", "Name")
        st = _kind(tr, "ApplicableHeaderTradeSettlement")
        d["waehrung"] = _text(st, "InvoiceCurrencyCode") or "EUR"
        sm = _kind(st, "SpecifiedTradeSettlementHeaderMonetarySummation")
        d["netto"] = _betrag(_text(sm, "TaxBasisTotalAmount"))
        d["steuer"] = _betrag(_text(sm, "TaxTotalAmount"))
        d["betrag"] = _betrag(_text(sm, "DuePayableAmount")) if _text(sm, "DuePayableAmount") else _betrag(_text(sm, "GrandTotalAmount"))
        d["faellig"] = _datum_cii(_text(st, "SpecifiedTradePaymentTerms", "DueDateDateTime", "DateTimeString"))
        d["iban"] = _text(st, "SpecifiedTradeSettlementPaymentMeans", "PayeePartyCreditorFinancialAccount", "IBANID")
        for z in (c for c in (tr if tr is not None else []) if _ln(c.tag) == "IncludedSupplyChainTradeLineItem"):
            menge = _kind(z, "SpecifiedLineTradeDelivery", "BilledQuantity")
            d["positionen"].append(dict(name=_text(z, "SpecifiedTradeProduct", "Name"), menge=_betrag(_text(menge)),
                                        einheit=(menge.get("unitCode") if menge is not None else "") or "",
                                        betrag=_betrag(_text(z, "SpecifiedLineTradeSettlement",
                                                             "SpecifiedTradeSettlementLineMonetarySummation", "LineTotalAmount"))))
    else:
        raise ValueError("Das ist keine E-Rechnung (XRechnung/ZUGFeRD). Bitte die XML-Datei der Rechnung wählen.")
    if d["betrag"] is None or not d["lieferant"]:
        raise ValueError("In der E-Rechnung fehlen Betrag oder Lieferant – bitte die Angaben von Hand eintragen.")
    if d["art"] == "Gutschrift":
        d["betrag"] = -abs(d["betrag"])
    return d


def xrechnung_beschreibung(d) -> str:
    """Kurzer Text für das Feld „Beschreibung“ einer Ausgabe."""
    namen = [p["name"] for p in d.get("positionen", []) if p.get("name")]
    text = f"{d.get('art') or 'Rechnung'} {d.get('nr', '')}".strip()
    if namen:
        text += ": " + ", ".join(namen[:3]) + (f" und {len(namen) - 3} weitere" if len(namen) > 3 else "")
    return text[:200]


def xrechnung_html(d, titel="E-Rechnung") -> str:
    """Lesbare Ansicht einer E-Rechnung (für Browser und PC)."""
    import html
    h = lambda t: html.escape(str(t or ""))
    e = lambda b: euro(b) if b is not None else "–"
    einheiten = {"H87": "Stück", "C62": "Stück", "XPP": "Stück", "KGM": "kg", "GRM": "g", "HUR": "Std.", "MTR": "m",
                 "LS": "pauschal", "DAY": "Tag(e)", "MIN": "Min.", "LTR": "l", "SET": "Set"}
    zeilen = "".join(f"<tr><td>{h(p['name'])}</td><td class=r>{h(zahl_de(p['menge'], 2) if p['menge'] is not None else '')} "
                     f"{h(einheiten.get(p['einheit'], p['einheit']))}</td><td class=r>{e(p['betrag'])}</td></tr>" for p in d.get("positionen", []))
    return f"""<!doctype html><html lang=de><head><meta charset=utf-8><meta name=viewport content="width=device-width,initial-scale=1">
<title>{h(titel)}</title><style>
body{{font:15px/1.5 system-ui,Segoe UI,sans-serif;color:#14262D;background:#F3F6F7;margin:0;padding:24px}}
main{{max-width:760px;margin:auto;background:#fff;border:1px solid #D3DEE2;border-radius:12px;padding:24px 28px}}
h1{{font-size:22px;margin:0 0 4px}} .m{{color:#5B6F77}} table{{width:100%;border-collapse:collapse;margin:16px 0}}
td,th{{padding:7px 6px;border-bottom:1px solid #E3EAED;text-align:left;vertical-align:top}} th{{font-size:12px;text-transform:uppercase;color:#5B6F77}}
.r{{text-align:right;white-space:nowrap}} .sum td{{border:0}} .gesamt td{{font-weight:700;font-size:17px}}
dl{{display:grid;grid-template-columns:max-content 1fr;gap:4px 16px;margin:16px 0}} dt{{color:#5B6F77}} dd{{margin:0}}
</style></head><body><main>
<h1>{h(d.get('art') or 'Rechnung')} {h(d.get('nr'))}</h1><div class=m>E-Rechnung (XML) – lesbare Ansicht</div>
<dl><dt>Von</dt><dd>{h(d.get('lieferant'))}{(' · USt-IdNr. ' + h(d['ustid'])) if d.get('ustid') else ''}</dd>
<dt>An</dt><dd>{h(d.get('kaeufer')) or '–'}</dd><dt>Datum</dt><dd>{h(datum_de(d['datum'])) if d.get('datum') else '–'}</dd>
{f"<dt>Fällig</dt><dd>{h(datum_de(d['faellig']))}</dd>" if d.get('faellig') else ''}
{f"<dt>IBAN</dt><dd>{h(d['iban'])}</dd>" if d.get('iban') else ''}</dl>
<table><tr><th>Position</th><th class=r>Menge</th><th class=r>Betrag</th></tr>{zeilen or '<tr><td colspan=3 class=m>keine Positionen</td></tr>'}
<tr class=sum><td></td><td class=r>Netto</td><td class=r>{e(d.get('netto'))}</td></tr>
<tr class=sum><td></td><td class=r>Umsatzsteuer</td><td class=r>{e(d.get('steuer'))}</td></tr>
<tr class="sum gesamt"><td></td><td class=r>Zu zahlen</td><td class=r>{e(d.get('betrag'))}</td></tr></table>
<p class=m style="font-size:13px">Maßgeblich ist die XML-Datei; sie wird unverändert aufbewahrt.</p></main></body></html>"""


# --------------------------------------------------------------------------
# Bambu Studio: gesliceter Druck (.3mf) → Gewicht, Druckzeit, Filament
# --------------------------------------------------------------------------
FARBNAMEN = [("Schwarz", (0, 0, 0)), ("Weiß", (255, 255, 255)), ("Grau", (128, 128, 128)), ("Silber", (192, 192, 192)),
             ("Rot", (200, 30, 40)), ("Orange", (240, 130, 30)), ("Gelb", (245, 210, 40)), ("Grün", (40, 160, 70)),
             ("Blau", (30, 80, 200)), ("Hellblau", (110, 180, 230)), ("Türkis", (40, 180, 170)), ("Lila", (130, 60, 170)),
             ("Pink", (240, 120, 170)), ("Braun", (120, 75, 40)), ("Beige", (225, 205, 165)), ("Gold", (210, 170, 60))]


def farbname(hexfarbe) -> str:
    """#RRGGBB(AA) → nächster deutscher Farbname (z. B. #0A0A0A → Schwarz)."""
    t = (hexfarbe or "").lstrip("#")
    if len(t) < 6 or not re.fullmatch(r"[0-9A-Fa-f]{6,8}", t):
        return ""
    r, g, b = (int(t[i:i + 2], 16) for i in (0, 2, 4))
    return min(FARBNAMEN, key=lambda f: (f[1][0] - r) ** 2 * 0.3 + (f[1][1] - g) ** 2 * 0.59 + (f[1][2] - b) ** 2 * 0.11)[0]


def material_vorschlag(materialien, typ, hexfarbe):
    """Passendes Material aus der Liste: gleicher Typ und – wenn möglich – gleiche Farbe. Sonst None."""
    typ = (typ or "").strip().lower()
    if not typ:
        return None
    gleich = [m for m in materialien if (m["typ"] or "").strip().lower() == typ]
    if not gleich:
        gleich = [m for m in materialien if typ in (m["bezeichnung"] or "").lower()]
    name = farbname(hexfarbe).lower()
    farbig = [m for m in gleich if name and name in ((m["farbe"] or "") + " " + (m["bezeichnung"] or "")).lower()]
    if farbig:
        return farbig[0]["id"]
    # keine passende Farbe: nur ein Material ohne Farbangabe nehmen – sonst lieber fragen als falsch raten
    ohne_farbe = [m for m in gleich if not (m["farbe"] or "").strip()]
    return ohne_farbe[0]["id"] if len(ohne_farbe) == 1 else None


def gcode_lesen(daten: bytes, dateiname="") -> dict:
    """Druckzeit, Gewicht und Filamente aus einer G-Code-Datei (PrusaSlicer, OrcaSlicer, SuperSlicer, Cura, Bambu Studio)."""
    if daten[:4] == b"GCDE":
        raise ValueError("Binärer G-Code (.bgcode) lässt sich nicht lesen. In PrusaSlicer unter Druckereinstellungen → Allgemein "
                         "„Binärer G-Code“ ausschalten oder die Werte von Hand eintragen.")
    text = (daten[:300_000] + b"\n" + daten[-500_000:]).decode("utf-8", "replace")
    g = _gcode_text_auswerten(text)
    if g.get("sek", 0) <= 0 and g.get("gramm", 0) <= 0:
        raise ValueError("In dieser G-Code-Datei stehen keine Druckzeit und kein Gewicht (Kommentare fehlen).")
    name = re.sub(r"\.(gcode|gco|g)$", "", dateiname or "", flags=re.I)
    return dict(name=name, platten=[dict(nr=1, minuten=round(g.get("sek", 0) / 60), gramm=round(g.get("gramm", 0), 2), teile=1,
                                          filamente=sorted(g.get("filamente", []), key=lambda f: -f["gramm"]), objekte=[])])


def bambu_3mf_lesen(daten: bytes, dateiname="") -> dict:
    """Liest aus einer gesliceten 3MF-Datei (Bambu Studio / OrcaSlicer, .gcode.3mf) je Druckplatte Druckzeit, Gewicht und
    Filamente. Eine normale G-Code-Datei (.gcode) geht auch – dann über gcode_lesen()."""
    import io
    import zipfile
    import xml.etree.ElementTree as ET
    try:
        z = zipfile.ZipFile(io.BytesIO(daten))
    except zipfile.BadZipFile:
        if re.search(r"\.(gcode|gco|g|bgcode)$", dateiname or "", re.I) or daten[:4] == b"GCDE" or daten.lstrip()[:1] in (b";", b"G", b"M"):
            return gcode_lesen(daten, dateiname)
        raise ValueError("Das ist weder eine geslicte 3MF-Datei (Bambu Studio / OrcaSlicer) noch eine G-Code-Datei.")
    namen = {i.filename.replace("\\", "/").lower(): i for i in z.infolist()}
    info = namen.get("metadata/slice_info.config")
    platten = []
    if info is not None and info.file_size <= 5_000_000:
        try:
            wurzel = ET.fromstring(z.read(info))
        except ET.ParseError:
            wurzel = ET.fromstring("<config/>")
    else:
        wurzel = ET.fromstring("<config/>")
    for pl in wurzel.iter("plate"):
        meta = {m.get("key"): m.get("value") for m in pl.findall("metadata")}
        try:
            sek = float(meta.get("prediction") or 0)
        except ValueError:
            sek = 0
        filamente = []
        for f in pl.findall("filament"):
            try:
                g = float(f.get("used_g") or 0)
            except ValueError:
                g = 0
            if g > 0:
                filamente.append(dict(typ=f.get("type") or "", farbe=(f.get("color") or "")[:7], gramm=round(g, 2),
                                      farbname=farbname(f.get("color"))))
        try:
            gramm = float(meta.get("weight") or 0)
        except ValueError:
            gramm = 0
        gramm = gramm or sum(f["gramm"] for f in filamente)
        if sek <= 0 or gramm <= 0:
            # Ältere/neuere Bambu-Studio-Versionen: Zahlen fehlen hier, stehen aber im G-Code der Platte
            g = _gcode_kopf(z, namen, int(meta.get("index") or len(platten) + 1))
            sek = sek or g.get("sek", 0)
            gramm = gramm or g.get("gramm", 0)
            if not filamente:
                filamente = g.get("filamente", [])
        if sek <= 0 and gramm <= 0:
            continue
        objekte = [re.sub(r"\.(stl|step|stp|obj|3mf)$", "", o.get("name") or "", flags=re.I) for o in pl.findall("object")
                   if o.get("skipped") != "true"]
        platten.append(dict(nr=int(meta.get("index") or len(platten) + 1), minuten=round(sek / 60), gramm=round(gramm, 2),
                            teile=max(1, len([o for o in objekte if o])),
                            filamente=sorted(filamente, key=lambda f: -f["gramm"]),
                            objekte=[o for o in dict.fromkeys(objekte) if o]))
    if not platten:
        # Keine <plate>-Einträge: direkt die G-Code-Dateien der Platten lesen
        for n in sorted(namen):
            m = re.fullmatch(r"metadata/plate_(\d+)\.gcode", n)
            if not m:
                continue
            g = _gcode_kopf(z, namen, int(m.group(1)))
            if g.get("sek", 0) > 0 or g.get("gramm", 0) > 0:
                platten.append(dict(nr=int(m.group(1)), minuten=round(g.get("sek", 0) / 60), gramm=round(g.get("gramm", 0), 2), teile=1,
                                    filamente=sorted(g.get("filamente", []), key=lambda f: -f["gramm"]), objekte=[]))
    if not platten:
        hat_gcode = any(re.fullmatch(r"metadata/plate_\d+\.gcode", n) for n in namen)
        raise ValueError("In der Datei stehen keine Druckzeit und kein Gewicht. "
                         + ("Der G-Code enthält keine Angaben dazu. " if hat_gcode else "Sie wurde ohne Slice-Ergebnis gespeichert. ")
                         + "So klappt es: in Bambu Studio die Platte slicen, dann unter „Datei → Exportieren“ die geslicte Platte "
                           "exportieren und die Datei mit der Endung .gcode.3mf wählen.")
    name = re.sub(r"(\.gcode)?\.3mf$", "", dateiname or "", flags=re.I)
    return dict(name=name, platten=platten)


def _sekunden_aus_text(t: str) -> float:
    """„1d 2h 5m 30s“ / „2h 5m“ / „45m 10s“ → Sekunden."""
    werte = dict(d=86400, h=3600, m=60, s=1)
    return float(sum(int(z) * werte[e] for z, e in re.findall(r"(\d+)\s*([dhms])\b", t or "")))


def _gcode_kopf(z, namen, nr) -> dict:
    """Druckzeit, Gewicht und Filamente aus den Kommentaren des Bambu-G-Codes einer Platte (Kopf- und Konfigurationsblock)."""
    info = namen.get(f"metadata/plate_{nr}.gcode")
    if info is None or info.file_size > 400_000_000:
        return {}
    kopf, ende = b"", b""
    with z.open(info) as f:
        kopf = f.read(200_000)
        rest = info.file_size - len(kopf)
        if rest > 0:
            # Konfiguration steht am Ende: nur die letzten 400 KB behalten
            while True:
                block = f.read(4_000_000)
                if not block:
                    break
                ende = (ende + block)[-400_000:]
    text = (kopf + b"\n" + ende).decode("utf-8", "replace")
    return _gcode_text_auswerten(text)


def _gcode_text_auswerten(text) -> dict:
    """Kommentare im G-Code auswerten (Bambu Studio, OrcaSlicer, PrusaSlicer, SuperSlicer, Cura)."""
    def wert(muster):
        m = re.search(muster, text, re.I | re.M)
        return m.group(1).strip() if m else ""
    d = {}
    zeit = wert(r"total estimated time:\s*([^;\n]+)") or wert(r"estimated printing time[^=:]*[=:]\s*([^;\n]+)") \
        or wert(r"model printing time:\s*([^;\n]+)")
    d["sek"] = _sekunden_aus_text(zeit)
    if not d["sek"] and wert(r"^;TIME:(\d+)"):              # Cura
        d["sek"] = float(wert(r"^;TIME:(\d+)"))
    gramm_liste = []
    for muster in (r"^;\s*filament used \[g\]\s*=\s*(.+)$", r"^;\s*total filament weight \[g\]\s*:\s*(.+)$"):
        v = wert(muster)
        if v:
            try:
                gramm_liste = [float(x) for x in re.split(r"[,;]\s*", v) if x.strip()]
                break
            except ValueError:
                pass
    typen = [t for t in re.split(r";", wert(r"^;\s*filament_type\s*=\s*(.+)$")) if t] if gramm_liste else []
    farben = [t for t in re.split(r";", wert(r"^;\s*filament_colou?r\s*=\s*(.+)$")) if t] if gramm_liste else []
    if not gramm_liste and wert(r"^;Filament used:\s*([\d.]+)m"):   # Cura nennt nur Meter: Näherung für 1,75 mm PLA
        gramm_liste = [float(wert(r"^;Filament used:\s*([\d.]+)m")) * 2.98]
    d["gramm"] = round(sum(gramm_liste), 2)
    if len(gramm_liste) > 1 or typen:
        d["filamente"] = [dict(typ=(typen[i] if i < len(typen) else "").strip(), farbe=(farben[i] if i < len(farben) else "")[:7],
                               gramm=round(g, 2), farbname=farbname(farben[i] if i < len(farben) else ""))
                          for i, g in enumerate(gramm_liste) if g > 0]
    return d


def iban_gueltig(iban) -> bool:
    """Prüfziffer nach ISO 13616 (mod 97)."""
    i = re.sub(r"\s+", "", iban or "").upper()
    if not re.fullmatch(r"[A-Z]{2}\d{2}[A-Z0-9]{11,30}", i):
        return False
    zahl = "".join(str(int(c, 36)) for c in i[4:] + i[:4])
    return int(zahl) % 97 == 1


def girocode_text(empfaenger, iban, betrag, zweck, bic=""):
    """Inhalt eines GiroCodes (EPC-QR-Code, EPC069-12 Version 002) – oder None, wenn etwas fehlt oder ungültig ist."""
    iban = re.sub(r"\s+", "", iban or "").upper()
    bic = re.sub(r"\s+", "", bic or "").upper()
    name = re.sub(r"\s+", " ", (empfaenger or "").strip())[:70]
    zweck = re.sub(r"\s+", " ", (zweck or "").strip())[:140]
    try:
        betrag = round(float(betrag), 2)
    except (TypeError, ValueError):
        return None
    if not name or not iban_gueltig(iban) or not 0.01 <= betrag <= 999999999.99:
        return None
    if bic and not re.fullmatch(r"[A-Z]{6}[A-Z0-9]{2}([A-Z0-9]{3})?", bic):
        bic = ""   # BIC ist seit Version 002 im EWR freiwillig – eine falsche lieber weglassen
    zeilen = ["BCD", "002", "1", "SCT", bic, name, iban, f"EUR{betrag:.2f}", "", "", zweck]
    return "\n".join(zeilen)


FIRMEN_ZUSATZ = re.compile(r"(\bGmbH\b|\bmbH\b|\bUG\b|\bAG\b|\bKG\b|\bOHG\b|\bGbR\b|\be\.\s?K\.?|\be\.\s?V\.?|\bLtd\b|"
                           r"\bInc\b|\bSE\b|\bKGaA\b|\bCo\.|\bWerkstatt|\bVerein\b|\bSchule\b|\bGemeinde\b|\bStadt\b|\bPraxis\b)", re.I)


def strasse_teilen(strasse):
    """„Industriestraße 7“ → („Industriestraße“, „7“); „Am Markt 3-5a“ → („Am Markt“, „3-5a“).
    Ohne erkennbare Hausnummer: (ganze Angabe, "")."""
    t = re.sub(r"\s+", " ", (strasse or "").strip())
    m = re.fullmatch(r"(.*?\D)[\s,]*(\d+\s?[a-zA-Z]?(?:\s?[-/]\s?\d*\s?[a-zA-Z]?)?)", t)
    if not m or not m.group(1).strip(" ,"):
        return t, ""
    return m.group(1).strip(" ,"), m.group(2).replace(" ", "")


def name_teilen(name):
    """„Anna Maria Meier“ → („Anna Maria“, „Meier“)."""
    teile = (name or "").strip().split()
    if len(teile) < 2:
        return "", (name or "").strip()
    return " ".join(teile[:-1]), teile[-1]


def dhl_empfaenger(k) -> dict:
    """Kundenadresse so aufbereitet, wie DHL sie abfragt (Straße und Hausnummer getrennt)."""
    k = dict(k)
    name, ap = (k.get("name") or "").strip(), (k.get("ansprechpartner") or "").strip()
    firma = bool(ap) or bool(FIRMEN_ZUSATZ.search(name))
    person = ap if ap else ("" if firma else name)
    vorname, nachname = name_teilen(person)
    strasse, hausnr = strasse_teilen(k.get("strasse"))
    return dict(name=name, zusatz=ap if ap and ap != name else "", firma=name if firma else "",
                vorname=vorname, nachname=nachname, strasse=strasse, hausnr=hausnr,
                plz=(k.get("plz") or "").strip(), ort=(k.get("ort") or "").strip(), land="Deutschland",
                email=(k.get("email") or "").strip(), kdnr=k.get("kdnr") or "")


# --------------------------------------------------------------------------
# Versand (DHL, Hermes, DPD) – Frankieren immer beim Paketdienst, hier nur Daten, Sendungsnummer und Etikett
# --------------------------------------------------------------------------
VERSANDDIENSTE = {
    "DHL": {"frankieren": "https://www.dhl.de/de/privatkunden/pakete-versenden/online-frankieren.html",
            "frankieren_text": "DHL Online-Frankierung",
            "verfolgen": "https://www.dhl.de/de/privatkunden/pakete-empfangen/verfolgen.html?piececode={nr}",
            "aufkleben": "DHL-Paketmarke / Internetmarke"},
    # 3.24: Briefversand für Kleinteile (Groß-/Maxibrief, Warensendung; Einschreiben mit Sendungsnummer)
    "Deutsche Post": {"frankieren": "https://internetmarke.deutschepost.de/", "frankieren_text": "Internetmarke (Deutsche Post)",
                      "verfolgen": "https://www.dhl.de/de/privatkunden/pakete-empfangen/verfolgen.html?piececode={nr}",
                      "aufkleben": "Internetmarke / Briefmarke", "brief": True},
    "Hermes": {"frankieren": "https://www.myhermes.de/", "frankieren_text": "Hermes Paketschein (myhermes.de)",
               "verfolgen": "https://www.myhermes.de/empfangen/sendungsverfolgung/sendungsinformation#{nr}",
               "aufkleben": "Hermes-Paketschein"},
    "DPD": {"frankieren": "https://www.dpd.com/de/de/", "frankieren_text": "DPD Paketschein (dpd.com)",
            "verfolgen": "https://tracking.dpd.de/status/de_DE/parcel/{nr}",
            "aufkleben": "DPD-Paketschein"},
}
# Welcher Teil der Seite des Paketdienstes ist das Etikett? (Hermes druckt z. B. oben das Etikett, unten die Quittung)
ETIKETT_AUSSCHNITTE = {"auto": "Automatisch (oberer Teil der Seite)", "ganz": "Ganze Seite", "oben": "Obere Hälfte",
                       "unten": "Untere Hälfte", "ol": "Oben links (Viertel)", "or": "Oben rechts (Viertel)",
                       "ul": "Unten links (Viertel)", "ur": "Unten rechts (Viertel)"}
ETIKETT_TYPEN = {"application/pdf": ".pdf", "image/png": ".png", "image/jpeg": ".jpg"}
ETIKETT_MAX = 15_000_000


def versand_ordner() -> Path:
    o = daten_ordner() / "Versandetiketten"
    o.mkdir(parents=True, exist_ok=True)
    return o


def sendungsnummer_pruefen(nr) -> str:
    nr = re.sub(r"\s+", "", str(nr or "")).upper()
    if nr and not re.fullmatch(r"[A-Z0-9-]{6,40}", nr):
        raise ValueError("Die Sendungsnummer darf nur Buchstaben und Ziffern enthalten (6 bis 40 Zeichen).")
    return nr


def verfolgen_url(dienst, nr):
    d = VERSANDDIENSTE.get(dienst)
    if not d or not nr:
        return ""
    import urllib.parse
    return d["verfolgen"].format(nr=urllib.parse.quote(nr))


def etikett_typ_pruefen(daten: bytes, typ: str) -> str:
    """Endung für ein hochgeladenes Etikett – nur PDF, PNG, JPG; der Inhalt muss zum Typ passen."""
    endung = ETIKETT_TYPEN.get((typ or "").split(";")[0].strip().lower())
    kennung = {".pdf": b"%PDF", ".png": b"\x89PNG", ".jpg": b"\xff\xd8"}
    if not endung or not daten.startswith(kennung[endung]):
        raise ValueError("Bitte den Paketschein als PDF-Datei (oder als PNG/JPG-Bild) wählen.")
    if len(daten) > ETIKETT_MAX:
        raise ValueError("Die Datei ist größer als 15 MB.")
    return endung


def version_tupel(v):
    """„3.12“ → (3, 12) – zum Vergleichen von Versionsnummern (3.12 ist neuer als 3.9)."""
    return tuple(int(t) for t in re.findall(r"\d+", str(v or "0"))[:4]) or (0,)


UPDATE_MAX = 80_000_000


def update_paket_pruefen(daten: bytes) -> dict:
    """Prüft eine hochgeladene Update-ZIP (das Paket „3D-Druck-Verwaltung-Paket“). Gibt Version, Windows-Version und
    den Ordner im ZIP zurück – oder ValueError mit verständlicher Meldung. Ausgepackt wird hier nichts."""
    import io, zipfile, stat
    if not daten or len(daten) > UPDATE_MAX:
        raise ValueError("Die Datei ist leer oder zu groß.")
    try:
        z = zipfile.ZipFile(io.BytesIO(daten))
        infos = z.infolist()
    except zipfile.BadZipFile:
        raise ValueError("Das ist keine ZIP-Datei. Bitte die heruntergeladene Datei „3D-Druck-Verwaltung-Paket.zip“ wählen.")
    if len(infos) > 2000 or sum(i.file_size for i in infos) > 400_000_000:
        raise ValueError("Die ZIP-Datei ist ungewöhnlich groß – das ist kein Update-Paket.")
    namen = []
    for i in infos:
        n = i.filename.replace("\\", "/")
        if n.startswith("/") or re.match(r"^[A-Za-z]:", n) or ".." in n.split("/"):
            raise ValueError("Die ZIP-Datei enthält ungültige Pfade.")
        if stat.S_ISLNK(i.external_attr >> 16):
            raise ValueError("Die ZIP-Datei enthält Verknüpfungen – das ist kein Update-Paket.")
        namen.append(n)
    kandidaten = [n[: -len("Raspberry-Pi/installieren.sh")] for n in namen if n.endswith("Raspberry-Pi/installieren.sh")]
    praefix = next((k for k in kandidaten if k.count("/") <= 1 and k + "Raspberry-Pi/druckserver/server.py" in namen), None)
    if praefix is None:
        raise ValueError("Das ist kein Update-Paket der 3D-Druck-Verwaltung (Ordner „Raspberry-Pi“ fehlt).")
    server_text = z.read(praefix + "Raspberry-Pi/druckserver/server.py").decode("utf-8", "replace")
    m = re.search(r'^VERSION = "([\d.]+)"', server_text, re.M)
    if not m:
        raise ValueError("Im Paket ist keine Versionsnummer zu finden.")
    win = ""
    ps = praefix + "Windows-Setup/setup/installieren.ps1"
    if ps in namen:
        m2 = re.search(r"\$Version\s*=\s*'([\d.]+)'", z.read(ps).decode("utf-8-sig", "replace"))
        win = m2.group(1) if m2 else ""
    return dict(version=m.group(1), windows_version=win, praefix=praefix,
                hat_windows=(praefix + "Windows-Setup/setup/programm/druckverwaltung.pyw") in namen)


def druckzeit_text(minuten) -> str:
    """75 → „1:15“ (so wie im Positionsfeld „Druckzeit“)."""
    m = int(round(minuten or 0))
    return f"{m // 60}:{m % 60:02d}"


def ansprechpartner_von(beleg):
    """Ansprechpartner eines Belegs (Rechnung/Angebot) als dict(name, telefon, email) – oder None (älterer Beleg / abgeschaltet)."""
    try:
        roh = beleg["ansprechpartner"]
    except (KeyError, IndexError):
        return None
    try:
        d = json.loads(roh) if roh else None
    except ValueError:
        return None
    return d if isinstance(d, dict) and (d.get("name") or "").strip() else None


def ansprechpartner_zeile(d):
    """„Lisa Muster · Tel. 0151 … · lisa@…“"""
    if not d:
        return ""
    return " · ".join(v for v in [d.get("name"), d.get("telefon") and "Tel. " + d["telefon"], d.get("email")] if v)


def lizenz_text(t):
    """Modell / Lizenz einer Position: nur intern (z. B. „Vase XY – MakerWorld, kommerzielle Lizenz“). Leer = None."""
    t = " ".join(str(t or "").split())
    return t[:300] or None


# Ausgaben-Kategorien, angelehnt an die Anlage EÜR
KATEGORIEN = [
    "Material / Filament",
    "Ersatzteile / Verschleiß",
    "Werkzeug / Zubehör",
    "Anschaffung bis 800 € netto (GWG)",
    "Anschaffung über 800 € netto (Abschreibung)",
    "Software / Lizenzen",
    "Porto / Versand / Verpackung",
    "Telefon / Internet",
    "Strom",
    "Werbung / Website",
    "Fahrtkosten",
    "Gebühren / Versicherung / Beiträge",
    "Büromaterial",
    "Rechts- und Steuerberatung",
    "Sonstiges",
]
ABSCHREIBUNG = "Anschaffung über 800 € netto (Abschreibung)"

# 3.25: Zuordnung der Kategorien zur Anlage EÜR. Maßgeblich ist die Kennzahl (Kz) – die Zeilennummer
# gilt für das Formular 2025 und kann sich in späteren Jahren verschieben.
_UEBRIGE = ("183", "Übrige unbeschränkt abziehbare Betriebsausgaben", 60)
EUER_KZ = {
    "Material / Filament": ("100", "Waren, Rohstoffe und Hilfsstoffe einschl. Nebenkosten", 27),
    "Ersatzteile / Verschleiß": ("225", "Erhaltungsaufwendungen (Wartung, Reparatur; ohne Gebäude und Kfz)", 48),
    "Werkzeug / Zubehör": ("229", "Arbeitsmittel", 51),
    "Anschaffung bis 800 € netto (GWG)": ("132", "Aufwendungen für geringwertige Wirtschaftsgüter (§ 6 Abs. 2 EStG)", 36),
    ABSCHREIBUNG: ("130", "AfA auf bewegliche Wirtschaftsgüter", 33),
    "Software / Lizenzen": ("228", "Laufende EDV-Kosten", 50),
    "Porto / Versand / Verpackung": ("227", "Aufwendungen für Verpackung und Transport", 53),
    "Telefon / Internet": ("280", "Aufwendungen für Telekommunikation", 43),
    "Strom": _UEBRIGE,
    "Werbung / Website": ("224", "Werbekosten", 54),
    "Fahrtkosten": ("147", "Fahrtkosten für nicht zum Betriebsvermögen gehörende Fahrzeuge (Nutzungseinlage)", 71),
    "Gebühren / Versicherung / Beiträge": ("223", "Beiträge, Gebühren, Abgaben und Versicherungen", 49),
    "Rechts- und Steuerberatung": ("194", "Rechts- und Steuerberatung, Buchführung", 46),
    "Büromaterial": _UEBRIGE,
    "Sonstiges": _UEBRIGE,
}
NUTZUNGSDAUER_STANDARD = 3

# 3.38: Arbeitszeit je Auftrag
TAETIGKEITEN = ["Beratung / Absprache", "Konstruktion / Datei vorbereiten", "Slicen / Druck einrichten", "Nacharbeit",
                "Verpacken / Versand", "Sonstiges"]

# 3.38: Kleinunternehmer-Grenzen (§ 19 UStG ab 2025): Vorjahr höchstens 25.000 €, laufendes Jahr höchstens 100.000 €
KU_GRENZE_VORJAHR = 25000.0
KU_GRENZE_LAUFEND = 100000.0

# 3.38: Kontenvorschlag für den DATEV-Export (SKR03, SKR04) – mit der Steuerberatung abstimmen
DATEV_KONTEN = {
    "Material / Filament": ("3000", "5000"), "Ersatzteile / Verschleiß": ("4805", "6470"),
    "Werkzeug / Zubehör": ("4985", "6845"), "Anschaffung bis 800 € netto (GWG)": ("4855", "6260"),
    "Anschaffung über 800 € netto (Abschreibung)": ("0490", "0690"), "Software / Lizenzen": ("4964", "6837"),
    "Porto / Versand / Verpackung": ("4910", "6800"), "Telefon / Internet": ("4920", "6805"), "Strom": ("4240", "6325"),
    "Werbung / Website": ("4600", "6600"), "Fahrtkosten": ("4673", "6673"),
    "Gebühren / Versicherung / Beiträge": ("4360", "6400"), "Büromaterial": ("4930", "6815"),
    "Rechts- und Steuerberatung": ("4950", "6825"), "Sonstiges": ("4900", "6300"),
}
DATEV_SONST = {"bank": ("1200", "1800"), "kasse": ("1000", "1600"), "einlage": ("1890", "2180"),
               "erloese_ku": ("8195", "4185"), "erloese_19": ("8400", "4400"), "erloese_7": ("8300", "4300")}

# 3.29: Hinweise zum Material auf Rechnung und Angebot (je Material änderbar; Vorschlag nach Typ/Bezeichnung)
MATERIAL_HINWEISE = [
    (r"PETG", "PETG: wärmebeständig bis ca. 70 °C, nicht spülmaschinenfest."),
    (r"PLA", "PLA: nicht für Temperaturen über ca. 50 °C (z. B. Auto im Sommer, Spülmaschine) und dauerhafte Sonne geeignet."),
    (r"ASA", "ASA: UV- und witterungsbeständig, wärmebeständig bis ca. 90 °C."),
    (r"ABS", "ABS: wärmebeständig bis ca. 85 °C, nicht UV-beständig – im Freien nur bedingt geeignet."),
    (r"TPU|TPE", "TPU: flexibel und gummiartig, nicht für tragende Teile."),
    (r"PA|PA6|PA12|NYLON|PAHT", "PA (Nylon): zäh und belastbar, nimmt Feuchtigkeit aus der Luft auf."),
    (r"PC", "PC: wärmebeständig bis ca. 110 °C."),
]


def material_hinweis_vorschlag(typ="", bezeichnung=""):
    text = f" {typ or ''} {bezeichnung or ''} ".upper()
    for muster, hinweis in MATERIAL_HINWEISE:
        if re.search(r"(?<![A-Z0-9])(" + muster + r")(?![A-Z])", text):
            return hinweis
    return ""


# 3.28: Fahrtenbuch für Geschäftsfahrten mit dem privaten Auto
FAHRT_ZWECKE = ["Kundentermin", "Lieferung an Kunden", "Paketabgabe", "Einkauf", "Sonstiges geschäftlich"]
KM_SATZ_STANDARD = 0.30              # € je gefahrenem km (Pauschale für den privaten Pkw)
FAHRT_STANDARD_ZIELE = [("Paketabgabe (Postfiliale / Paketshop)", "", 0, "Paketabgabe")]

# 3.26: Widerrufshinweis je Angebot (für Verbraucher, die per E-Mail/Telefon/online bestellen)
WIDERRUF_ARTEN = {
    "sonder": "Sonderanfertigung (personalisiert / nach Vorgaben / eigene Konstruktion) – kein Widerruf",
    "konstruktion": "Nur Konstruktion/Entwurf (Kunde bekommt die Datei) – Widerruf, erlischt mit Zustimmung",
    "standard": "Fertige Artikel ohne Anpassung – gesetzliches Widerrufsrecht",
    "keiner": "Kein Hinweis (Firmenkunde oder persönlich vor Ort beauftragt)",
}
WIDERRUF_STANDARD = "sonder"

# 3.27: Auftragstafel, Wartung, Lager, Dateien je Auftrag
AUFTRAG_STUFEN = ["Angefragt", "Angenommen", "Im Druck", "Fertig", "Versendet"]   # 3.42: + Angefragt
WARTESCHLANGE_STUFEN = ("Im Druck", "Angenommen")
AUFTRAG_VERSENDET_TAGE = 14          # so lange bleibt eine versendete Karte auf der Tafel
# Richtwerte für Bambu Lab P1S / X1 / A1 – in der Wartungsliste änderbar (Stunden = reine Druckzeit)
WARTUNG_STANDARD = [
    ("Druckplatte reinigen (Spülmittel, warmes Wasser)", 50, None, "Fett von Fingern verschlechtert die Haftung."),
    ("Kohlestangen bzw. Linearführungen säubern", 200, None, "Mit trockenem Tuch abwischen, kein Fett auf Kohlestangen."),
    ("Z-Spindeln reinigen und schmieren", 300, 180, "Altes Fett abwischen, dünn neu schmieren."),
    ("Riemenspannung prüfen", 300, None, "Leichtes, gleichmäßiges Schwingen – nicht schlaff."),
    ("Düse und Hotend prüfen (Verstopfung, Verschleiß)", 500, None, "Bei Abrasiv-Filament (CF, GF) öfter."),
    ("AMS: Zuführwege und Rollen reinigen", 300, None, "Filamentabrieb entfernen."),
    ("Lüfter und Kühlkörper entstauben", 500, 180, None),
    ("Aktivkohlefilter tauschen (geschlossene Drucker)", None, 90, None),
]



BILD_MAX_BYTES = 2_000_000
BILD_MAX_KANTE = 2560


def bild_verkleinern(daten: bytes, name: str):
    """3.46: Große Fotos (JPEG/PNG/WebP über 2 MB) auf max. 2560 px lange Kante als JPEG verkleinern.
    Ohne Pillow oder bei Fehlern bleibt die Datei unverändert."""
    endung = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    if len(daten) <= BILD_MAX_BYTES or endung not in ("jpg", "jpeg", "png", "webp"):
        return daten, name
    try:
        import io
        from PIL import Image, ImageOps
        with Image.open(io.BytesIO(daten)) as bild:
            bild = ImageOps.exif_transpose(bild)
            if bild.mode in ("RGBA", "LA", "P"):
                bild = bild.convert("RGBA")
                grund = Image.new("RGB", bild.size, (255, 255, 255))
                grund.paste(bild, mask=bild.split()[-1])
                bild = grund
            elif bild.mode != "RGB":
                bild = bild.convert("RGB")
            bild.thumbnail((BILD_MAX_KANTE, BILD_MAX_KANTE), Image.LANCZOS)
            neu = daten
            for q in (85, 75, 60):
                puffer = io.BytesIO()
                bild.save(puffer, "JPEG", quality=q, optimize=True)
                neu = puffer.getvalue()
                if len(neu) <= BILD_MAX_BYTES:
                    break
        if len(neu) >= len(daten):
            return daten, name
        stamm = name.rsplit(".", 1)[0]
        return neu, f"{stamm}.jpg"
    except Exception:
        return daten, name


def dateiname_sicher(name):
    name = (name or "").replace("\\", "/").rsplit("/", 1)[-1]
    stamm, punkt, endung = name.rpartition(".")
    if not punkt:
        stamm, endung = endung, ""
    stamm = re.sub(r"[^A-Za-z0-9ÄÖÜäöüß_.-]+", "_", stamm).strip("._")[:60] or "Datei"
    endung = re.sub(r"[^A-Za-z0-9]", "", endung)[:8].lower()
    return f"{stamm}.{endung}" if endung else stamm


def afa_jahr(ak, kaufdatum, nd, jahr):
    """Lineare AfA, im Anschaffungsjahr monatsgenau (§ 7 Abs. 1 EStG).
    Ergebnis: (AfA bis Vorjahr, AfA im Jahr, Restbuchwert 31.12.)"""
    j0, m0 = int(kaufdatum[:4]), int(kaufdatum[5:7])
    nd = max(1, int(nd or NUTZUNGSDAUER_STANDARD))
    monate_gesamt = nd * 12
    def bis_ende(j):   # Monate von der Anschaffung bis 31.12. des Jahres j
        return 0 if j < j0 else min(monate_gesamt, (13 - m0) + 12 * (j - j0))
    vor = runde(ak) if bis_ende(jahr - 1) >= monate_gesamt else runde(ak * bis_ende(jahr - 1) / monate_gesamt)
    bis = runde(ak) if bis_ende(jahr) >= monate_gesamt else runde(ak * bis_ende(jahr) / monate_gesamt)
    return vor, runde(bis - vor), runde(ak - bis)


# --------------------------------------------------------------------------
# 3.25: Kontoauszug einlesen (CSV der gängigen Banken, CAMT.053 als XML oder ZIP)
# --------------------------------------------------------------------------
_BANK_SPALTEN = {
    "datum": ["buchungstag", "buchungsdatum", "buchung", "datum", "valutadatum", "valuta", "wertstellung", "booking date", "date"],
    "betrag": ["betrag (€)", "betrag (eur)", "betrag in eur", "umsatz in eur", "betrag", "umsatz", "amount", "betrag (euro)"],
    "name": ["beguenstigter/zahlungspflichtiger", "begünstigter/zahlungspflichtiger", "name zahlungsbeteiligter",
             "auftraggeber/empfänger", "auftraggeber / begünstigter", "empfänger/auftraggeber", "zahlungsbeteiligter",
             "empfänger", "auftraggeber", "name", "payee", "partner name"],
    "name_ein": ["zahlungspflichtige*r", "zahlungspflichtiger", "zahlungspflichtige"],
    "name_aus": ["zahlungsempfänger*in", "zahlungsempfänger"],
    "iban": ["kontonummer/iban", "iban zahlungsbeteiligter", "iban", "kontonummer", "partner iban"],
    "zweck": ["verwendungszweck", "vorgang/verwendungszweck", "buchungstext", "beschreibung", "text", "purpose", "payment reference"],
    "soll": ["soll", "soll (eur)", "ausgang", "belastung"],
    "haben": ["haben", "haben (eur)", "eingang", "gutschrift"],
}


def _bank_spalten(kopf):
    k = [str(c or "").strip().lower().replace("\ufeff", "") for c in kopf]
    frei = [i for i, c in enumerate(k) if c and len(c) <= 45 and not re.search(r"\d", c)
            and "auftragskonto" not in c and "eigene" not in c and c not in ("kontoname", "kontobezeichnung")]
    belegt, m = set(), {}
    for feld, namen in _BANK_SPALTEN.items():
        for n in namen:
            i = next((i for i in frei if k[i] == n and i not in belegt), None)
            if i is not None:
                m[feld] = i
                belegt.add(i)
                break
    for feld, namen in _BANK_SPALTEN.items():
        if feld in m or feld in ("soll", "haben", "name_ein", "name_aus"):
            continue
        for n in namen:
            i = next((i for i in frei if n in k[i] and i not in belegt), None)
            if i is not None:
                m[feld] = i
                belegt.add(i)
                break
    return m


def _bank_csv(text):
    import csv
    import io
    zeilen = [z for z in text.splitlines() if z.strip()]
    probe = "\n".join(zeilen[:40])
    trenner = max([";", ",", "\t"], key=lambda t: probe.count(t))
    reihen = list(csv.reader(io.StringIO("\n".join(zeilen)), delimiter=trenner))
    for start, kopf in enumerate(reihen[:40]):
        m = _bank_spalten(kopf)
        if "datum" in m and ("betrag" in m or ("soll" in m and "haben" in m)):
            break
    else:
        raise ValueError("In der Datei wurden keine Spalten für Datum und Betrag gefunden. Bitte den Kontoauszug als "
                         "CSV (oder CAMT) aus dem Online-Banking exportieren.")
    hol = lambda r, f: (r[m[f]].strip() if f in m and m[f] < len(r) else "")
    umsaetze = []
    for r in reihen[start + 1:]:
        if any("vorgemerkt" in c.lower() for c in r):
            continue
        try:
            datum = datum_iso(hol(r, "datum"))
            if "betrag" in m:
                betrag = zahl(hol(r, "betrag"), None)
            else:
                betrag = zahl(hol(r, "haben"), 0) - abs(zahl(hol(r, "soll"), 0))
        except ValueError:
            continue
        if not datum or betrag in (None, 0):
            continue
        name = (hol(r, "name") or (hol(r, "name_ein") if betrag > 0 else hol(r, "name_aus"))
                or hol(r, "name_aus") or hol(r, "name_ein"))   # z. B. C24: nur „Zahlungsempfänger“ für beide Richtungen
        zweck = hol(r, "zweck")
        bs = next((r[i].strip() for i, c in enumerate(kopf) if c.strip().lower() == "beschreibung" and i < len(r)
                   and i != m.get("zweck")), "")
        if bs and bs.lower() not in zweck.lower():
            zweck = (zweck + " " + bs).strip()
        if "zweck" in m and "buchungstext" not in kopf[m["zweck"]].lower():
            bt = next((r[i] for i, c in enumerate(kopf) if c.strip().lower() == "buchungstext" and i < len(r)), "")
            zweck = (zweck + " " + bt.strip()).strip() if bt and bt.strip().lower() not in zweck.lower() else zweck
        umsaetze.append(dict(datum=datum, betrag=runde(betrag), name=" ".join(name.split())[:120],
                             iban=hol(r, "iban").replace(" ", "")[:40], zweck=" ".join(zweck.split())[:400]))
    return umsaetze


def _bank_camt(daten):
    import xml.etree.ElementTree as ET
    try:
        wurzel = ET.fromstring(daten)
    except ET.ParseError:
        raise ValueError("Die XML-Datei ist kein lesbarer Kontoauszug (CAMT).")
    lokal = lambda e: e.tag.rsplit("}", 1)[-1]
    def finde(e, *pfad):
        for teil in pfad:
            if e is None:
                return None
            e = next((c for c in e if lokal(c) == teil), None)
        return e
    def text(e, *pfad):
        x = finde(e, *pfad)
        return (x.text or "").strip() if x is not None and x.text else ""
    umsaetze = []
    for ntry in (e for e in wurzel.iter() if lokal(e) == "Ntry"):
        if text(ntry, "Sts") in ("PDNG", "INFO") or text(ntry, "Sts", "Cd") in ("PDNG", "INFO"):
            continue
        try:
            betrag = float(text(ntry, "Amt"))
        except ValueError:
            continue
        haben = text(ntry, "CdtDbtInd") == "CRDT"
        betrag = betrag if haben else -betrag
        datum = (text(ntry, "BookgDt", "Dt") or text(ntry, "BookgDt", "DtTm") or text(ntry, "ValDt", "Dt"))[:10]
        tx = finde(ntry, "NtryDtls", "TxDtls")
        partei = "Dbtr" if haben else "Cdtr"
        name = text(tx, "RltdPties", partei, "Nm") or text(tx, "RltdPties", partei, "Pty", "Nm")
        iban = text(tx, "RltdPties", partei + "Acct", "Id", "IBAN")
        zweck = " ".join((e.text or "").strip() for e in (tx.iter() if tx is not None else []) if lokal(e) == "Ustrd")
        zweck = zweck or text(ntry, "AddtlNtryInf")
        if datum and betrag:
            umsaetze.append(dict(datum=datum, betrag=runde(betrag), name=" ".join(name.split())[:120], iban=iban[:40],
                                 zweck=" ".join(zweck.split())[:400]))
    return umsaetze


def kontoauszug_lesen(daten: bytes, dateiname=""):
    """Kontoauszug-Datei → Liste von Umsätzen {datum, betrag (+ Eingang / − Ausgang), name, iban, zweck}."""
    import io
    import zipfile
    if daten[:2] == b"PK":
        alle = []
        with zipfile.ZipFile(io.BytesIO(daten)) as z:
            for n in z.namelist():
                if n.lower().endswith((".xml", ".csv")):
                    alle += kontoauszug_lesen(z.read(n), n)
        return alle
    if daten.lstrip()[:1] == b"<" or dateiname.lower().endswith(".xml"):
        return _bank_camt(daten)
    for kodierung in ("utf-8-sig", "cp1252"):
        try:
            text = daten.decode(kodierung)
            break
        except UnicodeDecodeError:
            continue
    return _bank_csv(text)


def _kompakt(t):
    return re.sub(r"[^0-9A-Z]", "", str(t or "").upper().replace("Ä", "AE").replace("Ö", "OE").replace("Ü", "UE").replace("ß", "SS"))


BANK_KATEGORIE = [
    (("bambu", "filament", "prusa", "sunlu", "elegoo", "polymaker", "extrudr", "esun", "geeetech", "anycubic"), "Material / Filament"),
    (("dhl", "deutsche post", "internetmarke", "hermes", "dpd", "gls", "verpackung", "karton"), "Porto / Versand / Verpackung"),
    (("telekom", "vodafone", "telefonica", "o2 ", "1&1", "congstar"), "Telefon / Internet"),
    (("stadtwerke", "strom", "e.on", "vattenfall", "enbw", "rwe "), "Strom"),
    (("all-inkl", "all inkl", "ionos", "strato", "google ads", "facebook", "meta platforms"), "Werbung / Website"),
    (("adobe", "autodesk", "microsoft", "makerworld", "printables", "cults", "myminifactory"), "Software / Lizenzen"),
    (("versicherung", "ihk", "handwerkskammer", "gewerbeamt", "rundfunk"), "Gebühren / Versicherung / Beiträge"),
    (("steuerberat", "lohnsteuerhilfe"), "Rechts- und Steuerberatung"),
]


def bank_kategorie(name, zweck):
    t = f"{name} {zweck}".lower()
    return next((k for woerter, k in BANK_KATEGORIE if any(w in t for w in woerter)), "Sonstiges")


# --------------------------------------------------------------------------
# Zahlen und Daten (deutsches Format)
# --------------------------------------------------------------------------
def zahl(text, standard=0.0):
    """'1.234,56' / '1234.56' / '12,5' -> float"""
    if text is None:
        return standard
    if isinstance(text, (int, float)):
        return float(text)
    s = str(text).strip().replace("€", "").replace("%", "").replace(" ", "")
    if not s:
        return standard
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"-?[1-9]\d{0,2}(\.\d{3})+", s):   # 1.000 / 12.500 = Tausenderpunkte
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        raise ValueError(f"'{text}' ist keine gültige Zahl")


def stunden(text):
    """Druckzeit lesen: '2,5'  '2:30'  '2h 30m'  '2h30min'  '45m' -> Stunden als float"""
    if text is None or str(text).strip() == "":
        return 0.0
    s = str(text).strip().lower()
    m = re.fullmatch(r"(\d+):(\d{1,2})", s)
    if m:
        return int(m.group(1)) + int(m.group(2)) / 60
    m = re.fullmatch(r"(?:(\d+(?:[.,]\d+)?)\s*(?:h|std\.?))?\s*(?:(\d+)\s*(?:m|min)\.?)?", s)
    if m and (m.group(1) or m.group(2)):
        h = zahl(m.group(1)) if m.group(1) else 0
        mi = int(m.group(2)) if m.group(2) else 0
        return h + mi / 60
    return zahl(s)


def _pz(w):
    """3.42: Prozentzahl kurz: 10 → „10“, 7.5 → „7,5“."""
    return f"{w:g}".replace(".", ",")


def runde(x, stellen=2):
    """Kaufmännisch runden (0,005 -> 0,01), wie in der Web-App."""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(float(x))).quantize(Decimal(1).scaleb(-stellen), rounding=ROUND_HALF_UP))


def euro(betrag):
    betrag = round(betrag or 0, 2) + 0.0   # kein „-0,00 €“
    s = f"{betrag:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s + " €"


def zahl_de(wert, stellen=2):
    if wert is None:
        return ""
    s = f"{wert:,.{stellen}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s


def datum_de(iso):
    if not iso:
        return ""
    return dt.date.fromisoformat(iso).strftime("%d.%m.%Y")


def datum_iso(text):
    """'29.11.2026' / '29.11.26' / '2026-11-29' -> '2026-11-29' (leer -> None)"""
    if text is None or str(text).strip() == "":
        return None
    s = str(text).strip()
    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return dt.datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            pass
    raise ValueError(f"'{text}' ist kein gültiges Datum (TT.MM.JJJJ)")


# --------------------------------------------------------------------------
# Datenbank
# --------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE IF NOT EXISTS einstellungen (schluessel TEXT PRIMARY KEY, wert TEXT);
CREATE TABLE IF NOT EXISTS kunden (
    id INTEGER PRIMARY KEY, kdnr TEXT UNIQUE NOT NULL, name TEXT NOT NULL,
    ansprechpartner TEXT, strasse TEXT, plz TEXT, ort TEXT, email TEXT,
    telefon TEXT, notiz TEXT);
CREATE TABLE IF NOT EXISTS material (
    id INTEGER PRIMARY KEY, matnr TEXT UNIQUE NOT NULL, bezeichnung TEXT NOT NULL,
    typ TEXT, hersteller TEXT, farbe TEXT, spulengewicht REAL DEFAULT 1000,
    spulenpreis REAL DEFAULT 0, spulen_gekauft REAL DEFAULT 0, mindestbestand REAL DEFAULT 0);
CREATE TABLE IF NOT EXISTS rechnungen (
    id INTEGER PRIMARY KEY, nr TEXT UNIQUE NOT NULL, datum TEXT NOT NULL,
    leistungsdatum TEXT, kunde_id INTEGER NOT NULL REFERENCES kunden(id),
    status TEXT NOT NULL DEFAULT 'Entwurf', versendet_am TEXT, bezahlt_am TEXT,
    ku INTEGER NOT NULL, ust_satz REAL NOT NULL, zahlungsziel INTEGER NOT NULL, notiz TEXT);
CREATE TABLE IF NOT EXISTS benutzer (
    id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL COLLATE NOCASE, anzeigename TEXT, rolle TEXT NOT NULL,
    salz TEXT, hash TEXT, version INTEGER NOT NULL DEFAULT 1, aktiv INTEGER NOT NULL DEFAULT 1, erstellt TEXT);
CREATE TABLE IF NOT EXISTS protokoll (
    id INTEGER PRIMARY KEY, zeit TEXT NOT NULL, benutzer TEXT, aktion TEXT NOT NULL, objekt TEXT, details TEXT);
CREATE INDEX IF NOT EXISTS protokoll_zeit ON protokoll(zeit);
CREATE TABLE IF NOT EXISTS ausgaben (
    id INTEGER PRIMARY KEY, datum TEXT NOT NULL, lieferant TEXT NOT NULL, beschreibung TEXT, kategorie TEXT NOT NULL,
    betrag REAL NOT NULL, vorsteuer REAL NOT NULL DEFAULT 0, belegnr TEXT, beleg_datei TEXT,
    erstellt_von TEXT, erstellt TEXT);
CREATE INDEX IF NOT EXISTS ausgaben_datum ON ausgaben(datum);
CREATE TABLE IF NOT EXISTS zahlungen (
    id INTEGER PRIMARY KEY, rechnung_id INTEGER NOT NULL REFERENCES rechnungen(id), datum TEXT NOT NULL,
    betrag REAL NOT NULL, art TEXT NOT NULL, notiz TEXT, erfasst_von TEXT, erfasst TEXT);
CREATE INDEX IF NOT EXISTS zahlungen_datum ON zahlungen(datum);
CREATE TABLE IF NOT EXISTS mahnungen (
    id INTEGER PRIMARY KEY, rechnung_id INTEGER NOT NULL REFERENCES rechnungen(id), stufe INTEGER NOT NULL,
    datum TEXT NOT NULL, frist TEXT NOT NULL, gebuehr REAL NOT NULL DEFAULT 0, offen REAL NOT NULL,
    erstellt_von TEXT, versendet_am TEXT);
CREATE TABLE IF NOT EXISTS angebote (
    id INTEGER PRIMARY KEY, nr TEXT UNIQUE NOT NULL, datum TEXT NOT NULL, gueltig_bis TEXT NOT NULL,
    kunde_id INTEGER NOT NULL REFERENCES kunden(id), status TEXT NOT NULL DEFAULT 'Entwurf', notiz TEXT,
    ku INTEGER NOT NULL, ust_satz REAL NOT NULL, rechnung_id INTEGER, logo INTEGER,
    erstellt_von TEXT, versendet_am TEXT, versendet_von TEXT);
CREATE TABLE IF NOT EXISTS angebot_positionen (
    id INTEGER PRIMARY KEY, angebot_id INTEGER NOT NULL REFERENCES angebote(id) ON DELETE CASCADE,
    pos INTEGER NOT NULL, beschreibung TEXT NOT NULL, material_id INTEGER REFERENCES material(id),
    gramm REAL DEFAULT 0, stunden REAL DEFAULT 0, menge REAL NOT NULL DEFAULT 1,
    preis_manuell REAL, preis REAL NOT NULL, lizenz TEXT);
CREATE TABLE IF NOT EXISTS materialbuchungen (
    id INTEGER PRIMARY KEY, material_id INTEGER NOT NULL REFERENCES material(id), datum TEXT NOT NULL,
    gramm REAL NOT NULL, grund TEXT NOT NULL, notiz TEXT, erfasst_von TEXT, erfasst TEXT);
CREATE TABLE IF NOT EXISTS sendungen (
    rechnung_id INTEGER PRIMARY KEY REFERENCES rechnungen(id) ON DELETE CASCADE, dienst TEXT NOT NULL,
    sendungsnummer TEXT, etikett_datei TEXT, ausschnitt TEXT NOT NULL DEFAULT 'auto', geaendert TEXT, geaendert_von TEXT);
CREATE TABLE IF NOT EXISTS briefe (
    id INTEGER PRIMARY KEY, nr TEXT UNIQUE NOT NULL, datum TEXT NOT NULL,
    kunde_id INTEGER REFERENCES kunden(id) ON DELETE SET NULL, empfaenger TEXT NOT NULL, betreff TEXT NOT NULL,
    text TEXT NOT NULL, vorlage TEXT, logo INTEGER, erstellt_von TEXT, erstellt TEXT, geaendert TEXT, versendet_am TEXT);
CREATE TABLE IF NOT EXISTS versandarten (
    id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL, dienst TEXT NOT NULL, max_gramm REAL NOT NULL DEFAULT 31500,
    masse TEXT, preis REAL NOT NULL DEFAULT 0, aktiv INTEGER NOT NULL DEFAULT 1, sortierung INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS briefvorlagen (
    id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL, betreff TEXT NOT NULL, text TEXT NOT NULL, sortierung INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS auftragsstufen (
    art TEXT NOT NULL, beleg_id INTEGER NOT NULL, stufe TEXT NOT NULL, geaendert TEXT, geaendert_von TEXT,
    PRIMARY KEY (art, beleg_id));
CREATE TABLE IF NOT EXISTS auftragsdateien (
    id INTEGER PRIMARY KEY, art TEXT NOT NULL, beleg_id INTEGER NOT NULL, datei TEXT NOT NULL, name TEXT NOT NULL,
    typ TEXT, groesse INTEGER, notiz TEXT, hochgeladen TEXT, hochgeladen_von TEXT);
CREATE TABLE IF NOT EXISTS anfragen (
    id INTEGER PRIMARY KEY, extern_id TEXT UNIQUE, eingang TEXT NOT NULL, name TEXT NOT NULL, email TEXT, wunsch TEXT,
    menge TEXT, material TEXT, lieferung TEXT, link TEXT, datei TEXT, datei_name TEXT, datei_groesse INTEGER,
    status TEXT NOT NULL DEFAULT 'Neu', angebot_id INTEGER, kunde_id INTEGER, geaendert TEXT, notiz TEXT);
CREATE TABLE IF NOT EXISTS lagerartikel (
    id INTEGER PRIMARY KEY, artnr TEXT UNIQUE NOT NULL, bezeichnung TEXT NOT NULL, preis REAL DEFAULT 0,
    mindestbestand REAL DEFAULT 0, material_id INTEGER REFERENCES material(id), gramm REAL DEFAULT 0, stunden REAL DEFAULT 0,
    notiz TEXT, aktiv INTEGER NOT NULL DEFAULT 1);
CREATE TABLE IF NOT EXISTS lagerbuchungen (
    id INTEGER PRIMARY KEY, artikel_id INTEGER NOT NULL REFERENCES lagerartikel(id), datum TEXT NOT NULL, menge REAL NOT NULL,
    grund TEXT NOT NULL, notiz TEXT, erfasst_von TEXT, erfasst TEXT);
CREATE TABLE IF NOT EXISTS wartung (
    id INTEGER PRIMARY KEY, drucker TEXT NOT NULL, aufgabe TEXT NOT NULL, intervall_stunden REAL, intervall_tage INTEGER,
    zuletzt_stunden REAL DEFAULT 0, zuletzt_datum TEXT, hinweis TEXT, aktiv INTEGER NOT NULL DEFAULT 1);
CREATE TABLE IF NOT EXISTS druckerstunden (
    drucker TEXT PRIMARY KEY, basis REAL DEFAULT 0, live_bei_basis REAL DEFAULT 0, geaendert TEXT);
CREATE TABLE IF NOT EXISTS arbeitszeiten (
    id INTEGER PRIMARY KEY, art TEXT NOT NULL, beleg_id INTEGER NOT NULL, datum TEXT NOT NULL, minuten INTEGER NOT NULL,
    taetigkeit TEXT, notiz TEXT, benutzer TEXT, erfasst TEXT);
CREATE INDEX IF NOT EXISTS arbeitszeiten_beleg ON arbeitszeiten(art, beleg_id);
CREATE TABLE IF NOT EXISTS fahrtziele (
    id INTEGER PRIMARY KEY, name TEXT NOT NULL, adresse TEXT, km REAL DEFAULT 0, zweck TEXT, aktiv INTEGER NOT NULL DEFAULT 1);
CREATE TABLE IF NOT EXISTS fahrten (
    id INTEGER PRIMARY KEY, datum TEXT NOT NULL, ziel TEXT NOT NULL, zweck TEXT NOT NULL, km_einfach REAL NOT NULL,
    hin_zurueck INTEGER NOT NULL DEFAULT 1, km REAL NOT NULL, satz REAL NOT NULL, kunde_id INTEGER, art TEXT, beleg_id INTEGER,
    ziel_id INTEGER, notiz TEXT, erfasst_von TEXT, erfasst TEXT);
CREATE INDEX IF NOT EXISTS fahrten_datum ON fahrten(datum);
CREATE TABLE IF NOT EXISTS fahrten_ignoriert (datum TEXT PRIMARY KEY);
CREATE TABLE IF NOT EXISTS bankumsaetze (
    id INTEGER PRIMARY KEY, schluessel TEXT UNIQUE NOT NULL, datum TEXT NOT NULL, betrag REAL NOT NULL, name TEXT, iban TEXT,
    zweck TEXT, status TEXT NOT NULL DEFAULT 'offen', zahlung_id INTEGER, ausgabe_id INTEGER, info TEXT,
    eingelesen TEXT, eingelesen_von TEXT, erledigt_von TEXT);
CREATE TABLE IF NOT EXISTS positionen (
    id INTEGER PRIMARY KEY, rechnung_id INTEGER NOT NULL REFERENCES rechnungen(id) ON DELETE CASCADE,
    pos INTEGER NOT NULL, beschreibung TEXT NOT NULL, material_id INTEGER REFERENCES material(id),
    gramm REAL DEFAULT 0, stunden REAL DEFAULT 0, menge REAL NOT NULL DEFAULT 1,
    preis_manuell REAL, preis REAL NOT NULL, lizenz TEXT);
"""


class DB:
    def __init__(self, pfad=None, init=True):
        self.pfad = Path(pfad) if pfad else DB_DATEI()
        neu = not self.pfad.exists()
        self.con = sqlite3.connect(self.pfad, timeout=15, check_same_thread=False)
        self.con.row_factory = sqlite3.Row
        self.con.execute("PRAGMA foreign_keys = ON")
        if init:
            self.con.execute("PRAGMA journal_mode = WAL")
            self.con.executescript(SCHEMA)
            for k, v in STANDARD_EINSTELLUNGEN.items():
                self.con.execute("INSERT OR IGNORE INTO einstellungen VALUES (?,?)", (k, v))
            # Inhaber noch leer (ältere Datenbank)? Dann den Namen eintragen
            self.con.execute("UPDATE einstellungen SET wert=? WHERE schluessel='inhaber' AND TRIM(COALESCE(wert,''))=''", (INHABER_NAME,))
            self.con.commit()
            # Ergänzungen ab Version 2.1 / 3.0 / 3.1 (bestehende Datenbanken werden automatisch erweitert)
            neue_spalten = {
                "rechnungen": [("erstellt_von", "TEXT"), ("versendet_von", "TEXT"), ("bezahlt_von", "TEXT"),
                               ("storno_nr", "TEXT"), ("storno_am", "TEXT"), ("storno_grund", "TEXT"),
                               ("storno_von", "TEXT"), ("logo", "INTEGER"), ("angebot_id", "INTEGER"),
                               ("ansprechpartner", "TEXT"), ("materialhinweis", "INTEGER DEFAULT 1"), ("mindestpreis", "INTEGER DEFAULT 1"),
                               ("rabatt", "TEXT")],
                "kunden": [("logo", "INTEGER"), ("erechnung", "INTEGER DEFAULT 0"), ("anonymisiert", "TEXT"), ("entfernung_km", "REAL")],
                "ausgaben": [("zahlungsart", "TEXT DEFAULT 'Überweisung'"), ("nutzungsdauer", "INTEGER"), ("quelle", "TEXT")],
                # 3.1: Modell / Lizenz je Position (nur intern, steht nicht auf Rechnung oder Angebot)
                "positionen": [("lizenz", "TEXT"), ("lager_id", "INTEGER")],
                "angebot_positionen": [("lizenz", "TEXT"), ("lager_id", "INTEGER")],
                "material": [("bestellt_am", "TEXT"), ("bestellt_spulen", "REAL"), ("hinweis", "TEXT")],
                # 3.3: Ansprechpartner – Telefon/E-Mail je Benutzer, Stand beim Anlegen je Beleg (JSON)
                "benutzer": [("telefon", "TEXT"), ("email", "TEXT"), ("rechte", "TEXT")],
                "angebote": [("ansprechpartner", "TEXT"), ("widerruf", "TEXT DEFAULT 'sonder'"), ("materialhinweis", "INTEGER DEFAULT 1"),
                             ("mindestpreis", "INTEGER DEFAULT 1"), ("rabatt", "TEXT")],
                # 3.42: Druck-Warteschlange
                "auftragsstufen": [("drucker", "TEXT"), ("reihenfolge", "INTEGER")],
                # 3.50: Fotos für die Galerie der Website freigeben
                "auftragsdateien": [("website", "INTEGER DEFAULT 0"), ("website_titel", "TEXT"), ("website_material", "TEXT")],
            }
            for tabelle, liste in neue_spalten.items():
                vorhanden = {r[1] for r in self.con.execute(f"PRAGMA table_info({tabelle})")}
                for sp, typ in liste:
                    if sp not in vorhanden:
                        self.con.execute(f"ALTER TABLE {tabelle} ADD COLUMN {sp} {typ}")
                        if sp == "materialhinweis":   # 3.29: verschickte Belege bleiben, wie sie waren
                            self.con.execute(f"UPDATE {tabelle} SET materialhinweis=0 WHERE status<>'Entwurf'")
            # 3.3: Grußzeile der E-Mails mit dem Ansprechpartner statt immer mit dem Inhaber
            # (für eigene Belege ist das weiterhin der Inhaber)
            for sch in ("mail_text", "mail_text_angebot", "mail_text_storno", "mail_text_mahnung"):
                self.con.execute("UPDATE einstellungen SET wert=REPLACE(wert, ?, ?) WHERE schluessel=?",
                                 ("Viele Grüße\n{INHABER}\n{FIRMA}", "Viele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}", sch))
            # 3.29: Materialhinweis-Vorschlag für Materialien ohne Eintrag ('' = bewusst leer)
            for m in self.con.execute("SELECT id, typ, bezeichnung FROM material WHERE hinweis IS NULL").fetchall():
                self.con.execute("UPDATE material SET hinweis=? WHERE id=?", (material_hinweis_vorschlag(m["typ"], m["bezeichnung"]), m["id"]))
            self.con.commit()
            self._view()
            # Bezahlte Rechnungen aus Version 2.x bekommen eine Zahlung (für die Einnahmen nach Zahlungseingang)
            for r in self.con.execute("SELECT * FROM v_rechnung WHERE status='Bezahlt' AND id NOT IN "
                                      "(SELECT rechnung_id FROM zahlungen)").fetchall():
                self.con.execute("INSERT INTO zahlungen (rechnung_id, datum, betrag, art, notiz, erfasst_von, erfasst) "
                                 "VALUES (?,?,?,?,?,?,?)", (r["id"], r["bezahlt_am"] or r["datum"], r["netto"] + r["ust"],
                                                            "Überweisung", "aus Version 2 übernommen", r["bezahlt_von"],
                                                            dt.datetime.now().isoformat(timespec="seconds")))
            self.con.commit()
        self.ist_neu = neu
        self.benutzer = None  # Anzeigename des angemeldeten Benutzers (vom Server gesetzt)
        self.benutzer_id = None  # Nummer des angemeldeten Benutzers (vom Server gesetzt)

    def ansprechpartner_jetzt(self):
        """Ansprechpartner für einen neuen Beleg: wer ihn anlegt (Name, Telefon, E-Mail) – als JSON festgehalten,
        damit sich ein verschickter Beleg nie nachträglich ändert. Abgeschaltet → None."""
        if self.einstellungen().get("ansprechpartner_zeigen", "1") != "1":
            return None
        b = self.con.execute("SELECT * FROM benutzer WHERE id=?", (self.benutzer_id,)).fetchone() if self.benutzer_id else None
        if b:
            d = dict(name=(b["anzeigename"] or b["name"] or "").strip(), telefon=(b["telefon"] or "").strip(),
                     email=(b["email"] or "").strip())
        else:
            d = dict(name=(self.einstellungen().get("inhaber") or INHABER_NAME).strip(), telefon="", email="")
        return json.dumps(d, ensure_ascii=False) if d["name"] else None

    # ---- Einstellungen ----
    def einstellungen(self):
        return {r["schluessel"]: r["wert"] for r in self.con.execute("SELECT * FROM einstellungen")}

    def speichere_einstellungen(self, werte: dict):
        iban = (werte.get("iban") or "").strip()
        if iban and not iban_gueltig(iban):
            raise ValueError("Die IBAN ist ungültig (Prüfziffer stimmt nicht) – bitte prüfen. "
                             "Eine falsche IBAN würde auf jeder Rechnung und im GiroCode stehen.")
        for k in ("email", "mail_von_rechnung", "mail_von_angebot", "mail_von_mahnung", "mail_von_zahlung", "mail_von_versand",
                  "mail_von_brief"):
            v = (werte.get(k) or "").strip()
            if v and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", v):
                raise ValueError(f"„{v}“ ist keine gültige E-Mail-Adresse.")
        if "versand_dienst" in werte and werte["versand_dienst"] not in VERSANDDIENSTE:
            raise ValueError("Unbekannter Paketdienst.")
        with self.con:
            for k, v in werte.items():
                if k not in STANDARD_EINSTELLUNGEN:
                    continue
                self.con.execute("INSERT OR REPLACE INTO einstellungen VALUES (?,?)", (k, str(v)))

    # ---- Kunden ----
    def kunden(self):
        return self.con.execute("""
            SELECT k.*,
              COALESCE((SELECT SUM(b.netto+b.ust) FROM v_rechnung b WHERE b.kunde_id=k.id AND b.status<>'Storniert'),0) AS umsatz,
              COALESCE((SELECT SUM(b.offen_betrag) FROM v_rechnung b WHERE b.kunde_id=k.id AND b.status='Versendet'),0) AS offen
            FROM kunden k ORDER BY k.kdnr""").fetchall()

    def kunde(self, kid):
        return self.con.execute("SELECT * FROM kunden WHERE id=?", (kid,)).fetchone()

    def naechste_nr(self, tabelle, feld, prefix):
        if (tabelle, feld) not in (("kunden", "kdnr"), ("material", "matnr"), ("rechnungen", "nr"), ("angebote", "nr")):
            raise ValueError("Ungültige Anfrage.")
        nrs = [r[0] for r in self.con.execute(f"SELECT {feld} FROM {tabelle}")]
        n = max([int(x[len(prefix):]) for x in nrs if x.startswith(prefix) and x[len(prefix):].isdigit()] or [0])
        return f"{prefix}{n + 1:03d}"

    def speichere_kunde(self, d, kid=None):
        felder = ["kdnr", "name", "ansprechpartner", "strasse", "plz", "ort", "email", "telefon", "notiz", "erechnung"]
        d = dict(d)
        d["erechnung"] = 1 if d.get("erechnung") in (1, True, "1", "true") else 0
        if not d.get("name", "").strip():
            raise ValueError("Bitte einen Namen bzw. Firmennamen eingeben.")
        if not d.get("kdnr", "").strip():
            d["kdnr"] = self.naechste_nr("kunden", "kdnr", "K")
        try:
            with self.con:
                if kid:
                    self.con.execute(f"UPDATE kunden SET {', '.join(f + '=?' for f in felder)} WHERE id=?",
                                     [d.get(f, "") for f in felder] + [kid])
                else:
                    cur = self.con.execute(f"INSERT INTO kunden ({', '.join(felder)}) VALUES ({','.join('?' * len(felder))})",
                                           [d.get(f, "") for f in felder])
                    kid = cur.lastrowid
        except sqlite3.IntegrityError:
            raise ValueError(f"Die Kundennummer {d['kdnr']} gibt es schon.")
        return kid

    def loesche_kunde(self, kid):
        n = self.con.execute("SELECT COUNT(*) FROM rechnungen WHERE kunde_id=?", (kid,)).fetchone()[0]
        n += self.con.execute("SELECT COUNT(*) FROM angebote WHERE kunde_id=?", (kid,)).fetchone()[0]
        if n:
            raise ValueError(f"Für diesen Kunden gibt es {n} Rechnung(en)/Angebot(e) – er kann nicht gelöscht werden. "
                             "Nach Ablauf der Aufbewahrungsfrist kann er anonymisiert werden.")
        with self.con:
            self.con.execute("DELETE FROM kunden WHERE id=?", (kid,))

    # ---- Material ----
    def materialien(self):
        return self.con.execute("""
            SELECT m.*,
              CASE WHEN m.spulengewicht>0 THEN m.spulenpreis/m.spulengewicht ELSE 0 END AS preis_g,
              COALESCE((SELECT SUM(p.gramm*p.menge) FROM positionen p JOIN rechnungen r ON r.id=p.rechnung_id
                        WHERE p.material_id=m.id AND r.status<>'Storniert'),0)
              + COALESCE((SELECT SUM(b.gramm) FROM materialbuchungen b WHERE b.material_id=m.id),0) AS verbrauch,
              COALESCE((SELECT SUM(b.gramm) FROM materialbuchungen b WHERE b.material_id=m.id AND b.grund<>'Inventur-Korrektur'),0) AS sonstverbrauch
            FROM material m ORDER BY m.matnr""").fetchall()

    def material(self, mid):
        if not mid:
            return None
        return self.con.execute("""SELECT m.*, CASE WHEN m.spulengewicht>0 THEN m.spulenpreis/m.spulengewicht ELSE 0 END AS preis_g
                                   FROM material m WHERE id=?""", (mid,)).fetchone()

    def speichere_material(self, d, mid=None):
        felder = ["matnr", "bezeichnung", "typ", "hersteller", "farbe", "spulengewicht", "spulenpreis",
                  "spulen_gekauft", "mindestbestand", "hinweis"]
        d = dict(d)
        if d.get("hinweis") is None:      # 3.29: nicht mitgeschickt → bisherigen behalten bzw. Vorschlag
            alt = self.con.execute("SELECT hinweis FROM material WHERE id=?", (mid,)).fetchone() if mid else None
            d["hinweis"] = alt["hinweis"] if alt and alt["hinweis"] is not None else material_hinweis_vorschlag(d.get("typ"), d.get("bezeichnung"))
        d["hinweis"] = (d["hinweis"] or "").strip()
        if not d.get("bezeichnung", "").strip():
            raise ValueError("Bitte eine Bezeichnung eingeben.")
        if not d.get("matnr", "").strip():
            d["matnr"] = self.naechste_nr("material", "matnr", "M")
        try:
            with self.con:
                if mid:
                    self.con.execute(f"UPDATE material SET {', '.join(f + '=?' for f in felder)} WHERE id=?",
                                     [d.get(f) for f in felder] + [mid])
                else:
                    cur = self.con.execute(f"INSERT INTO material ({', '.join(felder)}) VALUES ({','.join('?' * len(felder))})",
                                           [d.get(f) for f in felder])
                    mid = cur.lastrowid
        except sqlite3.IntegrityError:
            raise ValueError(f"Die Materialnummer {d['matnr']} gibt es schon.")
        return mid

    def spulen_nachkaufen(self, mid, anzahl):
        with self.con:
            self.con.execute("UPDATE material SET spulen_gekauft = spulen_gekauft + ? WHERE id=?", (anzahl, mid))

    def loesche_material(self, mid):
        n = self.con.execute("SELECT COUNT(*) FROM positionen WHERE material_id=?", (mid,)).fetchone()[0]
        n += self.con.execute("SELECT COUNT(*) FROM angebot_positionen WHERE material_id=?", (mid,)).fetchone()[0]
        n += self.con.execute("SELECT COUNT(*) FROM materialbuchungen WHERE material_id=?", (mid,)).fetchone()[0]
        if n:
            raise ValueError(f"Dieses Material wird in {n} Rechnungsposition(en) verwendet – es kann nicht gelöscht werden.")
        with self.con:
            self.con.execute("DELETE FROM material WHERE id=?", (mid,))

    # ---- Kalkulation ----
    def kalkuliere(self, material_id, gramm, std):
        e = self.einstellungen()
        m = self.material(material_id)
        preis_g = m["preis_g"] if m else 0.0
        kosten = gramm * preis_g + std * zahl(e["maschinensatz"])
        return runde(kosten * (1 + zahl(e["aufschlag"]) / 100))

    # ---- Rechnungen ----
    def _view(self):
        self.con.executescript("""
        DROP VIEW IF EXISTS v_rechnung;
        DROP VIEW IF EXISTS v_rechnung_basis;
        CREATE VIEW v_rechnung_basis AS
        SELECT r.*, k.name AS kunde, k.kdnr, k.email, k.erechnung AS kunde_erechnung,
          COALESCE((SELECT SUM(ROUND(p.preis*p.menge,2)) FROM positionen p WHERE p.rechnung_id=r.id),0) AS netto,
          CASE WHEN r.ku=1 THEN 0 ELSE ROUND(COALESCE((SELECT SUM(ROUND(p.preis*p.menge,2)) FROM positionen p WHERE p.rechnung_id=r.id),0)*r.ust_satz/100,2) END AS ust,
          date(r.datum, '+' || r.zahlungsziel || ' days') AS faellig,
          ROUND(COALESCE((SELECT SUM(z.betrag) FROM zahlungen z WHERE z.rechnung_id=r.id),0),2) AS bezahlt,
          COALESCE((SELECT MAX(m.stufe) FROM mahnungen m WHERE m.rechnung_id=r.id),0) AS mahnstufe,
          COALESCE((SELECT SUM(m.gebuehr) FROM mahnungen m WHERE m.rechnung_id=r.id),0) AS mahngebuehren
        FROM rechnungen r JOIN kunden k ON k.id=r.kunde_id;
        CREATE VIEW v_rechnung AS
        SELECT b.*, ROUND(b.netto + b.ust - b.bezahlt, 2) AS offen_betrag FROM v_rechnung_basis b;
        DROP VIEW IF EXISTS v_angebot;
        CREATE VIEW v_angebot AS
        SELECT a.*, k.name AS kunde, k.kdnr, k.email,
          COALESCE((SELECT SUM(ROUND(p.preis*p.menge,2)) FROM angebot_positionen p WHERE p.angebot_id=a.id),0) AS netto,
          CASE WHEN a.ku=1 THEN 0 ELSE ROUND(COALESCE((SELECT SUM(ROUND(p.preis*p.menge,2)) FROM angebot_positionen p WHERE p.angebot_id=a.id),0)*a.ust_satz/100,2) END AS ust,
          (SELECT r.nr FROM rechnungen r WHERE r.id=a.rechnung_id) AS rechnung_nr
        FROM angebote a JOIN kunden k ON k.id=a.kunde_id;
        """)

    def rechnungen(self, status=None, suche=""):
        sql = "SELECT *, netto+ust AS brutto FROM v_rechnung WHERE 1=1"
        args = []
        if status and status != "Alle":
            if status == "Überfällig":
                sql += " AND status='Versendet' AND faellig < date('now','localtime')"
            else:
                sql += " AND status=?"
                args.append(status)
        if suche:
            # auch nach Positionstext und Modell / Lizenz suchen (z. B. „MakerWorld“)
            sql += (" AND (nr LIKE ? OR kunde LIKE ? OR kdnr LIKE ? OR id IN "
                    "(SELECT rechnung_id FROM positionen WHERE beschreibung LIKE ? OR lizenz LIKE ?))")
            args += [f"%{suche}%"] * 5
        sql += " ORDER BY datum DESC, nr DESC"
        return self.con.execute(sql, args).fetchall()

    def rechnung(self, rid):
        return self.con.execute("SELECT *, netto+ust AS brutto FROM v_rechnung WHERE id=?", (rid,)).fetchone()

    def positionen(self, rid):
        return self.con.execute("""SELECT p.*, m.matnr, m.bezeichnung AS mat_bez, ROUND(p.preis*p.menge,2) AS gesamt
                                   FROM positionen p LEFT JOIN material m ON m.id=p.material_id
                                   WHERE rechnung_id=? ORDER BY pos""", (rid,)).fetchall()

    def naechste_rechnungsnr(self, jahr=None):
        jahr = jahr or dt.date.today().year
        return self.naechste_nr("rechnungen", "nr", f"{jahr}-")

    def mindestpreis(self):
        return max(0.0, zahl(self.einstellungen().get("mindestpreis"), 0))

    def _mindestpreis_aktiv(self, tabelle, bid, kopf):
        """3.31: je Beleg an-/abwählbar. Nicht mitgeschickt → bisheriger Wert des Belegs, neu → an."""
        if "mindestpreis" in kopf:
            return 1 if kopf["mindestpreis"] else 0
        if bid:
            r = self.con.execute(f"SELECT mindestpreis FROM {tabelle} WHERE id=?", (bid,)).fetchone()
            if r and r["mindestpreis"] is not None:
                return r["mindestpreis"]
        return 1

    def _mindestpreis_anwenden(self, positionen, aktiv=1):
        """3.30: Liegt die Warensumme (ohne Versand) unter dem Mindestpreis, kommt eine Position
        „Mindestauftragswert …“ mit der Differenz dazu. Eine alte Aufschlag-Position wird vorher entfernt."""
        pos = [dict(p) for p in positionen if not str(p.get("beschreibung") or "").startswith(MINDEST_PRAEFIX)]
        mp = self.mindestpreis() if aktiv else 0
        if mp <= 0:
            return pos
        ware, summe = [], 0.0
        for p in self._lager_positionen(pos):
            if str(p.get("beschreibung") or "").startswith(VERSAND_PRAEFIX):
                continue
            preis = p["preis_manuell"] if p.get("preis_manuell") is not None else \
                self.kalkuliere(p.get("material_id"), p.get("gramm") or 0, p.get("stunden") or 0)
            summe += runde(preis * zahl(p.get("menge"), 1))
            ware.append(p)
        summe = runde(summe)
        if not ware or summe <= 0 or summe >= mp - 0.004:
            return pos
        zuschlag = {"beschreibung": f"{MINDEST_PRAEFIX} {euro(mp)} – Aufschlag", "material_id": None, "gramm": 0, "stunden": 0,
                    "menge": 1, "preis_manuell": runde(mp - summe), "lizenz": None, "lager_id": None}
        letzte = max(i for i, p in enumerate(pos) if not str(p.get("beschreibung") or "").startswith(VERSAND_PRAEFIX))
        return pos[:letzte + 1] + [zuschlag] + pos[letzte + 1:]

    # ---- 3.42: Nachlass (Rabatt) je Beleg ----
    @staticmethod
    def rabatt_lesen(text):
        """„10 %“ / „10%“ → ("prozent", 10.0); „5,00“ → ("betrag", 5.0); leer → None."""
        t = str(text or "").strip().replace("€", "").strip()
        if not t:
            return None
        prozent = t.endswith("%")
        try:
            w = zahl(t.rstrip("%").strip(), None)
        except ValueError:
            w = None
        if w is None or w <= 0 or (prozent and w > 100):
            raise ValueError("Nachlass bitte als Prozent (z. B. 10 %) oder Betrag in Euro (z. B. 5,00) angeben.")
        return ("prozent", runde(w)) if prozent else ("betrag", runde(w))

    def rabatt_text(self, text):
        r = self.rabatt_lesen(text)
        if not r:
            return ""
        return f"{_pz(r[1])} %" if r[0] == "prozent" else zahl_de(r[1])

    def _rabatt_wert(self, tabelle, bid, kopf):
        if "rabatt" in kopf:
            return self.rabatt_text(kopf.get("rabatt"))
        if bid:
            r = self.con.execute(f"SELECT rabatt FROM {tabelle} WHERE id=?", (bid,)).fetchone()
            if r and r["rabatt"]:
                return r["rabatt"]
        return ""

    def _rabatt_anwenden(self, positionen, rabatt):
        """Alte Nachlass-Position entfernen, neue aus der Warensumme (ohne Versand/Mindestaufschlag) berechnen."""
        pos = [dict(p) for p in positionen if not RABATT_MUSTER.match(str(p.get("beschreibung") or ""))]
        r = self.rabatt_lesen(rabatt)
        if not r:
            return pos
        summe, ware = 0.0, False
        for p in self._lager_positionen(pos):
            b = str(p.get("beschreibung") or "")
            if b.startswith(VERSAND_PRAEFIX) or b.startswith(MINDEST_PRAEFIX):
                continue
            preis = p["preis_manuell"] if p.get("preis_manuell") is not None else \
                self.kalkuliere(p.get("material_id"), p.get("gramm") or 0, p.get("stunden") or 0)
            summe += runde(preis * zahl(p.get("menge"), 1))
            ware = True
        summe = runde(summe)
        if not ware or summe <= 0:
            return pos
        betrag = runde(summe * r[1] / 100) if r[0] == "prozent" else min(r[1], summe)
        if betrag <= 0:
            return pos
        zeile = {"beschreibung": f"{RABATT_PRAEFIX} {_pz(r[1])} %" if r[0] == "prozent" else RABATT_PRAEFIX,
                 "material_id": None, "gramm": 0, "stunden": 0, "menge": 1, "preis_manuell": -betrag, "lizenz": None, "lager_id": None}
        letzte = max(i for i, p in enumerate(pos) if not str(p.get("beschreibung") or "").startswith((VERSAND_PRAEFIX, MINDEST_PRAEFIX)))
        return pos[:letzte + 1] + [zeile] + pos[letzte + 1:]

    def speichere_rechnung(self, kopf: dict, positionen: list, rid=None):
        aktiv = self._mindestpreis_aktiv("rechnungen", rid, kopf)
        rabatt = self._rabatt_wert("rechnungen", rid, kopf)
        rid = self._speichere_rechnung(kopf, self._mindestpreis_anwenden(self._rabatt_anwenden(positionen, rabatt), aktiv), rid)
        self._materialhinweis_setzen("rechnungen", rid, kopf)
        with self.con:
            self.con.execute("UPDATE rechnungen SET mindestpreis=?, rabatt=? WHERE id=?", (aktiv, rabatt or None, rid))
        return rid

    def speichere_angebot(self, kopf: dict, positionen: list, aid=None):
        aktiv = self._mindestpreis_aktiv("angebote", aid, kopf)
        rabatt = self._rabatt_wert("angebote", aid, kopf)
        aid = self._speichere_angebot(kopf, self._mindestpreis_anwenden(self._rabatt_anwenden(positionen, rabatt), aktiv), aid)
        self._materialhinweis_setzen("angebote", aid, kopf)
        with self.con:
            self.con.execute("UPDATE angebote SET mindestpreis=?, rabatt=? WHERE id=?", (aktiv, rabatt or None, aid))
        return aid

    def _materialhinweis_setzen(self, tabelle, bid, kopf):
        if bid and "materialhinweis" in kopf:
            with self.con:
                self.con.execute(f"UPDATE {tabelle} SET materialhinweis=? WHERE id=?", (1 if kopf["materialhinweis"] else 0, bid))

    def materialhinweise(self, art, bid):
        """3.29: Hinweise zum Material für einen Beleg – nur zu den verwendeten Materialien, plus allgemeiner Satz."""
        tab, ptab, sp = ("angebote", "angebot_positionen", "angebot_id") if art == "angebot" else ("rechnungen", "positionen", "rechnung_id")
        k = self.con.execute(f"SELECT materialhinweis FROM {tab} WHERE id=?", (bid,)).fetchone()
        if not k or k["materialhinweis"] == 0:
            return []
        mids = []
        for p in self.con.execute(f"SELECT p.material_id, l.material_id AS lager_mat FROM {ptab} p "
                                  f"LEFT JOIN lagerartikel l ON l.id=p.lager_id WHERE p.{sp}=? ORDER BY p.pos", (bid,)):
            m = p["material_id"] or p["lager_mat"]
            if m and m not in mids:
                mids.append(m)
        if not mids:
            return []
        erg = []
        for m in mids:
            r = self.con.execute("SELECT hinweis FROM material WHERE id=?", (m,)).fetchone()
            h = (r["hinweis"] or "").strip() if r else ""
            if h and h not in erg:
                erg.append(h)
        allg = (self.einstellungen().get("materialhinweis_allgemein") or "").strip()
        if allg:
            erg.append(allg)
        return erg

    def _speichere_rechnung(self, kopf: dict, positionen: list, rid=None):
        """kopf: nr, datum(iso), leistungsdatum(iso|None), kunde_id, notiz
           positionen: Liste von dicts (beschreibung, material_id, gramm, stunden, menge, preis_manuell)"""
        if not kopf.get("kunde_id"):
            raise ValueError("Bitte einen Kunden auswählen.")
        if not positionen:
            raise ValueError("Die Rechnung braucht mindestens eine Position.")
        positionen = self._lager_positionen(positionen)
        e = self.einstellungen()
        with self.con:
            if rid:
                alt = self.con.execute("SELECT status FROM rechnungen WHERE id=?", (rid,)).fetchone()
                if alt["status"] != "Entwurf":
                    raise ValueError("Nur Rechnungen im Status 'Entwurf' können geändert werden.")
                self.con.execute("""UPDATE rechnungen SET datum=?, leistungsdatum=?, kunde_id=?, notiz=?,
                                    ku=?, ust_satz=?, zahlungsziel=? WHERE id=?""",
                                 (kopf["datum"], kopf.get("leistungsdatum"), kopf["kunde_id"], kopf.get("notiz", ""),
                                  int(e["ku"] == "1"), zahl(e["ust_satz"]), int(zahl(e["zahlungsziel"])), rid))
                self.con.execute("DELETE FROM positionen WHERE rechnung_id=?", (rid,))
            else:
                nr = kopf.get("nr") or self.naechste_rechnungsnr()
                try:
                    cur = self.con.execute("""INSERT INTO rechnungen (nr, datum, leistungsdatum, kunde_id, notiz, status, ku, ust_satz,
                                              zahlungsziel, erstellt_von, logo, angebot_id, ansprechpartner)
                                              VALUES (?,?,?,?,?,'Entwurf',?,?,?,?,?,?,?)""",
                                           (nr, kopf["datum"], kopf.get("leistungsdatum"), kopf["kunde_id"], kopf.get("notiz", ""),
                                            int(e["ku"] == "1"), zahl(e["ust_satz"]), int(zahl(e["zahlungsziel"])), self.benutzer,
                                            self.logo_waehlen(kopf["kunde_id"]), kopf.get("angebot_id"),
                                            self.ansprechpartner_jetzt()))
                except sqlite3.IntegrityError:
                    raise ValueError(f"Die Rechnungsnummer {nr} gibt es schon.")
                rid = cur.lastrowid
            for i, p in enumerate(positionen, 1):
                preis = p["preis_manuell"] if p.get("preis_manuell") is not None else \
                    self.kalkuliere(p.get("material_id"), p.get("gramm") or 0, p.get("stunden") or 0)
                self.con.execute("""INSERT INTO positionen (rechnung_id, pos, beschreibung, material_id, gramm, stunden, menge, preis_manuell,
                                    preis, lizenz, lager_id) VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                                 (rid, i, p["beschreibung"], p.get("material_id"), p.get("gramm") or 0,
                                  p.get("stunden") or 0, p["menge"], p.get("preis_manuell"), preis, lizenz_text(p.get("lizenz")),
                                  self._lager_id(p.get("lager_id"))))
        return rid

    def setze_status(self, rid, status):
        if status not in STATUS:
            raise ValueError("Unbekannter Status.")
        heute = dt.date.today().isoformat()
        r = self.rechnung(rid)
        if not r:
            raise ValueError("Unbekannte Rechnung.")
        if status == "Storniert":
            return self.stornieren(rid, "")
        if status == "Bezahlt":
            if r["status"] not in ("Versendet", "Bezahlt"):
                raise ValueError("Nur versendete Rechnungen können als bezahlt markiert werden.")
            if r["offen_betrag"] > 0.004:
                return self.zahlung_erfassen(rid, {"datum": heute, "betrag": r["offen_betrag"], "art": "Überweisung"})
            return None
        if status == "Versendet" and r["status"] == "Bezahlt":
            # „Wieder offen“: Zahlungen entfernen (wird protokolliert)
            with self.con:
                self.con.execute("DELETE FROM zahlungen WHERE rechnung_id=?", (rid,))
        if status == "Entwurf" and r["status"] != "Entwurf":
            raise ValueError("Eine versendete Rechnung kann nicht wieder zum Entwurf werden.")
        with self.con:
            if status == "Versendet":
                self.con.execute("UPDATE rechnungen SET status=?, versendet_am=COALESCE(versendet_am, ?), "
                                 "versendet_von=COALESCE(versendet_von, ?), bezahlt_am=NULL, bezahlt_von=NULL WHERE id=?", (status, heute, self.benutzer, rid))
            elif status == "Bezahlt":
                self.con.execute("UPDATE rechnungen SET status=?, bezahlt_am=?, bezahlt_von=? WHERE id=?",
                                 (status, heute, self.benutzer, rid))
            else:
                self.con.execute("UPDATE rechnungen SET status=? WHERE id=?", (status, rid))

    def loesche_rechnung(self, rid):
        r = self.rechnung(rid)
        if r["status"] != "Entwurf":
            raise ValueError("Nur Entwürfe können gelöscht werden. Versendete Rechnungen bitte stornieren.")
        with self.con:
            self.con.execute("UPDATE angebote SET rechnung_id=NULL, status='Versendet' WHERE rechnung_id=?", (rid,))
            st = self.sendung(rid)
            self.con.execute("DELETE FROM sendungen WHERE rechnung_id=?", (rid,))
            self.con.execute("DELETE FROM rechnungen WHERE id=?", (rid,))
        if st and st.get("etikett_datei"):
            try:
                (versand_ordner() / st["etikett_datei"]).unlink()
            except OSError:
                pass

    # ---- Logo ----
    def logo_waehlen(self, kunde_id):
        """Logo-Nummer (1–3) für einen neuen Beleg – 0 = kein Logo. Einmal gewählt, bleibt sie beim Beleg."""
        import random
        modus = self.einstellungen().get("logo_modus", "kein")
        if modus in ("1", "2", "3"):
            return int(modus)
        if modus == "zufall_rechnung":
            return random.randint(1, 3)
        if modus == "zufall_kunde":
            k = self.kunde(kunde_id)
            if k and k["logo"]:
                return k["logo"]
            n = random.randint(1, 3)
            self.con.execute("UPDATE kunden SET logo=? WHERE id=?", (n, kunde_id))
            return n
        return 0

    def dhl_daten(self, rid):
        """Empfänger und gedrucktes Gewicht einer Rechnung zum Übertragen in die DHL-Onlinefrankierung."""
        r = self.rechnung(rid)
        k = self.kunde(r["kunde_id"])
        if k["anonymisiert"]:
            raise ValueError("Dieser Kunde ist anonymisiert – keine Adresse vorhanden.")
        gramm = sum((p["gramm"] or 0) * (p["menge"] or 0) for p in self.positionen(rid))
        return dict(dhl_empfaenger(k), rechnung=r["nr"], gramm=round(gramm))

    def sendung(self, rid):
        z = self.con.execute("SELECT * FROM sendungen WHERE rechnung_id=?", (rid,)).fetchone()
        return dict(z) if z else None

    def versand_daten(self, rid):
        """Alles für das Versand-Fenster: Empfänger (Straße/Hausnummer getrennt), Gewicht, gewählter Paketdienst,
        Sendungsnummer, ob ein Etikett eingelesen ist, und die Links der Paketdienste."""
        d = self.dhl_daten(rid)
        st = self.sendung(rid) or {}
        dienst = st.get("dienst")
        if not dienst:
            # 3.22: Versandposition der Rechnung („Versand: DHL Paket bis 2 kg“) bestimmt den Paketdienst
            for (b,) in self.con.execute("SELECT beschreibung FROM positionen WHERE rechnung_id=? AND beschreibung LIKE ?",
                                         (rid, VERSAND_PRAEFIX + "%")):
                dienst = next((k for k in VERSANDDIENSTE if b[len(VERSAND_PRAEFIX):].startswith(k)), None)
                if dienst:
                    break
        dienst = dienst or self.einstellungen().get("versand_dienst") or "DHL"
        if dienst not in VERSANDDIENSTE:
            dienst = "DHL"
        etikett = bool(st.get("etikett_datei")) and (versand_ordner() / st["etikett_datei"]).exists()
        return dict(d, rid=rid, dienst=dienst, sendungsnummer=st.get("sendungsnummer") or "", etikett=etikett,
                    ausschnitt=st.get("ausschnitt") or "auto", geaendert=st.get("geaendert") or "",
                    verfolgen=verfolgen_url(dienst, st.get("sendungsnummer")),
                    dienste=[dict(name=k, frankieren=v["frankieren"], frankieren_text=v["frankieren_text"], brief=bool(v.get("brief")))
                             for k, v in VERSANDDIENSTE.items()],
                    ausschnitte=[[k, v] for k, v in ETIKETT_AUSSCHNITTE.items()])

    def versand_speichern(self, rid, dienst, sendungsnummer="", ausschnitt=None):
        """Paketdienst und Sendungsnummer zu einer Rechnung merken (steht dann auf dem Versandbeleg)."""
        self.rechnung(rid)["nr"]
        if dienst not in VERSANDDIENSTE:
            raise ValueError("Unbekannter Paketdienst.")
        nr = sendungsnummer_pruefen(sendungsnummer)
        alt = self.sendung(rid) or {}
        if ausschnitt is None:
            ausschnitt = alt.get("ausschnitt") or "auto"
        if ausschnitt not in ETIKETT_AUSSCHNITTE:
            raise ValueError("Unbekannter Ausschnitt.")
        etikett = alt.get("etikett_datei")
        if etikett and alt.get("dienst") != dienst:
            # anderer Paketdienst: der eingelesene Schein gehört nicht mehr dazu
            try:
                (versand_ordner() / etikett).unlink()
            except OSError:
                pass
            etikett = None
        with self.con:
            if nr and not (alt.get("sendungsnummer") or ""):
                self._stufe_setzen("rechnung", rid, "Versendet")        # 3.27: Auftragstafel
            self.con.execute(
                "INSERT INTO sendungen (rechnung_id, dienst, sendungsnummer, etikett_datei, ausschnitt, geaendert, geaendert_von) "
                "VALUES (?,?,?,?,?,?,?) ON CONFLICT(rechnung_id) DO UPDATE SET dienst=excluded.dienst, "
                "sendungsnummer=excluded.sendungsnummer, etikett_datei=excluded.etikett_datei, ausschnitt=excluded.ausschnitt, "
                "geaendert=excluded.geaendert, geaendert_von=excluded.geaendert_von",
                (rid, dienst, nr, etikett, ausschnitt, dt.datetime.now().isoformat(timespec="seconds"),
                 getattr(self, "benutzer", "")))
        return dict(dienst=dienst, sendungsnummer=nr, vorher=alt)

    def versand_etikett_setzen(self, rid, datei, dienst=None):
        """Eingelesenes Etikett (Dateiname im Ordner Versandetiketten) zur Rechnung merken; gibt die alte Datei zurück."""
        alt = self.sendung(rid) or {}
        dienst = dienst or alt.get("dienst") or self.einstellungen().get("versand_dienst") or "DHL"
        if dienst not in VERSANDDIENSTE:
            raise ValueError("Unbekannter Paketdienst.")
        with self.con:
            self.con.execute(
                "INSERT INTO sendungen (rechnung_id, dienst, sendungsnummer, etikett_datei, ausschnitt, geaendert, geaendert_von) "
                "VALUES (?,?,?,?,?,?,?) ON CONFLICT(rechnung_id) DO UPDATE SET dienst=excluded.dienst, "
                "etikett_datei=excluded.etikett_datei, ausschnitt=excluded.ausschnitt, geaendert=excluded.geaendert, "
                "geaendert_von=excluded.geaendert_von",
                (rid, dienst, alt.get("sendungsnummer") or "", datei, alt.get("ausschnitt") or "auto",
                 dt.datetime.now().isoformat(timespec="seconds"), getattr(self, "benutzer", "")))
        return alt.get("etikett_datei")

    def versand_etikett_entfernen(self, rid):
        alt = self.sendung(rid) or {}
        if alt.get("etikett_datei"):
            with self.con:
                self.con.execute("UPDATE sendungen SET etikett_datei=NULL WHERE rechnung_id=?", (rid,))
            try:
                (versand_ordner() / alt["etikett_datei"]).unlink()
            except OSError:
                pass
        return dict(entfernt=bool(alt.get("etikett_datei")))

    def dhl_adressbuch_csv(self) -> str:
        """Alle Kunden mit Anschrift als CSV im Outlook-Format (so importiert das DHL-Kundenkonto Adressen)."""
        import csv, io
        spalten = ["Vorname", "Nachname", "Firma", "Straße privat", "Postleitzahl privat", "Ort privat", "Land/Region privat",
                   "E-Mail-Adresse"]
        aus = io.StringIO()
        w = csv.writer(aus, delimiter=",", quoting=csv.QUOTE_ALL, lineterminator="\r\n")
        w.writerow(spalten)
        n = 0
        for k in self.con.execute("SELECT * FROM kunden WHERE anonymisiert IS NULL ORDER BY name").fetchall():
            d = dhl_empfaenger(k)
            if not (d["strasse"] and d["plz"] and d["ort"]):
                continue
            w.writerow([d["vorname"], d["nachname"], d["firma"], f"{d['strasse']} {d['hausnr']}".strip(), d["plz"], d["ort"],
                        d["land"], ""])
            n += 1
        if not n:
            raise ValueError("Es gibt noch keine Kunden mit vollständiger Anschrift.")
        return aus.getvalue()

    def logo_fuer(self, gespeichert):
        if gespeichert is not None:
            return gespeichert
        modus = self.einstellungen().get("logo_modus", "kein")
        return int(modus) if modus in ("1", "2", "3") else 0

    # ---- Zahlungen ----
    def zahlungen(self, rid):
        return self.con.execute("SELECT * FROM zahlungen WHERE rechnung_id=? ORDER BY datum, id", (rid,)).fetchall()

    def zahlung_erfassen(self, rid, d):
        r = self.rechnung(rid)
        if not r:
            raise ValueError("Unbekannte Rechnung.")
        datum = datum_iso(d.get("datum")) or dt.date.today().isoformat()
        betrag = runde(zahl(d.get("betrag")))
        art = d.get("art") or "Überweisung"
        if art not in ZAHLUNGSARTEN:
            raise ValueError("Bitte eine Zahlungsart wählen.")
        if r["status"] == "Entwurf":
            raise ValueError("Die Rechnung ist noch ein Entwurf – bitte erst versenden.")
        if r["status"] == "Storniert":
            if betrag >= 0:
                raise ValueError("Zu einer stornierten Rechnung kann nur eine Erstattung (negativer Betrag) erfasst werden.")
            if -betrag > r["bezahlt"] + 0.004:
                raise ValueError("Es kann nicht mehr erstattet werden, als bezahlt wurde.")
        elif betrag <= 0:
            raise ValueError("Der Betrag muss größer als 0 sein (Erstattungen nur bei stornierten Rechnungen).")
        with self.con:
            cur = self.con.execute("INSERT INTO zahlungen (rechnung_id, datum, betrag, art, notiz, erfasst_von, erfasst) "
                                   "VALUES (?,?,?,?,?,?,?)", (rid, datum, betrag, art, (d.get("notiz") or "").strip(),
                                                              self.benutzer, dt.datetime.now().isoformat(timespec="seconds")))
            self._status_nach_zahlung(rid)
        return cur.lastrowid

    def zahlung_loeschen(self, zid):
        z = self.con.execute("SELECT * FROM zahlungen WHERE id=?", (zid,)).fetchone()
        if not z:
            raise ValueError("Unbekannte Zahlung.")
        with self.con:
            self.con.execute("DELETE FROM zahlungen WHERE id=?", (zid,))
            self.con.execute("UPDATE bankumsaetze SET status='offen', zahlung_id=NULL, info=NULL WHERE zahlung_id=?", (zid,))
            self._status_nach_zahlung(z["rechnung_id"])
        return z["rechnung_id"]

    def _status_nach_zahlung(self, rid):
        r = self.rechnung(rid)
        if r["status"] in ("Versendet", "Bezahlt"):
            if r["offen_betrag"] <= 0.004:
                letzte = self.con.execute("SELECT MAX(datum) FROM zahlungen WHERE rechnung_id=?", (rid,)).fetchone()[0]
                self.con.execute("UPDATE rechnungen SET status='Bezahlt', bezahlt_am=?, bezahlt_von=? WHERE id=?",
                                 (letzte, self.benutzer, rid))
            else:
                self.con.execute("UPDATE rechnungen SET status='Versendet', bezahlt_am=NULL, bezahlt_von=NULL WHERE id=?", (rid,))

    # ---- Storno ----
    def stornieren(self, rid, grund=""):
        r = self.rechnung(rid)
        if not r:
            raise ValueError("Unbekannte Rechnung.")
        if r["status"] == "Entwurf":
            raise ValueError("Ein Entwurf wird nicht storniert, sondern gelöscht.")
        if r["status"] == "Storniert":
            raise ValueError("Die Rechnung ist bereits storniert.")
        storno_nr = "ST-" + r["nr"]
        with self.con:
            self.con.execute("UPDATE rechnungen SET status='Storniert', storno_nr=?, storno_am=?, storno_grund=?, storno_von=? "
                             "WHERE id=?", (storno_nr, dt.date.today().isoformat(), (grund or "").strip(), self.benutzer, rid))
            self.con.execute("UPDATE angebote SET status='Versendet', rechnung_id=NULL WHERE rechnung_id=?", (rid,))
        return storno_nr

    # ---- Mahnungen ----
    def mahnungen(self, rid):
        return self.con.execute("SELECT * FROM mahnungen WHERE rechnung_id=? ORDER BY stufe", (rid,)).fetchall()

    def mahnung(self, mid):
        return self.con.execute("SELECT * FROM mahnungen WHERE id=?", (mid,)).fetchone()

    def mahnung_erstellen(self, rid):
        r = self.rechnung(rid)
        if not r or r["status"] != "Versendet" or r["offen_betrag"] <= 0.004:
            raise ValueError("Nur offene, versendete Rechnungen können angemahnt werden.")
        heute = dt.date.today()
        if r["faellig"] >= heute.isoformat():
            raise ValueError(f"Die Rechnung ist erst am {datum_de(r['faellig'])} fällig.")
        stufe = r["mahnstufe"] + 1
        if stufe > 3:
            raise ValueError("Es wurden bereits eine Zahlungserinnerung und zwei Mahnungen verschickt. "
                             "Als Nächstes käme ein gerichtliches Mahnverfahren (online-mahnantrag.de) oder ein Inkassobüro.")
        e = self.einstellungen()
        frist = (heute + dt.timedelta(days=int(zahl(e.get("mahnfrist", "7"))))).isoformat()
        gebuehr = runde(zahl(e.get("mahngebuehr", "0"))) if stufe >= 2 else 0
        with self.con:
            cur = self.con.execute("INSERT INTO mahnungen (rechnung_id, stufe, datum, frist, gebuehr, offen, erstellt_von) "
                                   "VALUES (?,?,?,?,?,?,?)", (rid, stufe, heute.isoformat(), frist, gebuehr,
                                                              runde(r["offen_betrag"] + r["mahngebuehren"] + gebuehr), self.benutzer))
        return cur.lastrowid

    def mahnung_versendet(self, mid):
        with self.con:
            self.con.execute("UPDATE mahnungen SET versendet_am=COALESCE(versendet_am, ?) WHERE id=?",
                             (dt.date.today().isoformat(), mid))

    # ---- Angebote ----
    def angebote(self, status=None, suche=""):
        sql, a = "SELECT *, netto+ust AS brutto FROM v_angebot WHERE 1=1", []
        if status and status not in ("Alle",):
            if status == "Offen":
                sql += " AND status IN ('Entwurf','Versendet')"
            else:
                sql += " AND status=?"
                a.append(status)
        if suche:
            sql += " AND (nr LIKE ? OR kunde LIKE ? OR kdnr LIKE ?)"
            a += [f"%{suche}%"] * 3
        return self.con.execute(sql + " ORDER BY datum DESC, nr DESC", a).fetchall()

    def angebot(self, aid):
        return self.con.execute("SELECT *, netto+ust AS brutto FROM v_angebot WHERE id=?", (aid,)).fetchone()

    def angebot_positionen(self, aid):
        return self.con.execute("""SELECT p.*, m.matnr, m.bezeichnung AS mat_bez, ROUND(p.preis*p.menge,2) AS gesamt
                                   FROM angebot_positionen p LEFT JOIN material m ON m.id=p.material_id
                                   WHERE angebot_id=? ORDER BY pos""", (aid,)).fetchall()

    def naechste_angebotsnr(self, jahr=None):
        jahr = jahr or dt.date.today().year
        return self.naechste_nr("angebote", "nr", f"A{jahr}-")

    def widerruf_arten(self):
        return {"arten": WIDERRUF_ARTEN, "standard": WIDERRUF_STANDARD}

    def _speichere_angebot(self, kopf: dict, positionen: list, aid=None):
        if not kopf.get("kunde_id"):
            raise ValueError("Bitte einen Kunden auswählen.")
        if not positionen:
            raise ValueError("Das Angebot braucht mindestens eine Position.")
        positionen = self._lager_positionen(positionen)
        e = self.einstellungen()
        widerruf = kopf.get("widerruf") or WIDERRUF_STANDARD
        if widerruf not in WIDERRUF_ARTEN:
            raise ValueError("Unbekannter Widerrufshinweis.")
        datum = kopf.get("datum") or dt.date.today().isoformat()
        gueltig = kopf.get("gueltig_bis") or (dt.date.fromisoformat(datum) +
                                              dt.timedelta(days=int(zahl(e.get("angebot_gueltig", "30"))))).isoformat()
        with self.con:
            if aid:
                alt = self.con.execute("SELECT status FROM angebote WHERE id=?", (aid,)).fetchone()
                if alt["status"] != "Entwurf":
                    raise ValueError("Nur Angebote im Status 'Entwurf' können geändert werden.")
                self.con.execute("UPDATE angebote SET datum=?, gueltig_bis=?, kunde_id=?, notiz=?, ku=?, ust_satz=?, widerruf=? "
                                 "WHERE id=?", (datum, gueltig, kopf["kunde_id"], kopf.get("notiz", ""), int(e["ku"] == "1"),
                                                zahl(e["ust_satz"]), widerruf, aid))
                self.con.execute("DELETE FROM angebot_positionen WHERE angebot_id=?", (aid,))
            else:
                nr = kopf.get("nr") or self.naechste_angebotsnr()
                try:
                    cur = self.con.execute("INSERT INTO angebote (nr, datum, gueltig_bis, kunde_id, notiz, status, ku, ust_satz, "
                                           "logo, erstellt_von, ansprechpartner, widerruf) VALUES (?,?,?,?,?,'Entwurf',?,?,?,?,?,?)",
                                           (nr, datum, gueltig, kopf["kunde_id"], kopf.get("notiz", ""), int(e["ku"] == "1"),
                                            zahl(e["ust_satz"]), self.logo_waehlen(kopf["kunde_id"]), self.benutzer,
                                            self.ansprechpartner_jetzt(), widerruf))
                except sqlite3.IntegrityError:
                    raise ValueError(f"Die Angebotsnummer {nr} gibt es schon.")
                aid = cur.lastrowid
            for i, p in enumerate(positionen, 1):
                preis = p["preis_manuell"] if p.get("preis_manuell") is not None else \
                    self.kalkuliere(p.get("material_id"), p.get("gramm") or 0, p.get("stunden") or 0)
                self.con.execute("""INSERT INTO angebot_positionen (angebot_id, pos, beschreibung, material_id, gramm, stunden, menge,
                                    preis_manuell, preis, lizenz, lager_id) VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                                 (aid, i, p["beschreibung"], p.get("material_id"), p.get("gramm") or 0,
                                  p.get("stunden") or 0, p["menge"], p.get("preis_manuell"), preis, lizenz_text(p.get("lizenz")),
                                  self._lager_id(p.get("lager_id"))))
        return aid

    def setze_angebot_status(self, aid, status):
        if status not in ANGEBOT_STATUS:
            raise ValueError("Unbekannter Status.")
        a = self.angebot(aid)
        if not a:
            raise ValueError("Unbekanntes Angebot.")
        if a["rechnung_id"] and status != "Angenommen":
            raise ValueError("Aus dem Angebot wurde schon eine Rechnung erstellt.")
        with self.con:
            if status == "Versendet":
                self.con.execute("UPDATE angebote SET status=?, versendet_am=COALESCE(versendet_am, ?), "
                                 "versendet_von=COALESCE(versendet_von, ?) WHERE id=?",
                                 (status, dt.date.today().isoformat(), self.benutzer, aid))
            else:
                self.con.execute("UPDATE angebote SET status=? WHERE id=?", (status, aid))

    def loesche_angebot(self, aid):
        a = self.angebot(aid)
        if not a or a["status"] != "Entwurf":
            raise ValueError("Nur Angebots-Entwürfe können gelöscht werden.")
        with self.con:
            self.con.execute("DELETE FROM angebote WHERE id=?", (aid,))

    def angebot_in_rechnung(self, aid):
        """Rechnungs-Entwurf aus einem Angebot – zu den angebotenen Preisen."""
        a = self.angebot(aid)
        if not a:
            raise ValueError("Unbekanntes Angebot.")
        if a["rechnung_id"]:
            raise ValueError(f"Aus diesem Angebot wurde schon die Rechnung {a['rechnung_nr']} erstellt.")
        if a["status"] == "Abgelehnt":
            raise ValueError("Das Angebot ist als abgelehnt markiert.")
        pos = [dict(beschreibung=p["beschreibung"], material_id=p["material_id"], gramm=p["gramm"], stunden=p["stunden"],
                    menge=p["menge"], preis_manuell=p["preis"], lizenz=p["lizenz"],
                    lager_id=p["lager_id"] if "lager_id" in p.keys() else None) for p in self.angebot_positionen(aid)]
        notiz = f"Gemäß Angebot {a['nr']} vom {datum_de(a['datum'])}." + (f"\n{a['notiz']}" if a["notiz"] else "")
        rid = self.speichere_rechnung({"datum": dt.date.today().isoformat(), "kunde_id": a["kunde_id"], "notiz": notiz,
                                       "angebot_id": aid, "materialhinweis": a["materialhinweis"] if "materialhinweis" in a.keys()
                                       and a["materialhinweis"] is not None else 1,
                                       "mindestpreis": a["mindestpreis"] if "mindestpreis" in a.keys()
                                       and a["mindestpreis"] is not None else 1,
                                       "rabatt": a["rabatt"] if "rabatt" in a.keys() else ""}, pos)
        with self.con:
            self.con.execute("UPDATE angebote SET status='Angenommen', rechnung_id=? WHERE id=?", (rid, aid))
            # 3.27: Stand auf der Auftragstafel und Dateien gehen mit (3.42: auch Drucker und Reihenfolge)
            st = self.con.execute("SELECT * FROM auftragsstufen WHERE art='angebot' AND beleg_id=?", (aid,)).fetchone()
            self._stufe_setzen("rechnung", rid, st["stufe"] if st and st["stufe"] not in ("Angefragt", "Erledigt") else "Angenommen")
            if st and st["drucker"]:
                self.con.execute("UPDATE auftragsstufen SET drucker=?, reihenfolge=? WHERE art='rechnung' AND beleg_id=?",
                                 (st["drucker"], st["reihenfolge"], rid))
            self.con.execute("DELETE FROM auftragsstufen WHERE art='angebot' AND beleg_id=?", (aid,))
            # Der Kunde hat mit dem Ansprechpartner des Angebots gesprochen – der bleibt auch auf der Rechnung
            if a["ansprechpartner"]:
                self.con.execute("UPDATE rechnungen SET ansprechpartner=? WHERE id=?", (a["ansprechpartner"], rid))
        return rid

    # ==================================================================== 3.27
    def _lager_positionen(self, positionen):
        """Positionen aus dem Lager: Filament ist schon beim Lagerzugang verbucht – also ohne Gramm/Stunden, Preis vom Artikel."""
        neu = []
        for p in positionen:
            p = dict(p)
            lid = self._lager_id(p.get("lager_id"))
            p["lager_id"] = lid
            if lid:
                a = self.con.execute("SELECT preis FROM lagerartikel WHERE id=?", (lid,)).fetchone()
                p["gramm"], p["stunden"], p["material_id"] = 0, 0, None
                if p.get("preis_manuell") is None:
                    p["preis_manuell"] = a["preis"] or 0
            neu.append(p)
        return neu

    def _lager_id(self, lid):
        try:
            lid = int(lid or 0)
        except (TypeError, ValueError):
            return None
        return lid if lid and self.con.execute("SELECT 1 FROM lagerartikel WHERE id=?", (lid,)).fetchone() else None

    # ---- Einkaufsliste (Filament unter Mindestbestand) ----
    def einkaufsliste(self):
        import math
        liste = []
        for m in self.materialien():
            gesamt = (m["spulen_gekauft"] or 0) * (m["spulengewicht"] or 0)
            rest = gesamt - (m["verbrauch"] or 0)
            if (m["mindestbestand"] or 0) <= 0 or rest >= m["mindestbestand"]:
                continue
            gew = m["spulengewicht"] or 1000
            spulen = max(1, math.ceil((m["mindestbestand"] - rest) / gew) + (1 if rest < m["mindestbestand"] / 2 else 0))
            bestellt = m["bestellt_spulen"] if "bestellt_spulen" in m.keys() else None
            liste.append({"id": m["id"], "matnr": m["matnr"], "bezeichnung": m["bezeichnung"], "typ": m["typ"] or "",
                          "hersteller": m["hersteller"] or "", "farbe": m["farbe"] or "", "rest": runde(max(rest, 0)),
                          "mindestbestand": m["mindestbestand"], "spulengewicht": gew, "spulenpreis": m["spulenpreis"] or 0,
                          "vorschlag": spulen, "kosten": runde(spulen * (m["spulenpreis"] or 0)),
                          "bestellt_am": m["bestellt_am"] if "bestellt_am" in m.keys() else None, "bestellt_spulen": bestellt})
        return {"liste": liste, "summe": runde(sum(x["kosten"] for x in liste if not x["bestellt_am"]))}

    def material_bestellt(self, mid, spulen):
        """Merken, dass Spulen bestellt sind (0 = Merker löschen)."""
        if not self.material(mid):
            raise ValueError("Unbekanntes Material.")
        spulen = zahl(spulen, 0)
        with self.con:
            if spulen > 0:
                self.con.execute("UPDATE material SET bestellt_am=?, bestellt_spulen=? WHERE id=?",
                                 (dt.date.today().isoformat(), spulen, mid))
            else:
                self.con.execute("UPDATE material SET bestellt_am=NULL, bestellt_spulen=NULL WHERE id=?", (mid,))

    def wareneingang(self, mid, d):
        """Bestellte Spulen sind da: Bestand erhöhen, auf Wunsch gleich als Ausgabe buchen."""
        anzahl = zahl(d.get("anzahl"))
        if anzahl <= 0:
            raise ValueError("Bitte die Anzahl der Spulen angeben.")
        aid = None
        if d.get("als_ausgabe"):
            aid = self.materialkauf(mid, d)
        else:
            self.spulen_nachkaufen(mid, anzahl)
        with self.con:
            self.con.execute("UPDATE material SET bestellt_am=NULL, bestellt_spulen=NULL WHERE id=?", (mid,))
        return aid

    # ---- Auftragstafel ----
    def _stufe_setzen(self, art, bid, stufe):
        self.con.execute("INSERT INTO auftragsstufen (art, beleg_id, stufe, geaendert, geaendert_von) VALUES (?,?,?,?,?) "
                         "ON CONFLICT(art, beleg_id) DO UPDATE SET stufe=excluded.stufe, geaendert=excluded.geaendert, "
                         "geaendert_von=excluded.geaendert_von",
                         (art, bid, stufe, dt.datetime.now().isoformat(timespec="seconds"), self.benutzer))

    def auftrag_stufe(self, art, bid, stufe):
        if art not in ("angebot", "rechnung"):
            raise ValueError("Unbekannte Belegart.")
        if stufe not in AUFTRAG_STUFEN + ["Erledigt"]:
            raise ValueError("Unbekannte Stufe.")
        b = self.angebot(bid) if art == "angebot" else self.rechnung(bid)
        if not b:
            raise ValueError("Unbekannter Beleg.")
        with self.con:
            self._stufe_setzen(art, bid, stufe)
        return b["nr"]

    def auftragstafel(self):
        """Karten für die Tafel: angenommene Angebote ohne Rechnung, Rechnungs-Entwürfe und alles mit eigener Stufe."""
        stufen = {(r["art"], r["beleg_id"]): dict(r) for r in self.con.execute("SELECT * FROM auftragsstufen")}
        grenze = (dt.datetime.now() - dt.timedelta(days=AUFTRAG_VERSENDET_TAGE)).isoformat(timespec="seconds")
        dateien = {}
        for r in self.con.execute("SELECT art, beleg_id, COUNT(*) FROM auftragsdateien GROUP BY art, beleg_id"):
            dateien[(r[0], r[1])] = r[2]
        karten = []

        def kurz(rows):
            t = [p["beschreibung"] for p in rows if not str(p["beschreibung"]).startswith((VERSAND_PRAEFIX, MINDEST_PRAEFIX))
                 and not RABATT_MUSTER.match(str(p["beschreibung"]))]
            return (", ".join(t[:2]) + (f" … (+{len(t) - 2})" if len(t) > 2 else ""))[:140]

        # 3.43: neue Anfragen von der Website
        for q in self.con.execute("SELECT * FROM anfragen WHERE status='Neu' ORDER BY eingang").fetchall():
            karten.append({"art": "anfrage", "id": q["id"], "nr": "Anfrage", "kunde": q["name"], "datum": q["eingang"][:10],
                           "betrag": 0, "beleg_status": "Neu", "stufe": "Angefragt", "seit": q["eingang"],
                           "inhalt": (q["wunsch"] or "")[:140], "dateien": 1 if q["datei"] else 0, "bezahlt": False,
                           "drucker": "", "reihenfolge": 0, "stunden": 0, "email": q["email"]})
        heute = dt.date.today().isoformat()
        for a in self.con.execute("SELECT * FROM v_angebot WHERE status IN ('Angenommen','Versendet','Entwurf') "
                                  "AND rechnung_id IS NULL ORDER BY datum, nr").fetchall():
            st = stufen.get(("angebot", a["id"]))
            if st and st["stufe"] == "Erledigt":
                continue
            # 3.42: offene Angebote stehen von selbst unter „Angefragt“, angenommene unter „Angenommen“
            if a["status"] == "Versendet" and not st and (a["gueltig_bis"] or heute) < heute:
                continue
            stufe = st["stufe"] if st else ("Angenommen" if a["status"] == "Angenommen" else "Angefragt")
            if a["status"] == "Angenommen" and stufe == "Angefragt":
                stufe = "Angenommen"
            karten.append({"art": "angebot", "id": a["id"], "nr": a["nr"], "kunde": a["kunde"], "datum": a["datum"],
                           "betrag": runde(a["netto"] + a["ust"]), "beleg_status": a["status"], "stufe": stufe,
                           "seit": (st or {}).get("geaendert") or a["datum"], "inhalt": kurz(self.angebot_positionen(a["id"])),
                           "dateien": dateien.get(("angebot", a["id"]), 0), "bezahlt": False,
                           "drucker": (st or {}).get("drucker") or "", "reihenfolge": (st or {}).get("reihenfolge") or 0,
                           "stunden": self.druckdauer("angebot", a["id"])})
        for r in self.con.execute("SELECT * FROM v_rechnung WHERE status<>'Storniert' ORDER BY datum, nr").fetchall():
            st = stufen.get(("rechnung", r["id"]))
            if not st and r["status"] != "Entwurf":
                continue
            if st and st["stufe"] == "Erledigt":
                continue
            stufe = st["stufe"] if st else "Angenommen"
            if stufe == "Angefragt":
                stufe = "Angenommen"
            if stufe == "Versendet" and (st.get("geaendert") or "") < grenze:
                continue
            n = dateien.get(("rechnung", r["id"]), 0) + (dateien.get(("angebot", r["angebot_id"]), 0) if r["angebot_id"] else 0)
            karten.append({"art": "rechnung", "id": r["id"], "nr": r["nr"], "kunde": r["kunde"], "datum": r["datum"],
                           "betrag": runde(r["netto"] + r["ust"]), "beleg_status": r["status"], "stufe": stufe,
                           "seit": (st or {}).get("geaendert") or r["datum"], "inhalt": kurz(self.positionen(r["id"])),
                           "dateien": n, "bezahlt": r["status"] == "Bezahlt",
                           "drucker": (st or {}).get("drucker") or "", "reihenfolge": (st or {}).get("reihenfolge") or 0,
                           "stunden": self.druckdauer("rechnung", r["id"])})
        return {"stufen": AUFTRAG_STUFEN, "karten": karten}

    # ---- 3.43: Anfragen von der Website ----
    ANFRAGE_STATUS = ("Neu", "Angebot", "Abgelehnt", "Erledigt")

    def anfragen(self, status=None, alle=False):
        if status:
            rows = self.con.execute("SELECT * FROM anfragen WHERE status=? ORDER BY eingang DESC", (status,))
        else:
            rows = self.con.execute("SELECT * FROM anfragen ORDER BY eingang DESC" + ("" if alle else " LIMIT 200"))
        return [dict(r) for r in rows]

    def absage_text(self, art, bid, grund="kapazitaet", eigen=""):
        """3.52: Mail-Entwurf {an, betreff, text, gruende, absender}.
        art="anfrage": Absage an den Anfragenden (Text aus der Briefvorlage „Absage einer Anfrage“, [Grund…] wird ersetzt).
        art="angebot": kurze Rückmeldung, wenn der Kunde ein Angebot abgelehnt hat."""
        e = self.einstellungen()
        ersetz = {"{FIRMA}": e.get("firma") or "", "{INHABER}": e.get("inhaber") or INHABER_NAME,
                  "{DATUM}": datum_de(dt.date.today().isoformat())}
        if art == "anfrage":
            q = self.anfrage(int(bid))
            if not q:
                raise ValueError("Die Anfrage gibt es nicht mehr.")
            an, name = (q.get("email") or "").strip(), (q.get("name") or "").strip()
            vorlage = self.con.execute("SELECT betreff, text FROM briefvorlagen WHERE name='Absage einer Anfrage'").fetchone()
            betreff = (vorlage["betreff"] if vorlage else "") or "Ihre Anfrage"
            text = vorlage["text"] if vorlage and "[Grund" in (vorlage["text"] or "") else _ABSAGE_STANDARD
            if grund == "eigen" and str(eigen or "").strip():
                satz = " ".join(str(eigen).split()).rstrip(".")
            else:
                satz = next((g[2] for g in ABSAGE_GRUENDE if g[0] == grund), ABSAGE_GRUENDE[0][2])
            text = re.sub(r"\[Grund[^\]]*\]", lambda m: satz, text, count=1)
            absender = absender_mail(e, "Brief")
        elif art == "angebot":
            a = self.angebot(int(bid))
            if not a:
                raise ValueError("Das Angebot gibt es nicht mehr.")
            k = self.kunde(a["kunde_id"]) if a["kunde_id"] else None
            an = ((k["email"] if k else "") or "").strip()
            name = ((k["ansprechpartner"] or "").strip() or k["name"]) if k else ""
            ersetz["{NR}"] = a["nr"]
            betreff = f"Angebot {a['nr']} – vielen Dank für Ihre Rückmeldung"
            text = _ANGEBOT_ABGELEHNT
            absender = absender_mail(e, "Angebot")
        else:
            raise ValueError("Unbekannte Art.")
        ersetz["{NAME}"] = name or "Damen und Herren"
        for a_, b_ in ersetz.items():
            text, betreff = text.replace(a_, b_), betreff.replace(a_, b_)
        if not name:
            text = text.replace("Guten Tag Damen und Herren,", "Sehr geehrte Damen und Herren,")
        return {"an": an, "betreff": betreff, "text": text, "absender": absender,
                "gruende": [{"key": g[0], "text": g[1]} for g in ABSAGE_GRUENDE]}

    def anfrage(self, qid):
        r = self.con.execute("SELECT * FROM anfragen WHERE id=?", (qid,)).fetchone()
        return dict(r) if r else None

    def anfrage_eintragen(self, d, datei_bytes=None):
        """Neue Anfrage aus dem Website-Formular übernehmen. Doppelte (gleiche extern_id) werden übersprungen → None."""
        ext = str(d.get("id") or "")[:40]
        if ext and self.con.execute("SELECT 1 FROM anfragen WHERE extern_id=?", (ext,)).fetchone():
            return None
        try:
            eingang = dt.datetime.fromisoformat(str(d.get("eingang"))).astimezone().replace(tzinfo=None).isoformat(timespec="seconds")
        except (ValueError, TypeError):
            eingang = dt.datetime.now().isoformat(timespec="seconds")
        t = lambda k, n: str(d.get(k) or "").strip()[:n]
        name = t("name", 100) or "(ohne Namen)"
        datei = dname = None
        groesse = 0
        if datei_bytes:
            dname = dateiname_sicher((d.get("datei") or {}).get("name") or "datei")
            ordner = self.dateien_ordner() / "anfragen"
            ordner.mkdir(parents=True, exist_ok=True)
            ziel = ordner / f"{(ext or eingang).replace(':', '-')}__{dname}"
            ziel.write_bytes(datei_bytes)
            datei, groesse = str(ziel.relative_to(self.dateien_ordner())), len(datei_bytes)
        with self.con:
            cur = self.con.execute("INSERT INTO anfragen (extern_id, eingang, name, email, wunsch, menge, material, lieferung, link, "
                                   "datei, datei_name, datei_groesse, status, geaendert) VALUES (?,?,?,?,?,?,?,?,?,?,?,?, 'Neu', ?)",
                                   (ext or None, eingang, name, t("email", 150), t("wunsch", 4000), t("menge", 50), t("material", 100),
                                    t("lieferung", 40), t("link", 300), datei, dname, groesse,
                                    dt.datetime.now().isoformat(timespec="seconds")))
        return cur.lastrowid

    def anfrage_datei_pfad(self, qid):
        q = self.anfrage(qid)
        if not q or not q["datei"]:
            return q, None
        p = (self.dateien_ordner() / q["datei"]).resolve()
        if self.dateien_ordner().resolve() not in p.parents or not p.exists():
            return q, None
        return q, p

    def anfrage_status(self, qid, status, notiz=""):
        if status not in self.ANFRAGE_STATUS:
            raise ValueError("Unbekannter Status.")
        q = self.anfrage(qid)
        if not q:
            raise ValueError("Unbekannte Anfrage.")
        notiz = " ".join(str(notiz or "").split())[:200]
        with self.con:
            self.con.execute("UPDATE anfragen SET status=?, geaendert=?, notiz=COALESCE(NULLIF(?, ''), notiz) WHERE id=?",
                             (status, dt.datetime.now().isoformat(timespec="seconds"), notiz, qid))
        return q["name"]

    def anfrage_zu_angebot(self, qid):
        """Aus einer Anfrage einen Angebots-Entwurf machen: Kunde suchen (E-Mail) oder anlegen, Datei übernehmen."""
        q = self.anfrage(qid)
        if not q:
            raise ValueError("Unbekannte Anfrage.")
        if q["angebot_id"] and self.angebot(q["angebot_id"]):
            return {"angebot_id": q["angebot_id"], "nr": self.angebot(q["angebot_id"])["nr"], "kunde_neu": False}
        kid, neu = None, False
        if q["email"]:
            r = self.con.execute("SELECT id FROM kunden WHERE lower(trim(email))=lower(trim(?)) ORDER BY id LIMIT 1", (q["email"],)).fetchone()
            kid = r[0] if r else None
        if not kid:
            kid, neu = self.speichere_kunde({"name": q["name"], "email": q["email"] or "",
                                             "notiz": f"Über das Website-Formular am {q['eingang'][:10]}"}), True
        menge = 1
        m = re.match(r"\s*(\d{1,4})", q["menge"] or "")
        if m and int(m.group(1)) > 0:
            menge = int(m.group(1))
        text = re.sub(r"\s+", " ", q["wunsch"] or "3D-Druck").strip()
        pos = [{"beschreibung": (text[:117] + "…") if len(text) > 120 else text, "material_id": None, "gramm": 0, "stunden": 0,
                "menge": menge, "preis_manuell": None, "lizenz": None, "lager_id": None}]
        aid = self.speichere_angebot({"kunde_id": kid}, pos)
        q2, p = self.anfrage_datei_pfad(qid)
        if p:
            try:
                self.auftragsdatei_speichern("angebot", aid, q["datei_name"] or p.name, p.read_bytes())
            except (OSError, ValueError):
                pass
        with self.con:
            self.con.execute("UPDATE anfragen SET status='Angebot', angebot_id=?, kunde_id=?, geaendert=? WHERE id=?",
                             (aid, kid, dt.datetime.now().isoformat(timespec="seconds"), qid))
        return {"angebot_id": aid, "nr": self.angebot(aid)["nr"], "kunde_id": kid, "kunde_neu": neu}

    def anfragen_aufraeumen(self, tage=180):
        """Anfragen ohne Auftrag nach `tage` Tagen löschen (Datenschutz); mit Angebot bleiben sie beim Angebot."""
        grenze = (dt.datetime.now() - dt.timedelta(days=tage)).isoformat(timespec="seconds")
        weg = self.con.execute("SELECT id FROM anfragen WHERE eingang<? AND status IN ('Neu','Abgelehnt','Erledigt')", (grenze,)).fetchall()
        for (qid,) in weg:
            _, p = self.anfrage_datei_pfad(qid)
            if p:
                try:
                    p.unlink()
                except OSError:
                    pass
            with self.con:
                self.con.execute("DELETE FROM anfragen WHERE id=?", (qid,))
        return len(weg)

    # ---- 3.42: Druck-Warteschlange ----
    def druckdauer(self, art, bid):
        """Geschätzte Druckzeit eines Auftrags in Stunden (Druckzeit × Menge aller Positionen, ohne Lagerware)."""
        tab, sp = ("positionen", "rechnung_id") if art == "rechnung" else ("angebot_positionen", "angebot_id")
        r = self.con.execute(f"SELECT COALESCE(SUM(stunden*menge),0) FROM {tab} WHERE {sp}=? AND lager_id IS NULL", (bid,)).fetchone()
        return runde(r[0] or 0, 2)

    def _stufe_sicher(self, art, bid):
        """Sorgt dafür, dass es für die Karte eine Zeile gibt (mit der Stufe, die sie auf der Tafel gerade hat)."""
        if self.con.execute("SELECT 1 FROM auftragsstufen WHERE art=? AND beleg_id=?", (art, bid)).fetchone():
            return
        karte = next((k for k in self.auftragstafel()["karten"] if k["art"] == art and k["id"] == bid), None)
        self._stufe_setzen(art, bid, karte["stufe"] if karte else "Angenommen")

    def auftrag_drucker(self, art, bid, drucker):
        if art not in ("angebot", "rechnung"):
            raise ValueError("Unbekannte Belegart.")
        b = self.angebot(bid) if art == "angebot" else self.rechnung(bid)
        if not b:
            raise ValueError("Unbekannter Beleg.")
        drucker = str(drucker or "").strip()[:60]
        with self.con:
            self._stufe_sicher(art, bid)
            if drucker:
                n = self.con.execute("SELECT COALESCE(MAX(reihenfolge),0)+1 FROM auftragsstufen WHERE drucker=?", (drucker,)).fetchone()[0]
                alt = self.con.execute("SELECT drucker FROM auftragsstufen WHERE art=? AND beleg_id=?", (art, bid)).fetchone()[0]
                if alt != drucker:
                    self.con.execute("UPDATE auftragsstufen SET drucker=?, reihenfolge=? WHERE art=? AND beleg_id=?", (drucker, n, art, bid))
            else:
                self.con.execute("UPDATE auftragsstufen SET drucker=NULL, reihenfolge=NULL WHERE art=? AND beleg_id=?", (art, bid))
        return b["nr"]

    def auftrag_verschieben(self, art, bid, richtung):
        """In der Warteschlange eines Druckers eine Stelle nach vorn (−1) oder hinten (+1)."""
        q = self.warteschlange([])
        for d in q["drucker"]:
            liste = [k for k in d["karten"] if k["stufe"] == "Angenommen"]
            for i, k in enumerate(liste):
                if k["art"] == art and k["id"] == bid:
                    j = i + (-1 if int(richtung) < 0 else 1)
                    if not 0 <= j < len(liste):
                        return k["nr"]
                    liste[i], liste[j] = liste[j], liste[i]
                    with self.con:
                        for n, x in enumerate(liste, 1):
                            self.con.execute("UPDATE auftragsstufen SET reihenfolge=? WHERE art=? AND beleg_id=?", (n, x["art"], x["id"]))
                    return k["nr"]
        raise ValueError("Der Auftrag steht in keiner Warteschlange.")

    def warteschlange(self, live=None):
        """Je Drucker: was gerade läuft und was als Nächstes kommt, mit geschätzter Fertigzeit.
        live: Druckerzustände vom Server (Name, Status, Restzeit, zugeordneter Auftrag)."""
        jetzt = dt.datetime.now()
        karten = [k for k in self.auftragstafel()["karten"] if k["stufe"] in WARTESCHLANGE_STUFEN]
        namen = [d.get("name") for d in (live or []) if d.get("name")]
        for k in karten:
            if k["drucker"] and k["drucker"] not in namen:
                namen.append(k["drucker"])
        ergebnis = []
        for name in namen:
            d = next((x for x in (live or []) if x.get("name") == name), {})
            laeuft = d.get("status") in ("RUNNING", "PREPARE", "PAUSE", "SLICING")
            rest = d.get("rest_min") if laeuft else None
            liste = sorted([k for k in karten if k["drucker"] == name],
                           key=lambda k: (0 if k["stufe"] == "Im Druck" else 1, k["reihenfolge"] or 9999, k["datum"], k["nr"]))
            t = jetzt + dt.timedelta(minutes=rest or 0)
            aktuell_vergeben = False
            aus = []
            for k in liste:
                k = dict(k)
                label = f"{'Rechnung' if k['art'] == 'rechnung' else 'Angebot'} {k['nr']}"
                if k["stufe"] == "Im Druck" and laeuft and not aktuell_vergeben and (d.get("auftrag") in ("", None, label)):
                    k["fertig"] = (jetzt + dt.timedelta(minutes=rest or 0)).isoformat(timespec="minutes")
                    k["laeuft"] = True
                    aktuell_vergeben = True
                else:
                    t = t + dt.timedelta(hours=k["stunden"] or 0)
                    k["fertig"] = t.isoformat(timespec="minutes") if k["stunden"] else ""
                    k["laeuft"] = False
                aus.append(k)
            ergebnis.append({"name": name, "laeuft": laeuft, "rest_min": rest, "datei": d.get("datei") or "",
                             "frei_ab": t.isoformat(timespec="minutes"), "karten": aus,
                             "stunden": runde(sum(k["stunden"] or 0 for k in aus if not k.get("laeuft")), 2)})
        ohne = [k for k in karten if not k["drucker"]]
        return {"drucker": ergebnis, "ohne": ohne}

    # ---- 3.42: Auswertung ----
    def auswertung(self, jahr=None):
        jahr = str(jahr or dt.date.today().year)
        q = lambda sql, *a: self.con.execute(sql, a).fetchall()
        ware = (f"p.beschreibung NOT LIKE '{VERSAND_PRAEFIX}%'")
        gueltig = "r.status IN ('Versendet','Bezahlt') AND substr(r.datum,1,4)=?"
        # Umsatz je Monat (Rechnungsdatum, netto ohne Versand) – dieses und letztes Jahr
        monate = {j: [0.0] * 12 for j in (jahr, str(int(jahr) - 1))}
        for j in monate:
            for z in q(f"SELECT CAST(substr(r.datum,6,2) AS INTEGER) AS m, SUM(p.preis*p.menge) AS u FROM positionen p "
                       f"JOIN rechnungen r ON r.id=p.rechnung_id WHERE {gueltig} AND {ware} GROUP BY m", j):
                monate[j][z["m"] - 1] = runde(z["u"] or 0)
        anzahl = q(f"SELECT COUNT(*) FROM rechnungen r WHERE {gueltig}", jahr)[0][0]
        kunden = [dict(name=z["name"], umsatz=runde(z["u"] or 0), auftraege=z["n"]) for z in q(
            f"SELECT k.name, SUM(p.preis*p.menge) AS u, COUNT(DISTINCT r.id) AS n FROM positionen p JOIN rechnungen r ON r.id=p.rechnung_id "
            f"JOIN kunden k ON k.id=r.kunde_id WHERE {gueltig} AND {ware} GROUP BY k.id ORDER BY u DESC LIMIT 10", jahr)]
        material = [dict(name=f"{z['bezeichnung']}", gramm=runde(z["g"] or 0, 0), umsatz=runde(z["u"] or 0)) for z in q(
            f"SELECT m.bezeichnung, SUM(p.gramm*p.menge) AS g, SUM(p.preis*p.menge) AS u FROM positionen p "
            f"JOIN rechnungen r ON r.id=p.rechnung_id JOIN material m ON m.id=p.material_id "
            f"WHERE {gueltig} AND p.material_id IS NOT NULL GROUP BY m.id ORDER BY g DESC LIMIT 10", jahr)]
        # Gewinn je Drucker: Rechnungen mit Drucker aus der Warteschlange; Rohgewinn = Ware − Materialkosten
        preis_g = self._material_preis_g()
        drucker = {}
        for z in q(f"SELECT r.id, COALESCE(s.drucker,'') AS drucker FROM rechnungen r LEFT JOIN auftragsstufen s "
                   f"ON s.art='rechnung' AND s.beleg_id=r.id WHERE {gueltig}", jahr):
            name = z["drucker"] or "ohne Zuordnung"
            e = drucker.setdefault(name, {"name": name, "umsatz": 0.0, "material": 0.0, "stunden": 0.0, "auftraege": 0})
            e["auftraege"] += 1
            for p in self.positionen(z["id"]):
                if str(p["beschreibung"]).startswith(VERSAND_PRAEFIX):
                    continue
                e["umsatz"] += p["preis"] * p["menge"]
                if p["material_id"]:
                    e["material"] += (p["gramm"] or 0) * p["menge"] * preis_g.get(p["material_id"], 0)
                if not (p["lager_id"] if "lager_id" in p.keys() else None):
                    e["stunden"] += (p["stunden"] or 0) * p["menge"]
        for e in drucker.values():
            e.update(umsatz=runde(e["umsatz"]), material=runde(e["material"]), stunden=runde(e["stunden"], 1),
                     gewinn=runde(e["umsatz"] - e["material"]))
        summe = runde(sum(monate[jahr]))
        return {"jahr": jahr, "monate": monate[jahr], "monate_vorjahr": monate[str(int(jahr) - 1)], "umsatz": summe,
                "auftraege": anzahl, "schnitt": runde(summe / anzahl) if anzahl else 0, "kunden": kunden, "material": material,
                "drucker": sorted(drucker.values(), key=lambda e: -e["gewinn"])}

    # ---- Nachbestellen: alter Beleg -> neues Angebot ----
    def als_angebot_kopieren(self, art, bid):
        if art == "rechnung":
            b, rows = self.rechnung(bid), self.positionen(bid)
            wort = "Rechnung"
        elif art == "angebot":
            b, rows = self.angebot(bid), self.angebot_positionen(bid)
            wort = "Angebot"
        else:
            raise ValueError("Unbekannte Belegart.")
        if not b:
            raise ValueError("Unbekannter Beleg.")
        kunde = self.kunde(b["kunde_id"])
        if kunde and "anonymisiert" in kunde.keys() and kunde["anonymisiert"]:
            raise ValueError("Der Kunde wurde anonymisiert – dafür kann kein neues Angebot erstellt werden.")
        pos = []
        for p in rows:
            lid = p["lager_id"] if "lager_id" in p.keys() else None
            manuell = p["preis_manuell"]
            # Preise aus Material und Druckzeit neu berechnen (aktuelle Preise), feste Preise und Versand bleiben
            pos.append(dict(beschreibung=p["beschreibung"], material_id=p["material_id"], gramm=p["gramm"], stunden=p["stunden"],
                            menge=p["menge"], preis_manuell=manuell, lizenz=p["lizenz"], lager_id=lid))
        notiz = f"Nachbestellung zu {wort} {b['nr']} vom {datum_de(b['datum'])}."
        return self.speichere_angebot({"kunde_id": b["kunde_id"], "notiz": notiz,
                                       "widerruf": (b["widerruf"] if art == "angebot" and "widerruf" in b.keys() else None),
                                       "materialhinweis": b["materialhinweis"] if "materialhinweis" in b.keys()
                                       and b["materialhinweis"] is not None else 1,
                                       "mindestpreis": b["mindestpreis"] if "mindestpreis" in b.keys()
                                       and b["mindestpreis"] is not None else 1,
                                       "rabatt": b["rabatt"] if "rabatt" in b.keys() else ""}, pos)

    # ---- Dateien je Auftrag (Fotos, Druckdateien) ----
    def dateien_ordner(self):
        return self.pfad.parent / "Auftragsdateien"

    def auftragsdateien(self, art, bid):
        if art not in ("angebot", "rechnung"):
            raise ValueError("Unbekannte Belegart.")
        arten = [(art, bid)]
        if art == "rechnung":
            r = self.rechnung(bid)
            if r and r["angebot_id"]:
                arten.append(("angebot", r["angebot_id"]))
        else:
            a = self.angebot(bid)
            if a and a["rechnung_id"]:
                arten.append(("rechnung", a["rechnung_id"]))
        bed = " OR ".join("(art=? AND beleg_id=?)" for _ in arten)
        werte = [v for t in arten for v in t]
        return [dict(r) for r in self.con.execute(f"SELECT * FROM auftragsdateien WHERE {bed} ORDER BY hochgeladen DESC, id DESC", werte)]

    def auftragsdatei_website(self, fid, an, titel="", material=""):
        """3.50: Foto für die Galerie auf der Website freigeben (an=True) oder zurücknehmen."""
        f = self.auftragsdatei(int(fid))
        if not f:
            raise ValueError("Datei nicht gefunden.")
        if an:
            if str(f["name"]).lower().rsplit(".", 1)[-1] not in ("jpg", "jpeg", "png", "webp"):
                raise ValueError("Auf die Website können nur Fotos (JPG, PNG, WebP).")
            titel = " ".join(str(titel or "").split())[:80]
            if not titel:
                raise ValueError("Bitte einen kurzen Titel angeben, z. B. „Ersatz-Halter für eine Gardinenstange“.")
            material = " ".join(str(material or "").split())[:60]
            with self.con:
                self.con.execute("UPDATE auftragsdateien SET website=1, website_titel=?, website_material=? WHERE id=?", (titel, material, f["id"]))
        else:
            with self.con:
                self.con.execute("UPDATE auftragsdateien SET website=0 WHERE id=?", (f["id"],))
        return self.auftragsdatei(f["id"])

    def website_fotos(self):
        """3.50: alle für die Website freigegebenen Fotos (neueste zuerst)."""
        return [dict(r) for r in self.con.execute(
            "SELECT d.*, CASE d.art WHEN 'rechnung' THEN (SELECT nr FROM rechnungen WHERE id=d.beleg_id) "
            "ELSE (SELECT nr FROM angebote WHERE id=d.beleg_id) END AS beleg_nr "
            "FROM auftragsdateien d WHERE d.website=1 ORDER BY d.hochgeladen DESC, d.id DESC")]

    def auftragsdatei(self, fid):
        r = self.con.execute("SELECT * FROM auftragsdateien WHERE id=?", (fid,)).fetchone()
        return dict(r) if r else None

    def auftragsdatei_speichern(self, art, bid, name, daten: bytes, typ=""):
        if art not in ("angebot", "rechnung"):
            raise ValueError("Unbekannte Belegart.")
        b = self.angebot(bid) if art == "angebot" else self.rechnung(bid)
        if not b:
            raise ValueError("Unbekannter Beleg.")
        if not daten:
            raise ValueError("Die Datei ist leer.")
        daten, neu_name = bild_verkleinern(daten, name)
        if neu_name != name:
            name, typ = neu_name, "image/jpeg"
        sicher = dateiname_sicher(name)
        ordner = self.dateien_ordner() / f"{art}-{bid}"
        ordner.mkdir(parents=True, exist_ok=True)
        ziel, i = ordner / sicher, 1
        while ziel.exists():
            stamm, punkt, endung = sicher.rpartition(".")
            ziel = ordner / (f"{stamm}_{i}.{endung}" if punkt else f"{sicher}_{i}")
            i += 1
        tmp = ziel.with_name(ziel.name + ".tmp")
        tmp.write_bytes(daten)
        tmp.replace(ziel)
        rel = str(ziel.relative_to(self.dateien_ordner()))
        with self.con:
            cur = self.con.execute("INSERT INTO auftragsdateien (art, beleg_id, datei, name, typ, groesse, hochgeladen, hochgeladen_von) "
                                   "VALUES (?,?,?,?,?,?,?,?)", (art, bid, rel, ziel.name, typ or "", len(daten),
                                                                dt.datetime.now().isoformat(timespec="seconds"), self.benutzer))
        return {"id": cur.lastrowid, "name": ziel.name, "nr": b["nr"]}

    def auftragsfoto(self, art, bid):
        """3.47: neuestes Foto (JPG/PNG/WebP) zu einem Auftrag – (Eintrag, Pfad) oder (None, None)."""
        for f in self.auftragsdateien(art, bid):
            if str(f.get("name") or "").lower().rsplit(".", 1)[-1] in ("jpg", "jpeg", "png", "webp"):
                f2, p = self.auftragsdatei_pfad(f["id"])
                if p and p.exists():
                    return f2, p
        return None, None

    def auftragsdatei_pfad(self, fid):
        f = self.auftragsdatei(fid)
        if not f:
            return None, None
        p = (self.dateien_ordner() / f["datei"]).resolve()
        if self.dateien_ordner().resolve() not in p.parents:
            return f, None
        return f, p

    def auftragsdatei_loeschen(self, fid):
        f, p = self.auftragsdatei_pfad(fid)
        if not f:
            raise ValueError("Unbekannte Datei.")
        with self.con:
            self.con.execute("DELETE FROM auftragsdateien WHERE id=?", (fid,))
        if p and p.exists():
            try:
                p.unlink()
            except OSError:
                pass
        return f["name"]

    def _auftragsdateien_von_kunde_loeschen(self, kid):
        """Datenschutz: Fotos und Druckdateien eines Kunden mit entfernen."""
        ids = [r[0] for r in self.con.execute(
            "SELECT id FROM auftragsdateien WHERE (art='rechnung' AND beleg_id IN (SELECT id FROM rechnungen WHERE kunde_id=?)) "
            "OR (art='angebot' AND beleg_id IN (SELECT id FROM angebote WHERE kunde_id=?))", (kid, kid))]
        for fid in ids:
            self.auftragsdatei_loeschen(fid)
        return len(ids)

    # ---- Lager für fertige Artikel ----
    def lagerartikel(self, alle=False):
        rows = self.con.execute(f"""
            SELECT l.*, m.bezeichnung AS mat_bez, m.matnr,
              COALESCE((SELECT SUM(b.menge) FROM lagerbuchungen b WHERE b.artikel_id=l.id),0)
              - COALESCE((SELECT SUM(p.menge) FROM positionen p JOIN rechnungen r ON r.id=p.rechnung_id
                          WHERE p.lager_id=l.id AND r.status<>'Storniert'),0) AS bestand,
              COALESCE((SELECT SUM(p.menge) FROM positionen p JOIN rechnungen r ON r.id=p.rechnung_id
                        WHERE p.lager_id=l.id AND r.status='Entwurf'),0) AS reserviert,
              COALESCE((SELECT SUM(p.menge) FROM positionen p JOIN rechnungen r ON r.id=p.rechnung_id
                        WHERE p.lager_id=l.id AND r.status IN ('Versendet','Bezahlt')),0) AS verkauft
            FROM lagerartikel l LEFT JOIN material m ON m.id=l.material_id
            {'' if alle else 'WHERE l.aktiv=1'} ORDER BY l.artnr""").fetchall()
        return [dict(r) for r in rows]

    def lagerartikel_eins(self, lid):
        return next((a for a in self.lagerartikel(alle=True) if a["id"] == int(lid)), None)

    def naechste_artnr(self):
        nrs = [r[0] for r in self.con.execute("SELECT artnr FROM lagerartikel")]
        n = max([int(m.group(1)) for x in nrs if (m := re.fullmatch(r"L(\d+)", x or ""))] or [0]) + 1
        return f"L{n:03d}"

    def speichere_lagerartikel(self, d, lid=None):
        bez = (d.get("bezeichnung") or "").strip()
        if not bez:
            raise ValueError("Bitte eine Bezeichnung eingeben.")
        artnr = (d.get("artnr") or "").strip() or self.naechste_artnr()
        mid = d.get("material_id") or None
        if mid and not self.material(mid):
            raise ValueError("Unbekanntes Material.")
        werte = (artnr, bez, runde(zahl(d.get("preis"), 0)), zahl(d.get("mindestbestand"), 0), mid, zahl(d.get("gramm"), 0),
                 zahl(d.get("stunden"), 0), (d.get("notiz") or "").strip(), 1 if d.get("aktiv", True) else 0)
        try:
            with self.con:
                if lid:
                    self.con.execute("UPDATE lagerartikel SET artnr=?, bezeichnung=?, preis=?, mindestbestand=?, material_id=?, gramm=?, "
                                     "stunden=?, notiz=?, aktiv=? WHERE id=?", werte + (lid,))
                    return lid
                return self.con.execute("INSERT INTO lagerartikel (artnr, bezeichnung, preis, mindestbestand, material_id, gramm, "
                                        "stunden, notiz, aktiv) VALUES (?,?,?,?,?,?,?,?,?)", werte).lastrowid
        except sqlite3.IntegrityError:
            raise ValueError(f"Die Artikel-Nr. {artnr} gibt es schon.")

    def loesche_lagerartikel(self, lid):
        n = self.con.execute("SELECT COUNT(*) FROM positionen WHERE lager_id=?", (lid,)).fetchone()[0]
        n += self.con.execute("SELECT COUNT(*) FROM angebot_positionen WHERE lager_id=?", (lid,)).fetchone()[0]
        n += self.con.execute("SELECT COUNT(*) FROM lagerbuchungen WHERE artikel_id=?", (lid,)).fetchone()[0]
        with self.con:
            if n:
                self.con.execute("UPDATE lagerartikel SET aktiv=0 WHERE id=?", (lid,))
                return "ausgeblendet"
            self.con.execute("DELETE FROM lagerartikel WHERE id=?", (lid,))
        return "gelöscht"

    def lagerbuchungen(self, lid):
        return [dict(r) for r in self.con.execute("SELECT * FROM lagerbuchungen WHERE artikel_id=? ORDER BY datum DESC, id DESC", (lid,))]

    def lager_zugang(self, lid, d):
        """Auf Vorrat gedruckt: Bestand erhöhen und auf Wunsch das Filament als Verbrauch buchen."""
        a = self.lagerartikel_eins(lid)
        if not a:
            raise ValueError("Unbekannter Artikel.")
        menge = zahl(d.get("menge"))
        if menge <= 0:
            raise ValueError("Bitte die Stückzahl angeben.")
        datum = datum_iso(d.get("datum")) or dt.date.today().isoformat()
        with self.con:
            self.con.execute("INSERT INTO lagerbuchungen (artikel_id, datum, menge, grund, notiz, erfasst_von, erfasst) "
                             "VALUES (?,?,?,?,?,?,?)", (lid, datum, menge, "Gedruckt", (d.get("notiz") or "").strip(),
                                                        self.benutzer, dt.datetime.now().isoformat(timespec="seconds")))
        if d.get("material_buchen", True) and a["material_id"] and a["gramm"]:
            self.materialbuchung(a["material_id"], {"datum": datum, "gramm": a["gramm"] * menge,
                                                    "grund": "Lager (auf Vorrat gedruckt)",
                                                    "notiz": f"{zahl_de(menge, 0)} × {a['bezeichnung']} ({a['artnr']})"})
        return menge

    def lager_korrektur(self, lid, ist):
        a = self.lagerartikel_eins(lid)
        if not a:
            raise ValueError("Unbekannter Artikel.")
        diff = zahl(ist) - a["bestand"]
        if abs(diff) < 1e-9:
            return 0
        with self.con:
            self.con.execute("INSERT INTO lagerbuchungen (artikel_id, datum, menge, grund, notiz, erfasst_von, erfasst) "
                             "VALUES (?,?,?,?,?,?,?)", (lid, dt.date.today().isoformat(), diff, "Inventur", "",
                                                        self.benutzer, dt.datetime.now().isoformat(timespec="seconds")))
        return diff

    # ---- Wartung der Drucker ----
    def _drucker_namen(self):
        try:
            import drucker as _dr
            namen = [c.get("name") for c in _dr.lade(self.pfad.parent) if c.get("name")]
        except Exception:
            namen = []
        namen += [r[0] for r in self.con.execute("SELECT DISTINCT drucker FROM wartung WHERE aktiv=1")]
        namen += [r[0] for r in self.con.execute("SELECT drucker FROM druckerstunden")]
        eindeutig = list(dict.fromkeys(n for n in namen if n))
        return eindeutig or ["Drucker"]

    def _live_stunden(self):
        p = self.pfad.parent / "drucker_stunden.json"
        try:
            daten = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}
        return {v.get("name"): float(v.get("sekunden") or 0) / 3600 for v in daten.values() if isinstance(v, dict)}

    def druckerstunden(self, name):
        live = self._live_stunden()
        r = self.con.execute("SELECT * FROM druckerstunden WHERE drucker=?", (name,)).fetchone()
        l = live.get(name, 0.0)
        if not r:
            return round(l, 1), name in live
        return round(max(0.0, r["basis"] + (l - r["live_bei_basis"])), 1), name in live

    def druckerstunden_setzen(self, name, stunden):
        name = (name or "").strip()
        if not name:
            raise ValueError("Bitte den Drucker angeben.")
        stunden = zahl(stunden)
        if stunden < 0:
            raise ValueError("Die Stunden können nicht negativ sein.")
        alt, _ = self.druckerstunden(name)
        l = self._live_stunden().get(name, 0.0)
        with self.con:
            self.con.execute("INSERT INTO druckerstunden (drucker, basis, live_bei_basis, geaendert) VALUES (?,?,?,?) "
                             "ON CONFLICT(drucker) DO UPDATE SET basis=excluded.basis, live_bei_basis=excluded.live_bei_basis, "
                             "geaendert=excluded.geaendert", (name, stunden, l, dt.datetime.now().isoformat(timespec="seconds")))
            # Erledigt-Stände mitverschieben, damit sich die Fälligkeit nicht sprunghaft ändert
            self.con.execute("UPDATE wartung SET zuletzt_stunden = MAX(0, zuletzt_stunden + ?) WHERE drucker=?", (stunden - alt, name))
        return alt

    def wartung_uebersicht(self):
        heute = dt.date.today()
        erg, faellig_gesamt = [], 0
        for name in self._drucker_namen():
            std, live = self.druckerstunden(name)
            if not self.con.execute("SELECT 1 FROM wartung WHERE drucker=?", (name,)).fetchone():
                with self.con:
                    for aufgabe, h, tage, hinweis in WARTUNG_STANDARD:
                        self.con.execute("INSERT INTO wartung (drucker, aufgabe, intervall_stunden, intervall_tage, zuletzt_stunden, "
                                         "zuletzt_datum, hinweis) VALUES (?,?,?,?,?,?,?)",
                                         (name, aufgabe, h, tage, std, heute.isoformat(), hinweis))
            aufgaben = []
            for w in self.con.execute("SELECT * FROM wartung WHERE drucker=? AND aktiv=1 ORDER BY id", (name,)):
                w = dict(w)
                seit_h = round(max(0.0, std - (w["zuletzt_stunden"] or 0)), 1)
                seit_t = (heute - dt.date.fromisoformat(w["zuletzt_datum"])).days if w["zuletzt_datum"] else None
                anteile = []
                if w["intervall_stunden"]:
                    anteile.append(seit_h / w["intervall_stunden"])
                if w["intervall_tage"] and seit_t is not None:
                    anteile.append(seit_t / w["intervall_tage"])
                anteil = max(anteile) if anteile else 0
                w.update(seit_stunden=seit_h, seit_tagen=seit_t, anteil=round(anteil, 2), faellig=anteil >= 1,
                         bald=0.85 <= anteil < 1)
                faellig_gesamt += anteil >= 1
                aufgaben.append(w)
            erg.append({"drucker": name, "stunden": std, "live": live, "aufgaben": aufgaben})
        return {"drucker": erg, "faellig": faellig_gesamt}

    def wartung_erledigt(self, wid):
        w = self.con.execute("SELECT * FROM wartung WHERE id=?", (wid,)).fetchone()
        if not w:
            raise ValueError("Unbekannte Wartungsaufgabe.")
        std, _ = self.druckerstunden(w["drucker"])
        with self.con:
            self.con.execute("UPDATE wartung SET zuletzt_stunden=?, zuletzt_datum=? WHERE id=?",
                             (std, dt.date.today().isoformat(), wid))
        return f"{w['drucker']}: {w['aufgabe']}"

    def speichere_wartung(self, d, wid=None):
        aufgabe = (d.get("aufgabe") or "").strip()
        name = (d.get("drucker") or "").strip()
        if not aufgabe or not name:
            raise ValueError("Bitte Drucker und Aufgabe angeben.")
        h = zahl(d.get("intervall_stunden"), 0) or None
        t = int(zahl(d.get("intervall_tage"), 0)) or None
        if not h and not t:
            raise ValueError("Bitte ein Intervall in Druckstunden oder Tagen angeben.")
        with self.con:
            if wid:
                self.con.execute("UPDATE wartung SET drucker=?, aufgabe=?, intervall_stunden=?, intervall_tage=?, hinweis=? WHERE id=?",
                                 (name, aufgabe, h, t, (d.get("hinweis") or "").strip() or None, wid))
                return wid
            std, _ = self.druckerstunden(name)
            return self.con.execute("INSERT INTO wartung (drucker, aufgabe, intervall_stunden, intervall_tage, zuletzt_stunden, "
                                    "zuletzt_datum, hinweis) VALUES (?,?,?,?,?,?,?)",
                                    (name, aufgabe, h, t, std, dt.date.today().isoformat(),
                                     (d.get("hinweis") or "").strip() or None)).lastrowid

    def loesche_wartung(self, wid):
        with self.con:
            self.con.execute("UPDATE wartung SET aktiv=0 WHERE id=?", (wid,))

    # ---- 3.28: Fahrtenbuch ----
    def km_satz(self):
        s = zahl(self.einstellungen().get("km_satz"), KM_SATZ_STANDARD)
        return s if 0 < s < 5 else KM_SATZ_STANDARD

    def fahrtziele(self, alle=False):
        if not self.con.execute("SELECT 1 FROM fahrtziele LIMIT 1").fetchone():
            with self.con:
                for name, adr, km, zweck in FAHRT_STANDARD_ZIELE:
                    self.con.execute("INSERT INTO fahrtziele (name, adresse, km, zweck) VALUES (?,?,?,?)", (name, adr, km, zweck))
        sql = "SELECT * FROM fahrtziele" + ("" if alle else " WHERE aktiv=1") + " ORDER BY name COLLATE NOCASE"
        return [dict(r) for r in self.con.execute(sql)]

    def speichere_fahrtziel(self, d, zid=None):
        name = (d.get("name") or "").strip()
        if not name:
            raise ValueError("Bitte einen Namen für das Ziel eingeben (z. B. „Postfiliale Musterstadt“).")
        km = zahl(d.get("km"), 0)
        if km < 0 or km > 2000:
            raise ValueError("Die Entfernung passt nicht.")
        zweck = d.get("zweck") or "Sonstiges geschäftlich"
        if zweck not in FAHRT_ZWECKE:
            raise ValueError("Bitte einen Zweck wählen.")
        w = (name, (d.get("adresse") or "").strip(), runde(km, 1), zweck)
        with self.con:
            if zid:
                self.con.execute("UPDATE fahrtziele SET name=?, adresse=?, km=?, zweck=?, aktiv=1 WHERE id=?", w + (zid,))
                return zid
            return self.con.execute("INSERT INTO fahrtziele (name, adresse, km, zweck) VALUES (?,?,?,?)", w).lastrowid

    def loesche_fahrtziel(self, zid):
        with self.con:
            self.con.execute("UPDATE fahrtziele SET aktiv=0 WHERE id=?", (zid,))

    def fahrten(self, jahr=None):
        sql = ("SELECT f.*, k.name AS kunde, k.kdnr, CASE f.art WHEN 'rechnung' THEN (SELECT nr FROM rechnungen WHERE id=f.beleg_id) "
               "WHEN 'angebot' THEN (SELECT nr FROM angebote WHERE id=f.beleg_id) END AS beleg_nr "
               "FROM fahrten f LEFT JOIN kunden k ON k.id=f.kunde_id")
        a = []
        if jahr and str(jahr) != "Alle":
            sql += " WHERE substr(f.datum,1,4)=?"
            a.append(str(jahr))
        rows = [dict(r) for r in self.con.execute(sql + " ORDER BY f.datum DESC, f.id DESC", a)]
        for r in rows:
            r["betrag"] = runde(r["km"] * r["satz"])
        return rows

    def fahrt(self, fid):
        r = self.con.execute("SELECT * FROM fahrten WHERE id=?", (fid,)).fetchone()
        if not r:
            raise ValueError("Fahrt nicht gefunden.")
        return dict(r)

    def fahrt_kunde_info(self, kid):
        """Ziel und gemerkte Entfernung für eine Fahrt zum Kunden."""
        k = self.con.execute("SELECT * FROM kunden WHERE id=?", (kid,)).fetchone()
        if not k:
            raise ValueError("Kunde nicht gefunden.")
        ort = ", ".join(t for t in (k["strasse"], " ".join(t for t in (k["plz"], k["ort"]) if t)) if t)
        return {"ziel": f"{k['name']}" + (f", {ort}" if ort else ""), "km": k["entfernung_km"] or 0}

    def speichere_fahrt(self, d, fid=None):
        datum = datum_iso(d.get("datum"))
        if not datum:
            raise ValueError("Bitte ein Datum eingeben.")
        if datum > dt.date.today().isoformat():
            raise ValueError("Fahrten bitte erst nach der Fahrt eintragen (Datum liegt in der Zukunft).")
        zweck = d.get("zweck")
        if zweck not in FAHRT_ZWECKE:
            raise ValueError("Bitte einen Zweck wählen.")
        km_e = zahl(d.get("km_einfach"), 0)
        if not 0 < km_e <= 2000:
            raise ValueError("Bitte die Entfernung in km eingeben (einfache Strecke).")
        hz = 1 if d.get("hin_zurueck", True) not in (False, 0, "0", "nein") else 0
        km = runde(km_e * (2 if hz else 1), 1)
        kid = int(d["kunde_id"]) if d.get("kunde_id") else None
        ziel = (d.get("ziel") or "").strip()
        if kid and not ziel:
            ziel = self.fahrt_kunde_info(kid)["ziel"]
        if not ziel:
            raise ValueError("Bitte das Ziel eingeben.")
        art = d.get("art") if d.get("art") in ("rechnung", "angebot") else None
        bid = int(d["beleg_id"]) if art and d.get("beleg_id") else None
        zid = int(d["ziel_id"]) if d.get("ziel_id") else None
        alt = self.fahrt(fid) if fid else None
        satz = alt["satz"] if alt else self.km_satz()
        w = (datum, ziel, zweck, runde(km_e, 1), hz, km, satz, kid, art, bid, zid, (d.get("notiz") or "").strip() or None)
        with self.con:
            if fid:
                self.con.execute("UPDATE fahrten SET datum=?, ziel=?, zweck=?, km_einfach=?, hin_zurueck=?, km=?, satz=?, kunde_id=?, "
                                 "art=?, beleg_id=?, ziel_id=?, notiz=? WHERE id=?", w + (fid,))
            else:
                fid = self.con.execute("INSERT INTO fahrten (datum, ziel, zweck, km_einfach, hin_zurueck, km, satz, kunde_id, art, "
                                       "beleg_id, ziel_id, notiz, erfasst_von, erfasst) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                                       w + (self.benutzer, dt.datetime.now().isoformat(timespec="seconds"))).lastrowid
            if kid:      # Entfernung beim Kunden merken
                self.con.execute("UPDATE kunden SET entfernung_km=? WHERE id=?", (runde(km_e, 1), kid))
            if zid and d.get("ziel_km_merken", True):
                self.con.execute("UPDATE fahrtziele SET km=? WHERE id=? AND (km IS NULL OR km=0)", (runde(km_e, 1), zid))
            self._fahrtkosten_buchen(datum[:7])
            if alt and alt["datum"][:7] != datum[:7]:
                self._fahrtkosten_buchen(alt["datum"][:7])
        return fid

    def loesche_fahrt(self, fid):
        f = self.fahrt(fid)
        with self.con:
            self.con.execute("DELETE FROM fahrten WHERE id=?", (fid,))
            self._fahrtkosten_buchen(f["datum"][:7])
        return f"{datum_de(f['datum'])} {f['ziel']}"

    def _fahrtkosten_buchen(self, monat):
        """Hält je Monat genau eine Ausgabe „Fahrtkosten“ aktuell (Summe km × Satz) – läuft innerhalb der Transaktion."""
        q = f"fahrtenbuch:{monat}"
        r = self.con.execute("SELECT COUNT(*) AS n, SUM(km) AS km, SUM(km*satz) AS betrag, MAX(datum) AS bis FROM fahrten "
                             "WHERE substr(datum,1,7)=?", (monat,)).fetchone()
        alt = self.con.execute("SELECT id FROM ausgaben WHERE quelle=?", (q,)).fetchone()
        betrag = runde(r["betrag"] or 0)
        if betrag <= 0:
            if alt:
                self.con.execute("DELETE FROM ausgaben WHERE id=?", (alt["id"],))
            return
        j, m = monat.split("-")
        text = (f"Fahrtenbuch {m}/{j}: {r['n']} Fahrt{'en' if r['n'] != 1 else ''}, {zahl_de(r['km'], 1)} km "
                f"(privater Pkw, km-Pauschale)")
        w = (r["bis"], "Fahrtenbuch", text, "Fahrtkosten", betrag, 0, f"FB-{monat}", "Sonstiges")
        if alt:
            self.con.execute("UPDATE ausgaben SET datum=?, lieferant=?, beschreibung=?, kategorie=?, betrag=?, vorsteuer=?, belegnr=?, "
                             "zahlungsart=? WHERE id=?", w + (alt["id"],))
        else:
            self.con.execute("INSERT INTO ausgaben (datum, lieferant, beschreibung, kategorie, betrag, vorsteuer, belegnr, zahlungsart, "
                             "quelle, erstellt_von, erstellt) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                             w + (q, self.benutzer, dt.datetime.now().isoformat(timespec="seconds")))

    def fahrt_vorschlaege(self):
        """Tage der letzten 30 Tage, an denen Sendungsnummern eingetragen wurden, aber keine Fahrt zur Paketabgabe steht."""
        seit = (dt.date.today() - dt.timedelta(days=30)).isoformat()
        tage = {}
        for s in self.con.execute("SELECT s.geaendert, s.dienst, r.nr FROM sendungen s JOIN rechnungen r ON r.id=s.rechnung_id "
                                  "WHERE COALESCE(s.sendungsnummer,'')<>'' AND substr(s.geaendert,1,10)>=? ORDER BY s.geaendert",
                                  (seit,)):
            t = tage.setdefault(s["geaendert"][:10], {"datum": s["geaendert"][:10], "pakete": [], "dienste": set()})
            t["pakete"].append(s["nr"])
            t["dienste"].add(s["dienst"])
        erg = []
        for datum, t in sorted(tage.items(), reverse=True):
            if self.con.execute("SELECT 1 FROM fahrten WHERE datum=? AND zweck='Paketabgabe'", (datum,)).fetchone():
                continue
            if self.con.execute("SELECT 1 FROM fahrten_ignoriert WHERE datum=?", (datum,)).fetchone():
                continue
            erg.append({"datum": datum, "pakete": t["pakete"], "dienste": sorted(t["dienste"])})
        return erg

    def fahrt_vorschlag_ignorieren(self, datum):
        datum = datum_iso(datum)
        with self.con:
            self.con.execute("INSERT OR IGNORE INTO fahrten_ignoriert VALUES (?)", (datum,))

    def fahrtenbuch_daten(self, jahr):
        j = str(int(jahr))
        fahrten = sorted(self.fahrten(j), key=lambda f: (f["datum"], f["id"]))
        monate = []
        for m in range(1, 13):
            mm = f"{j}-{m:02d}"
            fm = [f for f in fahrten if f["datum"].startswith(mm)]
            if fm:
                monate.append({"monat": MONATE[m - 1], "anzahl": len(fm), "km": runde(sum(f["km"] for f in fm), 1),
                               "betrag": runde(sum(f["betrag"] for f in fm))})
        zwecke = {}
        for f in fahrten:
            z = zwecke.setdefault(f["zweck"], [0, 0.0])
            z[0] += 1
            z[1] += f["km"]
        return {"jahr": j, "erstellt": dt.datetime.now().strftime("%d.%m.%Y %H:%M"), "einstellungen": self.einstellungen(),
                "fahrten": fahrten, "monate": monate, "km": runde(sum(f["km"] for f in fahrten), 1),
                "betrag": runde(sum(f["betrag"] for f in fahrten)), "satz": self.km_satz(),
                "zwecke": [{"zweck": k, "anzahl": v[0], "km": runde(v[1], 1)} for k, v in zwecke.items()]}

    # ---- 3.38: Arbeitszeit je Auftrag ----
    def _auftrag_belege(self, art, bid):
        """Rechnung und das Angebot, aus dem sie entstand (bzw. Angebot und daraus entstandene Rechnungen) gehören zusammen."""
        if art == "rechnung":
            r = self.con.execute("SELECT angebot_id FROM rechnungen WHERE id=?", (bid,)).fetchone()
            return [("rechnung", bid)] + ([("angebot", r["angebot_id"])] if r and r["angebot_id"] else [])
        return [("angebot", bid)] + [("rechnung", r["id"]) for r in self.con.execute(
            "SELECT id FROM rechnungen WHERE angebot_id=? AND status<>'Storniert'", (bid,))]

    def arbeitszeiten(self, art, bid):
        belege = self._auftrag_belege(art, int(bid))
        sql = " OR ".join("(art=? AND beleg_id=?)" for _ in belege)
        werte = [x for b in belege for x in b]
        return [dict(r) for r in self.con.execute(f"SELECT * FROM arbeitszeiten WHERE {sql} ORDER BY datum, id", werte)]

    def arbeitszeit_speichern(self, d, zid=None):
        art = d.get("art")
        if art not in ("rechnung", "angebot"):
            raise ValueError("Unbekannter Beleg.")
        bid = int(d.get("beleg_id") or 0)
        minuten = int(round(zahl(d.get("minuten"), 0)))
        if not 0 < minuten <= 24 * 60:
            raise ValueError("Bitte die Dauer in Minuten eingeben (1 bis 1440).")
        datum = datum_iso(d.get("datum")) or dt.date.today().isoformat()
        t = d.get("taetigkeit") if d.get("taetigkeit") in TAETIGKEITEN else "Sonstiges"
        w = (art, bid, datum, minuten, t, (d.get("notiz") or "").strip() or None)
        with self.con:
            if zid:
                self.con.execute("UPDATE arbeitszeiten SET art=?, beleg_id=?, datum=?, minuten=?, taetigkeit=?, notiz=? WHERE id=?", w + (zid,))
                return zid
            return self.con.execute("INSERT INTO arbeitszeiten (art, beleg_id, datum, minuten, taetigkeit, notiz, benutzer, erfasst) "
                                    "VALUES (?,?,?,?,?,?,?,?)", w + (self.benutzer, dt.datetime.now().isoformat(timespec="seconds"))).lastrowid

    def arbeitszeit_loeschen(self, zid):
        with self.con:
            self.con.execute("DELETE FROM arbeitszeiten WHERE id=?", (zid,))

    def _material_preis_g(self):
        return {m["id"]: m["preis_g"] or 0 for m in self.materialien()}

    def auftrag_auswertung(self, art, bid):
        """Umsatz ohne Versand, Materialkosten, Arbeitszeit → Rohgewinn und Stundenlohn."""
        bid = int(bid)
        if art == "rechnung":
            pos = self.positionen(bid)
        else:
            pos = self.angebot_positionen(bid)
        preis_g = self._material_preis_g()
        lager = {l["id"]: l for l in self.con.execute("SELECT id, material_id, gramm FROM lagerartikel")}
        umsatz = material = versand = 0.0
        for p in pos:
            g = runde(p["preis"] * p["menge"])
            if str(p["beschreibung"] or "").startswith(VERSAND_PRAEFIX):
                versand += g
                continue
            umsatz += g
            if p["material_id"]:
                material += (p["gramm"] or 0) * (p["menge"] or 0) * preis_g.get(p["material_id"], 0)
            elif "lager_id" in p.keys() and p["lager_id"] and p["lager_id"] in lager:
                la = lager[p["lager_id"]]
                material += (la["gramm"] or 0) * (p["menge"] or 0) * preis_g.get(la["material_id"], 0)
        minuten = sum(z["minuten"] for z in self.arbeitszeiten(art, bid))
        roh = runde(umsatz - material)
        return {"umsatz": runde(umsatz), "material": runde(material), "versand": runde(versand), "rohgewinn": roh,
                "minuten": minuten, "stundenlohn": runde(roh / (minuten / 60)) if minuten else None}

    def arbeitszeit_jahr(self, jahr):
        """Jahresübersicht: erfasste Stunden, Rohgewinn der Rechnungen mit Zeiterfassung, Ø Stundenlohn."""
        j = str(int(jahr))
        stunden = roh = 0.0
        anzahl = 0
        for r in self.con.execute("SELECT id FROM rechnungen WHERE substr(datum,1,4)=? AND status NOT IN ('Entwurf','Storniert')", (j,)):
            a = self.auftrag_auswertung("rechnung", r["id"])
            if a["minuten"]:
                stunden += a["minuten"] / 60
                roh += a["rohgewinn"]
                anzahl += 1
        return {"jahr": j, "auftraege": anzahl, "stunden": round(stunden, 1), "rohgewinn": runde(roh),
                "stundenlohn": runde(roh / stunden) if stunden else None}

    # ---- 3.38: Kleinunternehmer-Grenze ----
    def ku_pruefung(self, heute=None):
        heute = heute or dt.date.today()
        e = self.einstellungen()
        if e.get("ku") != "1":
            return {"aktiv": False, "warnungen": []}
        def umsatz(jahr):
            return runde(self.con.execute("SELECT COALESCE(SUM(netto+ust),0) FROM v_rechnung WHERE substr(datum,1,4)=? "
                                          "AND status NOT IN ('Entwurf','Storniert')", (str(jahr),)).fetchone()[0] or 0)
        jetzt, vorjahr = umsatz(heute.year), umsatz(heute.year - 1)
        w = []
        if vorjahr > KU_GRENZE_VORJAHR:
            w.append(f"Kleinunternehmer: Der Umsatz {heute.year - 1} lag bei {euro(vorjahr)} – über {euro(KU_GRENZE_VORJAHR)}. "
                     f"Für {heute.year} gilt die Kleinunternehmerregelung nicht mehr. Bitte mit der Steuerberatung klären.")
        if jetzt > KU_GRENZE_LAUFEND:
            w.append(f"Kleinunternehmer: {euro(jetzt)} Umsatz {heute.year} – die Grenze von {euro(KU_GRENZE_LAUFEND)} ist überschritten. "
                     "Ab dem Umsatz, der die Grenze übersteigt, muss Umsatzsteuer berechnet werden. Sofort die Steuerberatung fragen.")
        elif jetzt > 0.8 * KU_GRENZE_LAUFEND:
            w.append(f"Kleinunternehmer: {euro(jetzt)} Umsatz {heute.year} – nahe an der Grenze von {euro(KU_GRENZE_LAUFEND)}.")
        if jetzt > KU_GRENZE_VORJAHR:
            w.append(f"Kleinunternehmer: {euro(jetzt)} Umsatz {heute.year} – über {euro(KU_GRENZE_VORJAHR)}. "
                     f"Ab {heute.year + 1} gilt die Kleinunternehmerregelung voraussichtlich nicht mehr.")
        elif jetzt > 0.8 * KU_GRENZE_VORJAHR:
            w.append(f"Kleinunternehmer: {euro(jetzt)} Umsatz {heute.year} – bei mehr als {euro(KU_GRENZE_VORJAHR)} "
                     f"gilt die Regelung ab {heute.year + 1} nicht mehr.")
        return {"aktiv": True, "umsatz": jetzt, "vorjahr": vorjahr, "grenze_vorjahr": KU_GRENZE_VORJAHR,
                "grenze_laufend": KU_GRENZE_LAUFEND, "warnungen": w}

    # ---- 3.38: Export für die Steuerberatung (DATEV-Buchungsstapel + einfache Liste) ----
    def datev_buchungen(self, jahr):
        e = self.einstellungen()
        skr = 1 if e.get("datev_skr") == "04" else 0
        ku = e.get("ku") == "1"
        j = str(int(jahr))
        konto = lambda k: DATEV_SONST[k][skr]
        zeilen = []
        for z in self.con.execute("SELECT z.*, r.nr, r.ust_satz, r.ku AS r_ku, k.name AS kunde FROM zahlungen z "
                                  "JOIN rechnungen r ON r.id=z.rechnung_id LEFT JOIN kunden k ON k.id=r.kunde_id "
                                  "WHERE substr(z.datum,1,4)=? ORDER BY z.datum, z.id", (j,)):
            if z["betrag"] <= 0:
                continue
            geld = konto("kasse") if z["art"] == "Bar" else konto("bank")
            if (z["r_ku"] if "r_ku" in z.keys() and z["r_ku"] is not None else ku):
                erl = konto("erloese_ku")
            else:
                erl = konto("erloese_7") if abs((z["ust_satz"] or 19) - 7) < 0.01 else konto("erloese_19")
            zeilen.append(dict(datum=z["datum"], betrag=runde(z["betrag"]), soll=geld, haben=erl, bu="", beleg=z["nr"],
                               text=f"Zahlung Rechnung {z['nr']}", art="Einnahme", kategorie="Erlöse", kunde=z["kunde"] or ""))
        for a in self.ausgaben(j):
            if a["betrag"] <= 0:
                continue
            aufwand = DATEV_KONTEN.get(a["kategorie"], DATEV_KONTEN["Sonstiges"])[skr]
            if (a["quelle"] if "quelle" in a.keys() else None):
                geld = konto("einlage")
            elif a["zahlungsart"] == "Bar":
                geld = konto("kasse")
            else:
                geld = konto("bank")
            bu = ""
            if not ku and (a["vorsteuer"] or 0) > 0:
                netto = a["betrag"] - a["vorsteuer"]
                bu = "8" if netto > 0 and abs(a["vorsteuer"] / netto - 0.07) < 0.01 else "9"
            zeilen.append(dict(datum=a["datum"], betrag=runde(a["betrag"]), soll=aufwand, haben=geld, bu=bu,
                               beleg=a["belegnr"] or f"A{a['id']}", text=f"{a['lieferant'] or ''} {a['beschreibung'] or ''}".strip()[:60],
                               art="Ausgabe", kategorie=a["kategorie"], kunde=a["lieferant"] or ""))
        zeilen.sort(key=lambda z: z["datum"])
        return {"jahr": j, "skr": "04" if skr else "03", "zeilen": zeilen, "berater": e.get("datev_berater") or "",
                "mandant": e.get("datev_mandant") or "", "firma": e.get("firma") or ""}

    # ---- Material: Kauf, Verbrauch, Inventur ----
    def materialbuchungen(self, mid):
        return self.con.execute("SELECT * FROM materialbuchungen WHERE material_id=? ORDER BY datum DESC, id DESC", (mid,)).fetchall()

    def materialbuchung(self, mid, d):
        if not self.material(mid):
            raise ValueError("Unbekanntes Material.")
        gramm = zahl(d.get("gramm"))
        grund = d.get("grund")
        if grund not in VERBRAUCH_GRUENDE:
            raise ValueError("Bitte einen Grund wählen.")
        if gramm <= 0:
            raise ValueError("Bitte die verbrauchte Menge in Gramm angeben.")
        with self.con:
            cur = self.con.execute("INSERT INTO materialbuchungen (material_id, datum, gramm, grund, notiz, erfasst_von, erfasst) "
                                   "VALUES (?,?,?,?,?,?,?)", (mid, datum_iso(d.get("datum")) or dt.date.today().isoformat(),
                                                              gramm, grund, (d.get("notiz") or "").strip(), self.benutzer,
                                                              dt.datetime.now().isoformat(timespec="seconds")))
        return cur.lastrowid

    def bestand_korrigieren(self, mid, ist_gramm):
        m = next((x for x in self.materialien() if x["id"] == mid), None)
        if not m:
            raise ValueError("Unbekanntes Material.")
        ist = zahl(ist_gramm)
        if ist < 0:
            raise ValueError("Der Bestand kann nicht negativ sein.")
        soll = m["spulen_gekauft"] * m["spulengewicht"] - m["verbrauch"]
        diff = runde(soll - ist, 1)
        if abs(diff) < 0.05:
            return 0
        with self.con:
            self.con.execute("INSERT INTO materialbuchungen (material_id, datum, gramm, grund, notiz, erfasst_von, erfasst) "
                             "VALUES (?,?,?,?,?,?,?)", (mid, dt.date.today().isoformat(), diff, "Inventur-Korrektur",
                                                        f"Bestand laut Programm {zahl_de(soll, 0)} g, gezählt {zahl_de(ist, 0)} g",
                                                        self.benutzer, dt.datetime.now().isoformat(timespec="seconds")))
        return diff

    def neu_beginnen(self, material="behalten"):
        """Testphase beenden: Rechnungen, Angebote, Zahlungen, Mahnungen, Kunden, Ausgaben und Materialbuchungen löschen.
        Bleiben: Einstellungen, Benutzer, Material (Bestand wahlweise wie angezeigt oder 0), Protokoll.
        Die Nummern beginnen danach wieder bei 001. Dateien (Belege, Archiv) und die Sicherung vorher erledigt der Server."""
        if material not in ("behalten", "null"):
            raise ValueError("Ungültige Auswahl für den Materialbestand.")
        vorher = {m["id"]: max(0.0, m["spulen_gekauft"] * m["spulengewicht"] - m["verbrauch"]) for m in self.materialien()}
        zaehl = lambda t: self.con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
        anzahl = {t: zaehl(t) for t in ("rechnungen", "angebote", "kunden", "ausgaben", "zahlungen", "mahnungen", "materialbuchungen")}
        jetzt = dt.datetime.now().isoformat(timespec="seconds")
        with self.con:
            for t in ("anfragen", "auftragsstufen", "auftragsdateien", "arbeitszeiten", "fahrten", "fahrten_ignoriert", "zahlungen", "mahnungen", "sendungen", "positionen", "rechnungen", "angebot_positionen", "angebote",
                      "ausgaben", "materialbuchungen", "bankumsaetze", "kunden"):
                self.con.execute(f"DELETE FROM {t}")
            if material == "null":
                self.con.execute("UPDATE material SET spulen_gekauft=0")
        if material == "behalten":
            # gezeigten Bestand als Startbestand übernehmen (eine Korrekturbuchung je Material)
            with self.con:
                for m in self.materialien():
                    soll = vorher.get(m["id"], 0.0)
                    ist = m["spulen_gekauft"] * m["spulengewicht"] - m["verbrauch"]
                    diff = runde(ist - soll, 1)
                    if abs(diff) >= 0.05:
                        self.con.execute("INSERT INTO materialbuchungen (material_id, datum, gramm, grund, notiz, erfasst_von, erfasst) "
                                         "VALUES (?,?,?,?,?,?,?)", (m["id"], dt.date.today().isoformat(), diff, "Inventur-Korrektur",
                                                                    f"Startbestand bei Neubeginn: {zahl_de(soll, 0)} g", self.benutzer, jetzt))
        try:
            self.con.execute("VACUUM")   # gelöschte Testdaten auch aus der Datei entfernen
        except sqlite3.OperationalError:
            pass                         # gerade beschäftigt – nicht schlimm, die Daten sind trotzdem gelöscht
        return anzahl

    def materialkauf(self, mid, d):
        """Spulen nachgekauft: Bestand erhöhen UND gleich als Ausgabe erfassen."""
        m = self.material(mid)
        if not m:
            raise ValueError("Unbekanntes Material.")
        anzahl = zahl(d.get("anzahl"))
        betrag = zahl(d.get("betrag"))
        if anzahl <= 0:
            raise ValueError("Bitte die Anzahl der Spulen angeben.")
        if betrag <= 0:
            raise ValueError("Bitte den bezahlten Betrag angeben.")
        beschreibung = f"{zahl_de(anzahl, 0) if float(anzahl).is_integer() else zahl_de(anzahl)} Spule(n) {m['bezeichnung']}" \
                       + (f" {m['farbe']}" if m["farbe"] else "") + f" ({m['matnr']})"
        aid = self.speichere_ausgabe({"datum": d.get("datum") or dt.date.today().isoformat(), "lieferant": d.get("lieferant") or m["hersteller"] or "",
                                      "beschreibung": beschreibung, "kategorie": "Material / Filament", "betrag": betrag,
                                      "vorsteuer": d.get("vorsteuer", 0), "belegnr": d.get("belegnr", ""),
                                      "zahlungsart": d.get("zahlungsart", "Überweisung")})
        with self.con:
            self.con.execute("UPDATE material SET spulen_gekauft = spulen_gekauft + ? WHERE id=?", (anzahl, mid))
            if d.get("preis_uebernehmen"):
                self.con.execute("UPDATE material SET spulenpreis=? WHERE id=?", (runde(betrag / anzahl), mid))
        return aid

    # ---- Altdaten übernehmen (Excel-Mappe oder Windows-Version 1) ----
    def importieren(self, d):
        """Übernimmt Kunden, Material und Rechnungen. Vorhandene Nummern werden übersprungen, nichts wird überschrieben.
        d = {einstellungen: {...}, kunden: [...], material: [...], rechnungen: [{..., positionen: [...]}]}"""
        erg = {"kunden": 0, "material": 0, "rechnungen": 0, "zahlungen": 0, "einstellungen": False, "uebersprungen": []}
        jetzt = dt.datetime.now().isoformat(timespec="seconds")
        with self.con:
            e_alt = self.einstellungen()
            if d.get("einstellungen") and not (e_alt.get("firma") or "").strip():
                for k, v in d["einstellungen"].items():
                    if k in STANDARD_EINSTELLUNGEN and v not in (None, ""):
                        self.con.execute("INSERT OR REPLACE INTO einstellungen VALUES (?,?)", (k, str(v)))
                erg["einstellungen"] = True
            e = self.einstellungen()
            kunden = {r["kdnr"]: r["id"] for r in self.con.execute("SELECT id, kdnr FROM kunden")}
            for k in d.get("kunden", []):
                nr = str(k.get("kdnr") or "").strip()
                if not nr or not str(k.get("name") or "").strip():
                    continue
                if nr in kunden:
                    erg["uebersprungen"].append(f"Kunde {nr} (gibt es schon)")
                    continue
                cur = self.con.execute("INSERT INTO kunden (kdnr, name, ansprechpartner, strasse, plz, ort, email, telefon, notiz) "
                                       "VALUES (?,?,?,?,?,?,?,?,?)",
                                       [nr] + [str(k.get(f) or "").strip() for f in
                                               ("name", "ansprechpartner", "strasse", "plz", "ort", "email", "telefon", "notiz")])
                kunden[nr] = cur.lastrowid
                erg["kunden"] += 1
            material = {r["matnr"]: r["id"] for r in self.con.execute("SELECT id, matnr FROM material")}
            for m in d.get("material", []):
                nr = str(m.get("matnr") or "").strip()
                if not nr or not str(m.get("bezeichnung") or "").strip():
                    continue
                if nr in material:
                    erg["uebersprungen"].append(f"Material {nr} (gibt es schon)")
                    continue
                cur = self.con.execute("INSERT INTO material (matnr, bezeichnung, typ, hersteller, farbe, spulengewicht, spulenpreis, "
                                       "spulen_gekauft, mindestbestand) VALUES (?,?,?,?,?,?,?,?,?)",
                                       (nr, str(m["bezeichnung"]).strip(), m.get("typ") or "", m.get("hersteller") or "",
                                        m.get("farbe") or "", zahl(m.get("spulengewicht"), 1000) or 1000, zahl(m.get("spulenpreis")),
                                        zahl(m.get("spulen_gekauft")), zahl(m.get("mindestbestand"), 300)))
                material[nr] = cur.lastrowid
                erg["material"] += 1
            vorhanden = {r[0] for r in self.con.execute("SELECT nr FROM rechnungen")}
            for r in d.get("rechnungen", []):
                nr = str(r.get("nr") or "").strip()
                datum = datum_iso(r.get("datum"))
                if not nr or not datum:
                    continue
                if nr in vorhanden:
                    erg["uebersprungen"].append(f"Rechnung {nr} (gibt es schon)")
                    continue
                kid = kunden.get(str(r.get("kdnr") or "").strip())
                pos = [p for p in r.get("positionen", []) if str(p.get("beschreibung") or "").strip()]
                if not kid or not pos:
                    erg["uebersprungen"].append(f"Rechnung {nr} ({'Kunde unbekannt' if not kid else 'keine Positionen'})")
                    continue
                status = r.get("status") if r.get("status") in STATUS else "Entwurf"
                ku = r.get("ku")
                ku = int(e["ku"] == "1") if ku is None else int(bool(ku))
                satz = zahl(r.get("ust_satz"), zahl(e["ust_satz"])) if r.get("ust_satz") is not None else zahl(e["ust_satz"])
                versendet = datum_iso(r.get("versendet_am")) or (datum if status in ("Versendet", "Bezahlt", "Storniert") else None)
                bezahlt = datum_iso(r.get("bezahlt_am")) or (versendet if status == "Bezahlt" else None)
                cur = self.con.execute(
                    "INSERT INTO rechnungen (nr, datum, leistungsdatum, kunde_id, notiz, status, versendet_am, bezahlt_am, ku, ust_satz, "
                    "zahlungsziel, erstellt_von, versendet_von, bezahlt_von, logo, storno_nr, storno_am, storno_grund, storno_von) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (nr, datum, datum_iso(r.get("leistungsdatum")), kid, r.get("notiz") or "", status, versendet,
                     bezahlt if status == "Bezahlt" else None, ku, satz, int(zahl(r.get("zahlungsziel"), zahl(e["zahlungsziel"]))),
                     "Import", "Import" if versendet else None, "Import" if status == "Bezahlt" else None, 0,
                     "ST-" + nr if status == "Storniert" else None, versendet if status == "Storniert" else None,
                     "aus Altdaten übernommen" if status == "Storniert" else None, "Import" if status == "Storniert" else None))
                rid = cur.lastrowid
                netto = 0.0
                for i, p in enumerate(pos, 1):
                    mid = material.get(str(p.get("matnr") or "").strip())
                    manuell = None if p.get("preis_manuell") in (None, "") else zahl(p["preis_manuell"])
                    preis = zahl(p["preis"]) if p.get("preis") not in (None, "") else (
                        manuell if manuell is not None else self.kalkuliere(mid, zahl(p.get("gramm")), zahl(p.get("stunden"))))
                    menge = zahl(p.get("menge"), 1) or 1
                    self.con.execute("INSERT INTO positionen (rechnung_id, pos, beschreibung, material_id, gramm, stunden, menge, "
                                     "preis_manuell, preis) VALUES (?,?,?,?,?,?,?,?,?)",
                                     (rid, i, str(p["beschreibung"]).strip(), mid, zahl(p.get("gramm")), zahl(p.get("stunden")),
                                      menge, manuell if manuell is not None else preis, preis))
                    netto += runde(preis * menge)
                if status == "Bezahlt":
                    brutto = runde(netto + (0 if ku else runde(netto * satz / 100)))
                    self.con.execute("INSERT INTO zahlungen (rechnung_id, datum, betrag, art, notiz, erfasst_von, erfasst) "
                                     "VALUES (?,?,?,?,?,?,?)", (rid, bezahlt, brutto, "Überweisung", "aus Altdaten übernommen",
                                                                "Import", jetzt))
                    erg["zahlungen"] += 1
                vorhanden.add(nr)
                erg["rechnungen"] += 1
        return erg

    # ---- Datenschutz ----
    def kunde_loeschbar(self, kid):
        """Ein Kunde darf anonymisiert werden, wenn alle seine Belege älter als die Aufbewahrungsfrist sind."""
        jahr = dt.date.today().year
        letzte = self.con.execute("SELECT MAX(d) FROM (SELECT datum AS d FROM rechnungen WHERE kunde_id=? "
                                  "UNION ALL SELECT datum FROM angebote WHERE kunde_id=? "
                                  "UNION ALL SELECT z.datum FROM zahlungen z JOIN rechnungen r ON r.id=z.rechnung_id WHERE r.kunde_id=?)",
                                  (kid, kid, kid)).fetchone()[0]
        offen = self.con.execute("SELECT COUNT(*) FROM v_rechnung WHERE kunde_id=? AND status='Versendet'", (kid,)).fetchone()[0]
        if offen:
            return False, "Der Kunde hat noch offene Rechnungen."
        if letzte and int(letzte[:4]) + AUFBEWAHRUNG_JAHRE >= jahr:
            return False, (f"Die Aufbewahrungsfrist läuft noch: Belege aus {letzte[:4]} müssen bis Ende "
                           f"{int(letzte[:4]) + AUFBEWAHRUNG_JAHRE} aufbewahrt werden.")
        return True, ""

    def kunde_anonymisieren(self, kid):
        ok, grund = self.kunde_loeschbar(kid)
        if not ok:
            raise ValueError(grund)
        k = self.kunde(kid)
        with self.con:
            self.con.execute("UPDATE kunden SET name=?, ansprechpartner='', strasse='', plz='', ort='', email='', telefon='', "
                             "notiz='', anonymisiert=? WHERE id=?", (f"Gelöscht ({k['kdnr']})", dt.date.today().isoformat(), kid))
            self.con.execute("UPDATE briefe SET empfaenger=? WHERE kunde_id=?", (f"Gelöscht ({k['kdnr']})", kid))
        with self.con:                                  # 3.28: Fahrtenbuch behält km und Zweck, nicht den Namen
            self.con.execute("UPDATE fahrten SET ziel=? WHERE kunde_id=?", (f"Kunde {k['kdnr']} (gelöscht)", kid))
        self._auftragsdateien_von_kunde_loeschen(kid)   # 3.27: Fotos/Druckdateien des Kunden
        return k["kdnr"]

    def auskunft(self, kid):
        """Alle zu einem Kunden gespeicherten Daten (Auskunft nach Art. 15 DSGVO)."""
        k = self.kunde(kid)
        if not k:
            raise ValueError("Unbekannter Kunde.")
        return {"kunde": dict(k),
                "rechnungen": [dict(r) for r in self.con.execute("SELECT nr, datum, status, netto+ust AS brutto FROM v_rechnung "
                                                                 "WHERE kunde_id=? ORDER BY datum", (kid,))],
                "angebote": [dict(r) for r in self.con.execute("SELECT nr, datum, status, netto+ust AS brutto FROM v_angebot "
                                                               "WHERE kunde_id=? ORDER BY datum", (kid,))]}

    def statistik(self):
        jahr = str(dt.date.today().year)
        q = lambda sql, *a: self.con.execute(sql, a).fetchone()[0] or 0
        return {
            "offen": q("SELECT SUM(offen_betrag) FROM v_rechnung WHERE status='Versendet'"),
            "ueberfaellig": q("SELECT COUNT(*) FROM v_rechnung WHERE status='Versendet' AND faellig < date('now','localtime')"),
            "umsatz_jahr": q("SELECT SUM(netto+ust) FROM v_rechnung WHERE status IN ('Versendet','Bezahlt') AND substr(datum,1,4)=?", jahr),
            "bezahlt_jahr": q("SELECT SUM(betrag) FROM zahlungen WHERE substr(datum,1,4)=?", jahr),
            "angebote_offen": q("SELECT COUNT(*) FROM angebote WHERE status='Versendet' AND gueltig_bis >= date('now','localtime')"),
            "jahr": jahr,
        }

    # ---- Ausgaben ----
    # ---- Versandarten (3.22) ----
    def versandarten(self, nur_aktiv=False):
        if not self.con.execute("SELECT 1 FROM einstellungen WHERE schluessel='versandarten_angelegt'").fetchone():
            with self.con:
                for i, (n, d_, g, m, p) in enumerate(VERSANDARTEN_START):
                    self.con.execute("INSERT OR IGNORE INTO versandarten (name, dienst, max_gramm, masse, preis, sortierung) "
                                     "VALUES (?,?,?,?,?,?)", (n, d_, g, m, p, i + 1))
                self.con.execute("INSERT OR REPLACE INTO einstellungen VALUES ('versandarten_angelegt', '1')")
        if not self.con.execute("SELECT 1 FROM einstellungen WHERE schluessel='versandarten_post_angelegt'").fetchone():
            with self.con:   # 3.24: Briefversand nachträglich ergänzen (auch in bestehenden Daten)
                n = self.con.execute("SELECT COALESCE(MAX(sortierung),0) FROM versandarten").fetchone()[0]
                for i, (n_, d_, g, m, p) in enumerate(VERSANDARTEN_POST):
                    self.con.execute("INSERT OR IGNORE INTO versandarten (name, dienst, max_gramm, masse, preis, sortierung) "
                                     "VALUES (?,?,?,?,?,?)", (n_, d_, g, m, p, n + i + 1))
                self.con.execute("INSERT OR REPLACE INTO einstellungen VALUES ('versandarten_post_angelegt', '1')")
        sql = "SELECT * FROM versandarten" + (" WHERE aktiv=1" if nur_aktiv else "")
        return self.con.execute(sql + " ORDER BY sortierung, name").fetchall()

    def speichere_versandart(self, d, vid=None):
        name = (d.get("name") or "").strip()[:80]
        if not name:
            raise ValueError("Bitte einen Namen für die Versandart eingeben.")
        dienst = d.get("dienst") or ""
        if dienst not in VERSANDDIENSTE:
            raise ValueError("Bitte einen Paketdienst wählen (DHL, Hermes oder DPD).")
        g = zahl(d.get("max_gramm"), 31500)
        preis = zahl(d.get("preis"), 0)
        if g <= 0 or preis < 0:
            raise ValueError("Gewicht und Preis prüfen.")
        if self.con.execute("SELECT 1 FROM versandarten WHERE name=? AND id<>?", (name, vid or 0)).fetchone():
            raise ValueError(f"Die Versandart „{name}“ gibt es schon.")
        werte = (name, dienst, g, (d.get("masse") or "").strip()[:80], runde(preis), 1 if d.get("aktiv", True) not in (False, 0, "0") else 0)
        with self.con:
            if vid:
                self.con.execute("UPDATE versandarten SET name=?, dienst=?, max_gramm=?, masse=?, preis=?, aktiv=? WHERE id=?", werte + (vid,))
                return vid
            n = self.con.execute("SELECT COALESCE(MAX(sortierung),0)+1 FROM versandarten").fetchone()[0]
            return self.con.execute("INSERT INTO versandarten (name, dienst, max_gramm, masse, preis, aktiv, sortierung) "
                                    "VALUES (?,?,?,?,?,?,?)", werte + (n,)).lastrowid

    def loesche_versandart(self, vid):
        with self.con:
            self.con.execute("DELETE FROM versandarten WHERE id=?", (vid,))

    def _briefvorlagen_anlegen(self):
        if self.con.execute("SELECT 1 FROM einstellungen WHERE schluessel='briefvorlagen_angelegt'").fetchone():
            return
        with self.con:
            for i, (name, betreff, text) in enumerate(BRIEFVORLAGEN):
                self.con.execute("INSERT OR IGNORE INTO briefvorlagen (name, betreff, text, sortierung) VALUES (?,?,?,?)",
                                 (name, betreff, text, i + 1))
            self.con.execute("INSERT OR REPLACE INTO einstellungen VALUES ('briefvorlagen_angelegt', '1')")

    def briefvorlagen(self):
        self._briefvorlagen_anlegen()
        return self.con.execute("SELECT * FROM briefvorlagen ORDER BY sortierung, name").fetchall()

    def speichere_briefvorlage(self, d, vid=None):
        name = (d.get("name") or "").strip()[:80]
        if not name:
            raise ValueError("Bitte einen Namen für die Vorlage eingeben.")
        betreff, text = (d.get("betreff") or "").strip()[:200], (d.get("text") or "").rstrip()
        if not text.strip():
            raise ValueError("Die Vorlage braucht einen Text.")
        doppelt = self.con.execute("SELECT id FROM briefvorlagen WHERE name=? AND id<>?", (name, vid or 0)).fetchone()
        if doppelt:
            raise ValueError(f"Eine Vorlage „{name}“ gibt es schon.")
        with self.con:
            if vid:
                self.con.execute("UPDATE briefvorlagen SET name=?, betreff=?, text=? WHERE id=?", (name, betreff, text, vid))
                return vid
            n = self.con.execute("SELECT COALESCE(MAX(sortierung),0)+1 FROM briefvorlagen").fetchone()[0]
            return self.con.execute("INSERT INTO briefvorlagen (name, betreff, text, sortierung) VALUES (?,?,?,?)",
                                    (name, betreff, text, n)).lastrowid

    def loesche_briefvorlage(self, vid):
        with self.con:
            self.con.execute("DELETE FROM briefvorlagen WHERE id=?", (vid,))

    def briefe(self, suche="", kunde_id=None):
        sql, a = ("SELECT b.*, k.kdnr, k.name AS kunde FROM briefe b LEFT JOIN kunden k ON k.id=b.kunde_id WHERE 1=1", [])
        if kunde_id:
            sql += " AND b.kunde_id=?"
            a.append(kunde_id)
        if suche:
            sql += " AND (b.nr LIKE ? OR b.betreff LIKE ? OR b.empfaenger LIKE ? OR b.text LIKE ? OR k.name LIKE ?)"
            a += [f"%{suche}%"] * 5
        return self.con.execute(sql + " ORDER BY b.datum DESC, b.id DESC", a).fetchall()

    def brief(self, bid):
        return self.con.execute("SELECT b.*, k.kdnr, k.name AS kunde, k.email FROM briefe b LEFT JOIN kunden k ON k.id=b.kunde_id "
                                "WHERE b.id=?", (bid,)).fetchone()

    def naechste_briefnr(self, datum=None):
        jahr = (datum_iso(datum) or dt.date.today().isoformat())[:4]
        n = self.con.execute("SELECT COUNT(*) FROM briefe WHERE nr LIKE ?", (f"B-{jahr}-%",)).fetchone()[0] + 1
        while self.con.execute("SELECT 1 FROM briefe WHERE nr=?", (f"B-{jahr}-{n:03d}",)).fetchone():
            n += 1
        return f"B-{jahr}-{n:03d}"

    def kunde_anschrift(self, kid):
        """Anschrift eines Kunden als Zeilen für das Anschriftfeld."""
        k = self.kunde(kid)
        if not k:
            raise ValueError("Unbekannter Kunde.")
        return "\n".join(z for z in [k["name"], k["ansprechpartner"], k["strasse"],
                                      f"{k['plz'] or ''} {k['ort'] or ''}".strip()] if z and z.strip())

    def speichere_brief(self, d, bid=None):
        datum = datum_iso(d.get("datum")) or dt.date.today().isoformat()
        kid = int(d["kunde_id"]) if d.get("kunde_id") else None
        if kid and not self.kunde(kid):
            raise ValueError("Unbekannter Kunde.")
        empfaenger = "\n".join(z.strip() for z in (d.get("empfaenger") or "").strip().splitlines() if z.strip())
        if not empfaenger and kid:
            empfaenger = self.kunde_anschrift(kid)
        if not empfaenger:
            raise ValueError("Bitte einen Empfänger (Anschrift) eingeben.")
        if len(empfaenger.splitlines()) > 6:
            raise ValueError("Die Anschrift hat höchstens 6 Zeilen (Fensterumschlag).")
        betreff = (d.get("betreff") or "").strip()[:200]
        if not betreff:
            raise ValueError("Bitte einen Betreff eingeben.")
        text = (d.get("text") or "").rstrip()
        if not text.strip():
            raise ValueError("Der Brief hat noch keinen Text.")
        logo = int(d["logo"]) if str(d.get("logo") or "").isdigit() else None
        jetzt = dt.datetime.now().isoformat(timespec="seconds")
        werte = (datum, kid, empfaenger, betreff, text, (d.get("vorlage") or "").strip()[:80] or None, logo)
        with self.con:
            if bid:
                if not self.brief(bid):
                    raise ValueError("Unbekannter Brief.")
                self.con.execute("UPDATE briefe SET datum=?, kunde_id=?, empfaenger=?, betreff=?, text=?, vorlage=?, logo=?, "
                                 "geaendert=? WHERE id=?", werte + (jetzt, bid))
                return bid
            return self.con.execute("INSERT INTO briefe (nr, datum, kunde_id, empfaenger, betreff, text, vorlage, logo, "
                                    "erstellt_von, erstellt) VALUES (?,?,?,?,?,?,?,?,?,?)",
                                    (self.naechste_briefnr(datum),) + werte + (self.benutzer, jetzt)).lastrowid

    def brief_versendet(self, bid):
        with self.con:
            self.con.execute("UPDATE briefe SET versendet_am=COALESCE(versendet_am, ?) WHERE id=?", (dt.date.today().isoformat(), bid))

    def loesche_brief(self, bid):
        with self.con:
            self.con.execute("DELETE FROM briefe WHERE id=?", (bid,))

    def ausgaben(self, jahr=None, suche=""):
        sql, a = "SELECT * FROM ausgaben WHERE 1=1", []
        if jahr and str(jahr) != "Alle":
            sql += " AND substr(datum,1,4)=?"
            a.append(str(jahr))
        if suche:
            sql += " AND (lieferant LIKE ? OR beschreibung LIKE ? OR kategorie LIKE ? OR belegnr LIKE ?)"
            a += [f"%{suche}%"] * 4
        return self.con.execute(sql + " ORDER BY datum DESC, id DESC", a).fetchall()

    def ausgabe(self, aid):
        return self.con.execute("SELECT * FROM ausgaben WHERE id=?", (aid,)).fetchone()

    def _ausgabe_aus_fahrtenbuch(self, aid):
        r = self.con.execute("SELECT quelle FROM ausgaben WHERE id=?", (aid,)).fetchone() if aid else None
        if r and (r["quelle"] or "").startswith("fahrtenbuch:"):
            raise ValueError("Diese Ausgabe rechnet das Fahrtenbuch automatisch aus – bitte dort die Fahrten ändern.")

    def speichere_ausgabe(self, d, aid=None):
        self._ausgabe_aus_fahrtenbuch(aid)
        datum = datum_iso(d.get("datum"))
        if not datum:
            raise ValueError("Bitte ein Datum eingeben.")
        lieferant = (d.get("lieferant") or "").strip()
        if not lieferant:
            raise ValueError("Bitte angeben, wo bzw. bei wem gekauft wurde.")
        kategorie = d.get("kategorie")
        if kategorie not in KATEGORIEN:
            raise ValueError("Bitte eine Kategorie wählen.")
        betrag = zahl(d.get("betrag"))
        if betrag <= 0:
            raise ValueError("Der Betrag muss größer als 0 sein.")
        vorsteuer = zahl(d.get("vorsteuer"), 0)
        if vorsteuer < 0 or vorsteuer >= betrag:
            raise ValueError("Die enthaltene Umsatzsteuer passt nicht zum Betrag.")
        zart = d.get("zahlungsart") or "Überweisung"
        if zart not in ZAHLUNGSARTEN:
            raise ValueError("Bitte eine Zahlungsart wählen.")
        nd = None
        if kategorie == ABSCHREIBUNG:
            nd = int(zahl(d.get("nutzungsdauer"), NUTZUNGSDAUER_STANDARD) or NUTZUNGSDAUER_STANDARD)
            if not 1 <= nd <= 50:
                raise ValueError("Die Nutzungsdauer muss zwischen 1 und 50 Jahren liegen.")
        werte = (datum, lieferant, (d.get("beschreibung") or "").strip(), kategorie, runde(betrag), runde(vorsteuer),
                 (d.get("belegnr") or "").strip(), zart, nd)
        with self.con:
            if aid:
                self.con.execute("UPDATE ausgaben SET datum=?, lieferant=?, beschreibung=?, kategorie=?, betrag=?, vorsteuer=?, "
                                 "belegnr=?, zahlungsart=?, nutzungsdauer=? WHERE id=?", werte + (aid,))
                return aid
            cur = self.con.execute("INSERT INTO ausgaben (datum, lieferant, beschreibung, kategorie, betrag, vorsteuer, belegnr, "
                                   "zahlungsart, nutzungsdauer, erstellt_von, erstellt) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                                   werte + (self.benutzer, dt.datetime.now().isoformat(timespec="seconds")))
            return cur.lastrowid

    def setze_beleg(self, aid, dateiname):
        with self.con:
            self.con.execute("UPDATE ausgaben SET beleg_datei=? WHERE id=?", (dateiname, aid))

    def loesche_ausgabe(self, aid):
        self._ausgabe_aus_fahrtenbuch(aid)
        with self.con:
            self.con.execute("DELETE FROM ausgaben WHERE id=?", (aid,))
            self.con.execute("UPDATE bankumsaetze SET status='offen', ausgabe_id=NULL, info=NULL WHERE ausgabe_id=?", (aid,))

    # ---- 3.25: Kontoauszug einlesen und abgleichen ----
    def _offene_rechnungen(self):
        return [dict(r) for r in self.con.execute(
            "SELECT id, nr, kunde, kdnr, datum, netto+ust AS brutto, offen_betrag FROM v_rechnung "
            "WHERE status='Versendet' AND offen_betrag > 0.004 ORDER BY datum, nr")]

    def _bank_vorschlag(self, u, offene):
        if u["betrag"] < 0:
            return {"kategorie": bank_kategorie(u["name"], u["zweck"]), "lieferant": u["name"] or "Unbekannt"}
        text = _kompakt(f"{u['zweck']} {u['name']}")
        name = _kompakt(u["name"])
        beste, punkte_beste, gruende_beste = None, 0, []
        for r in offene:
            punkte, gruende = 0, []
            nr = _kompakt(r["nr"])
            if len(nr) >= 5 and nr in text:
                punkte += 3
                gruende.append("Rechnungsnummer im Verwendungszweck")
            if abs(u["betrag"] - r["offen_betrag"]) < 0.005:
                punkte += 2
                gruende.append("Betrag stimmt")
            elif u["betrag"] < r["offen_betrag"] and punkte:
                gruende.append("Teilzahlung")
            woerter = [w for w in re.split(r"[\s,.&/-]+", (r["kunde"] or "").upper()) if len(w) >= 4
                       and w not in ("GMBH", "GBR", "FIRMA", "HERR", "FRAU")]
            if name and any(_kompakt(w) in name or _kompakt(w) in text for w in woerter):
                punkte += 1
                gruende.append("Name passt")
            if punkte > punkte_beste:
                beste, punkte_beste, gruende_beste = r, punkte, gruende
        if not beste or punkte_beste < 2:
            return None
        # sicher = Rechnungsnummer gefunden oder Betrag und Name passen; nur Betrag gleich = Vorschlag ohne Häkchen
        sicher = punkte_beste >= 3
        return {"rechnung_id": beste["id"], "nr": beste["nr"], "kunde": beste["kunde"], "offen": beste["offen_betrag"],
                "sicher": bool(sicher), "grund": ", ".join(gruende_beste),
                "ueberzahlung": runde(u["betrag"] - beste["offen_betrag"]) if u["betrag"] > beste["offen_betrag"] + 0.004 else 0}

    def _bank_liste(self, ids):
        offene = self._offene_rechnungen()
        liste = []
        for r in self.con.execute(f"SELECT * FROM bankumsaetze WHERE id IN ({','.join('?' * len(ids))}) ORDER BY datum, id", ids) if ids else []:
            u = dict(r)
            u["vorschlag"] = self._bank_vorschlag(u, offene) if u["status"] == "offen" else None
            liste.append(u)
        return {"umsaetze": liste, "offene_rechnungen": offene, "kategorien": KATEGORIEN}

    def kontoauszug_einlesen(self, inhalt_b64, dateiname=""):
        """Kontoauszug (CSV/CAMT, Base64) einlesen. Schon bekannte Umsätze werden erkannt und nicht doppelt angelegt."""
        import base64
        import hashlib
        try:
            daten = base64.b64decode(inhalt_b64 or "")
        except ValueError:
            raise ValueError("Die Datei konnte nicht gelesen werden.")
        if not daten:
            raise ValueError("Die Datei ist leer.")
        umsaetze = kontoauszug_lesen(daten, dateiname or "")
        if not umsaetze:
            raise ValueError("In der Datei wurden keine Umsätze gefunden.")
        jetzt = dt.datetime.now().isoformat(timespec="seconds")
        zaehler, ids, neu = {}, [], 0
        with self.con:
            for u in umsaetze:
                # ohne Verwendungszweck: CSV und CAMT derselben Bank schreiben ihn verschieden
                basis = f"{u['datum']}|{u['betrag']:.2f}|{_kompakt(u['name'])[:24]}"
                zaehler[basis] = zaehler.get(basis, 0) + 1
                schluessel = hashlib.sha1(f"{basis}#{zaehler[basis]}".encode()).hexdigest()
                cur = self.con.execute("INSERT OR IGNORE INTO bankumsaetze (schluessel, datum, betrag, name, iban, zweck, eingelesen, "
                                       "eingelesen_von) VALUES (?,?,?,?,?,?,?,?)", (schluessel, u["datum"], u["betrag"], u["name"],
                                                                                      u["iban"], u["zweck"], jetzt, self.benutzer))
                neu += cur.rowcount
                ids.append(self.con.execute("SELECT id FROM bankumsaetze WHERE schluessel=?", (schluessel,)).fetchone()[0])
        erg = self._bank_liste(ids)
        erg.update(neu=neu, bekannt=len(ids) - neu, von=min(u["datum"] for u in umsaetze), bis=max(u["datum"] for u in umsaetze))
        return erg

    def kontoauszug_offen(self):
        """Noch nicht zugeordnete Umsätze aus früher eingelesenen Kontoauszügen."""
        ids = [r[0] for r in self.con.execute("SELECT id FROM bankumsaetze WHERE status='offen'")]
        erg = self._bank_liste(ids)
        erg.update(neu=0, bekannt=len(ids))
        return erg

    def kontoauszug_buchen(self, aktionen):
        """aktionen: [{id, art: zahlung|ausgabe|ignorieren|offen, rechnung_id?, kategorie?, lieferant?}]"""
        erg = {"zahlungen": 0, "ausgaben": 0, "ignoriert": 0, "fehler": [], "details": []}
        for a in aktionen or []:
            u = self.con.execute("SELECT * FROM bankumsaetze WHERE id=?", (int(a.get("id") or 0),)).fetchone()
            if not u:
                continue
            u = dict(u)
            art = a.get("art")
            kurz = f"{datum_de(u['datum'])} {euro(u['betrag'])} {u['name'] or ''}".strip()
            try:
                if u["status"] in ("zahlung", "ausgabe") and art != "offen":
                    continue
                if art == "zahlung":
                    if u["betrag"] <= 0:
                        raise ValueError("Ein Abgang kann keiner Rechnung als Zahlung zugeordnet werden.")
                    r = self.rechnung(int(a.get("rechnung_id") or 0))
                    if not r:
                        raise ValueError("Bitte eine Rechnung wählen.")
                    notiz = ("Kontoauszug: " + " – ".join(t for t in (u["name"], u["zweck"]) if t))[:300]
                    zid = self.zahlung_erfassen(r["id"], {"datum": u["datum"], "betrag": u["betrag"], "art": "Überweisung", "notiz": notiz})
                    with self.con:
                        self.con.execute("UPDATE bankumsaetze SET status='zahlung', zahlung_id=?, info=?, erledigt_von=? WHERE id=?",
                                         (zid, f"Zahlung zu Rechnung {r['nr']}", self.benutzer, u["id"]))
                    erg["zahlungen"] += 1
                    erg["details"].append(f"{r['nr']}: {euro(u['betrag'])}")
                elif art == "ausgabe":
                    if u["betrag"] >= 0:
                        raise ValueError("Ein Eingang kann nicht als Ausgabe gebucht werden.")
                    aid = self.speichere_ausgabe({"datum": u["datum"], "betrag": -u["betrag"],
                                                  "lieferant": (a.get("lieferant") or u["name"] or "Unbekannt").strip(),
                                                  "beschreibung": (a.get("beschreibung") or u["zweck"] or "")[:200],
                                                  "kategorie": a.get("kategorie") or bank_kategorie(u["name"], u["zweck"]),
                                                  "zahlungsart": "Überweisung", "vorsteuer": 0})
                    with self.con:
                        self.con.execute("UPDATE bankumsaetze SET status='ausgabe', ausgabe_id=?, info=?, erledigt_von=? WHERE id=?",
                                         (aid, "Als Ausgabe gebucht", self.benutzer, u["id"]))
                    erg["ausgaben"] += 1
                    erg["details"].append(f"Ausgabe {u['name'] or ''} {euro(-u['betrag'])}".strip())
                elif art == "ignorieren":
                    with self.con:
                        self.con.execute("UPDATE bankumsaetze SET status='ignoriert', info=?, erledigt_von=? WHERE id=?",
                                         ("Privat / nicht relevant", self.benutzer, u["id"]))
                    erg["ignoriert"] += 1
                elif art == "offen" and u["status"] == "ignoriert":
                    with self.con:
                        self.con.execute("UPDATE bankumsaetze SET status='offen', info=NULL WHERE id=?", (u["id"],))
            except ValueError as ex:
                erg["fehler"].append(f"{kurz}: {ex}")
        return erg

    def jahre(self):
        js = {r[0] for r in self.con.execute(
            "SELECT DISTINCT substr(datum,1,4) FROM ausgaben UNION SELECT DISTINCT substr(datum,1,4) FROM rechnungen "
            "UNION SELECT DISTINCT substr(bezahlt_am,1,4) FROM rechnungen WHERE bezahlt_am IS NOT NULL") if r[0]}
        js.add(str(dt.date.today().year))
        return sorted(js, reverse=True)

    # ---- 3.25: Werte für die Anlage EÜR ----
    def euer_daten(self, jahr):
        """Einnahmen und Ausgaben eines Jahres nach Kennzahlen der Anlage EÜR, mit linearer AfA für Anschaffungen über 800 €."""
        jahr = int(jahr)
        e = self.einstellungen()
        ku = e.get("ku") == "1"
        j = str(jahr)
        kz111 = kz112 = kz140 = 0.0
        for z in self.con.execute("SELECT z.betrag, r.ku, r.netto, r.ust FROM zahlungen z JOIN v_rechnung r ON r.id=z.rechnung_id "
                                  "WHERE substr(z.datum,1,4)=?", (j,)):
            brutto_r = z["netto"] + z["ust"]
            ust = z["betrag"] * z["ust"] / brutto_r if brutto_r else 0
            if z["ku"]:
                kz111 += z["betrag"]
            else:
                kz112 += z["betrag"] - ust
                kz140 += ust
        einnahmen = [(kz, z, txt, runde(w)) for kz, z, txt, w in [
            ("111", 12, "Betriebseinnahmen als umsatzsteuerlicher Kleinunternehmer (§ 19 UStG)", kz111),
            ("112", 15, "Umsatzsteuerpflichtige Betriebseinnahmen (netto)", kz112),
            ("140", 17, "Vereinnahmte Umsatzsteuer", kz140)] if abs(w) >= 0.005]
        summe_ein = runde(kz111 + kz112 + kz140)

        posten, vorsteuer, n_ausgaben = {}, 0.0, 0
        for a in self.con.execute("SELECT kategorie, betrag, vorsteuer FROM ausgaben WHERE substr(datum,1,4)=? AND kategorie<>?",
                                  (j, ABSCHREIBUNG)):
            kz, txt, zeile_nr = EUER_KZ.get(a["kategorie"], _UEBRIGE)
            netto = a["betrag"] if ku else a["betrag"] - a["vorsteuer"]
            if not ku:
                vorsteuer += a["vorsteuer"]
            p = posten.setdefault(kz, {"kz": kz, "zeile": zeile_nr, "text": txt, "betrag": 0.0, "kategorien": set()})
            p["betrag"] += netto
            p["kategorien"].add(a["kategorie"])
            n_ausgaben += 1
        anlagen, afa_summe = [], 0.0
        for a in self.con.execute("SELECT * FROM ausgaben WHERE kategorie=? AND substr(datum,1,4)<=? ORDER BY datum, id",
                                  (ABSCHREIBUNG, j)):
            ak = runde(a["betrag"] if ku else a["betrag"] - a["vorsteuer"])
            if not ku and a["datum"][:4] == j:
                vorsteuer += a["vorsteuer"]
            nd = a["nutzungsdauer"] or NUTZUNGSDAUER_STANDARD
            vor, afa, rest = afa_jahr(ak, a["datum"], nd, jahr)
            if afa <= 0 and a["datum"][:4] != j:
                continue
            anlagen.append({"datum": a["datum"], "bezeichnung": " – ".join(t for t in (a["lieferant"], a["beschreibung"]) if t),
                            "ak": ak, "nd": nd, "afa_vor": vor, "afa": afa, "rest": rest, "beleg": bool(a["beleg_datei"])})
            afa_summe += afa
        if afa_summe:
            kz, txt, zeile_nr = EUER_KZ[ABSCHREIBUNG]
            posten[kz] = {"kz": kz, "zeile": zeile_nr, "text": txt, "betrag": afa_summe, "kategorien": {ABSCHREIBUNG}}
        if vorsteuer:
            posten["185"] = {"kz": "185", "zeile": 57, "text": "Gezahlte und abziehbare Vorsteuerbeträge", "betrag": vorsteuer,
                             "kategorien": set()}
        ausgaben = sorted(({**p, "betrag": runde(p["betrag"]), "kategorien": sorted(p["kategorien"])} for p in posten.values()),
                          key=lambda p: p["zeile"])
        summe_aus = runde(sum(p["betrag"] for p in ausgaben))
        umsatz = self.bericht_daten(j)
        fahrten_einlage = runde(self.con.execute("SELECT SUM(km*satz) FROM fahrten WHERE substr(datum,1,4)=?", (j,)).fetchone()[0] or 0)
        return {"jahr": j, "ku": ku, "fahrten_einlage": fahrten_einlage, "erstellt": dt.datetime.now().strftime("%d.%m.%Y %H:%M"), "einstellungen": e,
                "einnahmen": einnahmen, "summe_einnahmen": summe_ein, "ausgaben": ausgaben, "summe_ausgaben": summe_aus,
                "gewinn": runde(summe_ein - summe_aus), "anlagen": anlagen, "anzahl_ausgaben": n_ausgaben,
                "ohne_beleg": umsatz["ohne_beleg"], "umsatz_ergebnis": umsatz["ergebnis"],
                "abweichung": runde((summe_ein - summe_aus) - umsatz["ergebnis"])}

    # ---- Umsatzübersicht (Einnahmen-Überschuss-Rechnung) ----
    def bericht_daten(self, jahr):
        """Einnahmen nach Zahlungseingang (Zuflussprinzip), Ausgaben nach Zahlungsdatum – für das Jahr."""
        jahr = str(int(jahr))
        # Einnahmen = tatsächliche Zahlungseingänge (Erstattungen negativ); USt anteilig zur Rechnung
        ein = []
        for z in self.con.execute(
                "SELECT z.datum AS bezahlt_am, z.betrag, z.art, r.nr, r.datum, r.kunde, r.kdnr, r.netto, r.ust, r.storno_nr "
                "FROM zahlungen z JOIN v_rechnung r ON r.id=z.rechnung_id WHERE substr(z.datum,1,4)=? ORDER BY z.datum, r.nr", (jahr,)):
            z = dict(z)
            brutto_r = z["netto"] + z["ust"]
            anteil_ust = runde(z["betrag"] * z["ust"] / brutto_r) if brutto_r else 0
            ein.append({"nr": z["nr"], "datum": z["datum"], "bezahlt_am": z["bezahlt_am"], "kunde": z["kunde"], "kdnr": z["kdnr"],
                        "brutto": z["betrag"], "ust": anteil_ust, "netto": runde(z["betrag"] - anteil_ust), "art": z["art"],
                        "erstattung": z["betrag"] < 0})
        aus = [dict(r) for r in self.con.execute(
            "SELECT id, datum, lieferant, beschreibung, kategorie, betrag, vorsteuer, belegnr, beleg_datei, zahlungsart FROM ausgaben "
            "WHERE substr(datum,1,4)=? ORDER BY datum, id", (jahr,))]
        monate = []
        for m in range(1, 13):
            mm = f"{jahr}-{m:02d}"
            e = runde(sum(r["brutto"] for r in ein if r["bezahlt_am"].startswith(mm)))
            a = runde(sum(r["betrag"] for r in aus if r["datum"].startswith(mm)))
            monate.append({"monat": MONATE[m - 1], "einnahmen": e, "ausgaben": a, "ergebnis": runde(e - a)})
        kat = {}
        for r in aus:
            kat.setdefault(r["kategorie"], [0, 0, 0])
            kat[r["kategorie"]][0] += r["betrag"]
            kat[r["kategorie"]][1] += r["vorsteuer"]
            kat[r["kategorie"]][2] += 1
        kategorien = [{"kategorie": k, "summe": runde(v[0]), "vorsteuer": runde(v[1]), "anzahl": v[2]}
                      for k, v in sorted(kat.items(), key=lambda x: KATEGORIEN.index(x[0]) if x[0] in KATEGORIEN else 99)]
        q = lambda sql, *a: self.con.execute(sql, a).fetchone()[0] or 0
        summe_ein = runde(sum(r["brutto"] for r in ein))
        summe_aus = runde(sum(r["betrag"] for r in aus))
        return {
            "jahr": jahr,
            "erstellt": dt.datetime.now().strftime("%d.%m.%Y %H:%M"),
            "einstellungen": self.einstellungen(),
            "einnahmen": ein, "ausgaben": aus, "monate": monate, "kategorien": kategorien,
            "summe_einnahmen": summe_ein, "summe_ausgaben": summe_aus, "ergebnis": runde(summe_ein - summe_aus),
            "ust_einnahmen": runde(sum(r["ust"] for r in ein)), "vorsteuer": runde(sum(r["vorsteuer"] for r in aus)),
            "rechnungsausgang": runde(q("SELECT SUM(netto+ust) FROM v_rechnung WHERE status IN ('Versendet','Bezahlt') "
                                        "AND substr(datum,1,4)=?", jahr)),
            "offen_jahresende": runde(q("SELECT SUM(r.netto+r.ust - COALESCE((SELECT SUM(z.betrag) FROM zahlungen z WHERE "
                                        "z.rechnung_id=r.id AND substr(z.datum,1,4)<=?),0)) FROM v_rechnung r WHERE "
                                        "substr(r.datum,1,4)=? AND r.status IN ('Versendet','Bezahlt')", jahr, jahr)),
            "ohne_beleg": sum(1 for r in aus if not r["beleg_datei"] and not str(r["belegnr"] or "").startswith("FB-")),
            "bar_ein": runde(sum(r["brutto"] for r in ein if r["art"] == "Bar")),
            "bar_aus": runde(sum(r["betrag"] for r in aus if r.get("zahlungsart") == "Bar")),
        }

    # ---- Sicherung ----
    def sicherung(self, ziel_ordner=None, behalten=20):
        ziel_ordner = Path(ziel_ordner) if ziel_ordner else daten_ordner() / "Sicherungen"
        ziel_ordner.mkdir(parents=True, exist_ok=True)
        ziel = ziel_ordner / f"daten_{dt.datetime.now():%Y-%m-%d_%H-%M-%S}.db"
        bk = sqlite3.connect(ziel)
        with bk:
            self.con.backup(bk)
        bk.close()
        alle = sorted(ziel_ordner.glob("daten_*.db"))
        for alt in alle[:-behalten]:
            alt.unlink(missing_ok=True)
        return ziel


def oeffne_db(pfad=None, init=True):
    db = DB(pfad, init=init)
    if init:
        db._view()
    return db


# --------------------------------------------------------------------------
# PDF
# --------------------------------------------------------------------------
def _schriften():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    kandidaten = [
        (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf", r"C:\Windows\Fonts\ariali.ttf"),
        ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
         "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf"),
        ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
         "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf"),
    ]
    for r, b, i in kandidaten:
        if os.path.exists(r) and os.path.exists(b) and os.path.exists(i):
            if "RF" not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont("RF", r))
                pdfmetrics.registerFont(TTFont("RF-B", b))
                pdfmetrics.registerFont(TTFont("RF-I", i))
            return "RF", "RF-B", "RF-I"
    return "Helvetica", "Helvetica-Bold", "Helvetica-Oblique"


MONATE = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"]


def monatsordner(basis, datum_iso) -> Path:
    """basis/2026/11-November – Ablage nach Jahr und Monat."""
    d = dt.date.fromisoformat(datum_iso) if datum_iso else dt.date.today()
    p = Path(basis) / str(d.year) / f"{d.month:02d}-{MONATE[d.month - 1]}"
    p.mkdir(parents=True, exist_ok=True)
    return p


def pdf_dateiname(nr):
    return f"Rechnung_{re.sub(r'[^A-Za-z0-9_-]', '-', nr)}.pdf"


def pdf_ordner(e):
    o = (e.get("pdf_ordner") or "").strip()
    p = Path(o) if o else daten_ordner() / "Rechnungen"
    p.mkdir(parents=True, exist_ok=True)
    return p


def erzeuge_pdf(db: DB, rid) -> Path:
    """Rechnungs-PDF im eingestellten PDF-Ordner (Details: belege_pdf.py)."""
    import belege_pdf
    return belege_pdf.erzeuge_beleg_pdf(db, "Rechnung", rid, pdf_ordner(db.einstellungen()))


def erzeuge_bericht_pdf(d, ziel: Path) -> Path:
    """Umsatzübersicht (Einnahmen/Ausgaben) eines Jahres als druckbares PDF."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether, CondPageBreak
    from xml.sax.saxutils import escape as x

    N, B, I = _schriften()
    TEAL = colors.HexColor("#1F4E5F")
    GRAU = colors.HexColor("#6B7B83")
    HELL = colors.HexColor("#EEF4F5")
    LINIE = colors.HexColor("#C5D0D4")
    e = d["einstellungen"]
    ku = e.get("ku") == "1"
    jahr = d["jahr"]

    def st(f=N, s=9.5, **kw):
        return ParagraphStyle("x", fontName=f, fontSize=s, leading=s * 1.3, **kw)
    P = lambda t, **kw: Paragraph(t, st(**kw))
    R = lambda t, **kw: Paragraph(t, st(alignment=2, **kw))
    E = lambda v: x(euro(v))

    def tabelle(zeilen, breiten, summe=False, kopf=True):
        t = Table(zeilen, colWidths=[b * mm for b in breiten], repeatRows=1 if kopf else 0)
        stil = [("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 2.5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5), ("LINEBELOW", (0, 0), (-1, -1), 0.25, LINIE)]
        if kopf:
            stil += [("BACKGROUND", (0, 0), (-1, 0), HELL), ("LINEBELOW", (0, 0), (-1, 0), 0.8, TEAL)]
        if summe:
            stil += [("LINEABOVE", (0, -1), (-1, -1), 1, TEAL), ("BACKGROUND", (0, -1), (-1, -1), HELL)]
        t.setStyle(TableStyle(stil))
        return t

    def seite(c, doc):
        c.saveState()
        c.setFont(N, 7.5)
        c.setFillColor(GRAU)
        c.drawString(20 * mm, 12 * mm, f"Umsatzübersicht {jahr} – {e.get('firma') or ''} – erstellt am {d['erstellt']}")
        c.drawRightString(190 * mm, 12 * mm, f"Seite {doc.page}")
        c.restoreState()

    story = [P(x(e.get("firma") or ""), f=B, s=11, textColor=TEAL),
             P(x(" · ".join(v for v in [e.get("inhaber"), e.get("strasse"), e.get("plz_ort")] if v)), s=8.5, textColor=GRAU),
             P(x("Steuernummer: " + (e.get("steuernr") or "–")), s=8.5, textColor=GRAU),
             Spacer(1, 6 * mm),
             P(f"Umsatzübersicht {jahr}", f=B, s=20, textColor=colors.black),
             P(f"Einnahmen und Ausgaben vom 01.01.{jahr} bis 31.12.{jahr} · Einnahmen nach Zahlungseingang, "
               f"Ausgaben nach Zahlungsdatum", s=9, textColor=GRAU),
             Spacer(1, 6 * mm)]

    ergebnis_text = "Überschuss (Gewinn)" if d["ergebnis"] >= 0 else "Verlust"
    zus = [[P("Betriebseinnahmen", s=11), R(E(d["summe_einnahmen"]), s=11)],
           [P("Betriebsausgaben", s=11), R("− " + E(d["summe_ausgaben"]), s=11)],
           [P(ergebnis_text, f=B, s=13), R(E(d["ergebnis"]), f=B, s=13)]]
    t = Table(zus, colWidths=[110 * mm, 60 * mm])
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.8, TEAL), ("BACKGROUND", (0, 0), (-1, -1), HELL),
                           ("LINEABOVE", (0, 2), (-1, 2), 1, TEAL), ("TOPPADDING", (0, 0), (-1, -1), 6),
                           ("BOTTOMPADDING", (0, 0), (-1, -1), 6), ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8)]))
    story += [t, Spacer(1, 3 * mm)]
    if ku:
        story.append(P("Kleinunternehmer nach § 19 UStG – alle Beträge ohne Umsatzsteuer-Ausweis. "
                       f"Umsatzgrenzen: Vorjahr max. 25.000 €, laufendes Jahr max. 100.000 € "
                       f"(Einnahmen {jahr}: {E(d['summe_einnahmen'])}).", s=8.5, textColor=GRAU))
    else:
        story.append(P(f"Enthaltene Umsatzsteuer auf Einnahmen: {E(d['ust_einnahmen'])} · "
                       f"Vorsteuer aus Ausgaben: {E(d['vorsteuer'])} · Beträge brutto.", s=8.5, textColor=GRAU))
    story.append(Spacer(1, 6 * mm))

    # Monatsübersicht
    z = [[P("<b>Monat</b>"), R("<b>Einnahmen</b>"), R("<b>Ausgaben</b>"), R("<b>Ergebnis</b>")]]
    for m in d["monate"]:
        z.append([P(m["monat"]), R(E(m["einnahmen"])), R(E(m["ausgaben"])), R(E(m["ergebnis"]))])
    z.append([P("<b>Summe</b>"), R(f"<b>{E(d['summe_einnahmen'])}</b>"), R(f"<b>{E(d['summe_ausgaben'])}</b>"),
              R(f"<b>{E(d['ergebnis'])}</b>")])
    story += [KeepTogether([P("Übersicht nach Monaten", f=B, s=12, textColor=TEAL), Spacer(1, 2 * mm),
                            tabelle(z, [55, 38, 38, 39], summe=True)]), Spacer(1, 7 * mm)]

    # Ausgaben nach Kategorie
    z = [[P("<b>Kategorie</b>"), R("<b>Anzahl</b>"), R("<b>Betrag</b>")] + ([] if ku else [R("<b>darin USt</b>")])]
    for k in d["kategorien"]:
        z.append([P(x(k["kategorie"])), R(str(k["anzahl"])), R(E(k["summe"]))] + ([] if ku else [R(E(k["vorsteuer"]))]))
    if not d["kategorien"]:
        z.append([P("Keine Ausgaben erfasst.", textColor=GRAU), "", ""] + ([] if ku else [""]))
    z.append([P("<b>Summe</b>"), R(str(len(d["ausgaben"]))), R(f"<b>{E(d['summe_ausgaben'])}</b>")] +
             ([] if ku else [R(f"<b>{E(d['vorsteuer'])}</b>")]))
    story += [KeepTogether([P("Ausgaben nach Kategorie", f=B, s=12, textColor=TEAL), Spacer(1, 2 * mm),
                            tabelle(z, [100, 20, 50] if ku else [80, 20, 35, 35], summe=True)]), Spacer(1, 5 * mm)]

    hinweise = [f"Rechnungsausgang {jahr} (nach Rechnungsdatum, ohne Stornos): {E(d['rechnungsausgang'])}",
                f"Offene Forderungen aus {jahr} zum 31.12.{jahr}: {E(d['offen_jahresende'])}"]
    if d.get("bar_ein") or d.get("bar_aus"):
        hinweise.append(f"Davon bar: Einnahmen {E(d['bar_ein'])}, Ausgaben {E(d['bar_aus'])}")
    if d["ohne_beleg"]:
        hinweise.append(f"<font color='#B3261E'>{d['ohne_beleg']} Ausgabe(n) ohne hinterlegten Beleg – bitte Belege ergänzen.</font>")
    story += [P("<br/>".join(hinweise), s=8.5, textColor=GRAU), Spacer(1, 8 * mm)]

    # Einzelaufstellungen
    z = [[P("<b>Eingang am</b>"), P("<b>Rechnung</b>"), P("<b>Kunde</b>"), P("<b>Zahlungsart</b>"), R("<b>Betrag</b>")]]
    for r in d["einnahmen"]:
        z.append([P(datum_de(r["bezahlt_am"])), P(x(r["nr"]) + ("<br/><font size=7.5>Erstattung</font>" if r.get("erstattung") else "")),
                  P(x(r["kunde"])), P(x(r.get("art") or ""), s=8.5), R(E(r["brutto"]))])
    if not d["einnahmen"]:
        z.append([P("Keine Zahlungseingänge.", textColor=GRAU), "", "", "", ""])
    z.append([P("<b>Summe</b>"), "", "", "", R(f"<b>{E(d['summe_einnahmen'])}</b>")])
    story += [CondPageBreak(45 * mm), P("Einnahmen – Einzelaufstellung", f=B, s=12, textColor=TEAL), Spacer(1, 2 * mm),
              tabelle(z, [24, 28, 68, 24, 26], summe=True), Spacer(1, 8 * mm)]

    z = [[P("<b>Datum</b>"), P("<b>Beleg-Nr.</b>"), P("<b>Lieferant / Beschreibung</b>"), P("<b>Kategorie</b>"),
          P("<b>Beleg</b>"), R("<b>Betrag</b>")]]
    for r in d["ausgaben"]:
        text = f"<b>{x(r['lieferant'])}</b>" + (f"<br/>{x(r['beschreibung'])}" if r["beschreibung"] else "")
        z.append([P(datum_de(r["datum"])), P(x(r["belegnr"] or ""), s=8.5), P(text), P(x(r["kategorie"]), s=8.5),
                  P("ja" if r["beleg_datei"] else "<font color='#B3261E'>fehlt</font>", s=8.5), R(E(r["betrag"]))])
    if not d["ausgaben"]:
        z.append([P("Keine Ausgaben erfasst.", textColor=GRAU), "", "", "", "", ""])
    z.append([P("<b>Summe</b>"), "", "", "", "", R(f"<b>{E(d['summe_ausgaben'])}</b>")])
    story += [CondPageBreak(45 * mm), P("Ausgaben – Einzelaufstellung", f=B, s=12, textColor=TEAL), Spacer(1, 2 * mm),
              tabelle(z, [21, 21, 58, 34, 13, 23], summe=True), Spacer(1, 8 * mm),
              P("Diese Übersicht ist eine Zusammenstellung aus der 3D-Druck-Verwaltung und dient als Grundlage für die "
                "Anlage EÜR bzw. für die Steuerberatung. Die Steuererklärung selbst wird elektronisch über ELSTER abgegeben. "
                "Anschaffungen über 800 € netto werden in der Regel über mehrere Jahre abgeschrieben.", s=8, textColor=GRAU)]

    ziel = Path(ziel)
    doc = SimpleDocTemplate(str(ziel), pagesize=A4, leftMargin=20 * mm, rightMargin=20 * mm, topMargin=18 * mm,
                            bottomMargin=20 * mm, title=f"Umsatzübersicht {jahr}", author=e.get("inhaber") or INHABER_NAME)
    doc.build(story, onFirstPage=seite, onLaterPages=seite)
    return ziel


def bericht_csv(d) -> str:
    """Einnahmen und Ausgaben als CSV (Semikolon, für Excel), z. B. für die Steuerberatung."""
    q = lambda v: '"' + str(v if v is not None else "").replace('"', '""') + '"'
    zeilen = [";".join(q(v) for v in ["Art", "Datum", "Beleg/Rechnung", "Kunde/Lieferant", "Beschreibung", "Kategorie",
                                         "Betrag brutto", "darin USt", "Beleg vorhanden"])]
    for r in d["einnahmen"]:
        zeilen.append(";".join(q(v) for v in ["Erstattung" if r.get("erstattung") else "Einnahme", datum_de(r["bezahlt_am"]), r["nr"],
                                              r["kunde"], f"Rechnung vom {datum_de(r['datum'])} ({r.get('art', '')})",
                                              "Erlöse", zahl_de(r["brutto"]), zahl_de(r["ust"]), "ja"]))
    for r in d["ausgaben"]:
        zeilen.append(";".join(q(v) for v in ["Ausgabe", datum_de(r["datum"]), r["belegnr"], r["lieferant"],
                                              (r["beschreibung"] or "") + (f" ({r['zahlungsart']})" if r.get("zahlungsart") else ""),
                                              r["kategorie"], zahl_de(r["betrag"]), zahl_de(r["vorsteuer"]),
                                              "ja" if r["beleg_datei"] else "nein"]))
    return "\ufeff" + "\r\n".join(zeilen)


def erzeuge_euer_pdf(d, ziel: Path) -> Path:
    """3.25: Zusammenstellung für die Anlage EÜR (Kennzahlen, Anlagenverzeichnis, Hinweise) als PDF."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether, CondPageBreak
    from xml.sax.saxutils import escape as x

    N, B, I = _schriften()
    TEAL, GRAU, HELL, LINIE = (colors.HexColor(c) for c in ("#1F4E5F", "#6B7B83", "#EEF4F5", "#C5D0D4"))
    ROT = colors.HexColor("#B3261E")
    e, jahr = d["einstellungen"], d["jahr"]
    st = lambda f=N, s=9.5, **kw: ParagraphStyle("x", fontName=f, fontSize=s, leading=s * 1.3, **kw)
    P = lambda t, **kw: Paragraph(t, st(**kw))
    R = lambda t, **kw: Paragraph(t, st(alignment=2, **kw))
    E = lambda v: x(euro(v))

    def tabelle(zeilen, breiten, summe=False):
        t = Table(zeilen, colWidths=[b * mm for b in breiten], repeatRows=1)
        stil = [("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ("LINEBELOW", (0, 0), (-1, -1), 0.25, LINIE), ("BACKGROUND", (0, 0), (-1, 0), HELL),
                ("LINEBELOW", (0, 0), (-1, 0), 0.8, TEAL)]
        if summe:
            stil += [("LINEABOVE", (0, -1), (-1, -1), 1, TEAL), ("BACKGROUND", (0, -1), (-1, -1), HELL)]
        t.setStyle(TableStyle(stil))
        return t

    def seite(c, doc):
        c.saveState()
        c.setFont(N, 7.5)
        c.setFillColor(GRAU)
        c.drawString(20 * mm, 12 * mm, f"Werte für die Anlage EÜR {jahr} – {e.get('firma') or ''} – erstellt am {d['erstellt']}")
        c.drawRightString(190 * mm, 12 * mm, f"Seite {doc.page}")
        c.restoreState()

    kopf = [P("<b>Zeile*</b>"), P("<b>Kz</b>"), P("<b>Bezeichnung</b>"), R("<b>Betrag</b>")]
    story = [P(x(e.get("firma") or ""), f=B, s=11, textColor=TEAL),
             P(x(" · ".join(v for v in [e.get("inhaber"), e.get("strasse"), e.get("plz_ort")] if v)), s=8.5, textColor=GRAU),
             P(x("Steuernummer: " + (e.get("steuernr") or "–")), s=8.5, textColor=GRAU), Spacer(1, 6 * mm),
             P(f"Werte für die Anlage EÜR {jahr}", f=B, s=20, textColor=colors.black),
             P(f"Einnahmenüberschussrechnung 01.01.–31.12.{jahr} · Zuflussprinzip · "
               + ("Kleinunternehmer (§ 19 UStG), Beträge brutto" if d["ku"] else "Beträge netto, Umsatzsteuer gesondert"),
               s=9, textColor=GRAU), Spacer(1, 6 * mm)]

    z = [kopf] + [[P(str(zl)), P(kz), P(x(txt)), R(E(w))] for kz, zl, txt, w in d["einnahmen"]]
    if not d["einnahmen"]:
        z.append([P(""), P(""), P("Keine Zahlungseingänge im Jahr.", textColor=GRAU), R(E(0))])
    z.append([P("23"), P("159"), P("<b>Summe Betriebseinnahmen</b>"), R(f"<b>{E(d['summe_einnahmen'])}</b>")])
    story += [KeepTogether([P("Betriebseinnahmen", f=B, s=12, textColor=TEAL), Spacer(1, 2 * mm),
                            tabelle(z, [16, 14, 110, 30], summe=True)]), Spacer(1, 7 * mm)]

    z = [kopf]
    for p in d["ausgaben"]:
        unter = f"<br/><font size=7.5 color='#6B7B83'>{x(', '.join(p['kategorien']))}</font>" if p["kategorien"] else ""
        z.append([P(str(p["zeile"])), P(p["kz"]), P(x(p["text"]) + unter), R(E(p["betrag"]))])
    if not d["ausgaben"]:
        z.append([P(""), P(""), P("Keine Ausgaben erfasst.", textColor=GRAU), R(E(0))])
    z.append([P("75"), P("199"), P("<b>Summe Betriebsausgaben</b>"), R(f"<b>{E(d['summe_ausgaben'])}</b>")])
    story += [KeepTogether([P("Betriebsausgaben", f=B, s=12, textColor=TEAL), Spacer(1, 2 * mm),
                            tabelle(z, [16, 14, 110, 30], summe=True)]), Spacer(1, 6 * mm)]

    erg = "Gewinn" if d["gewinn"] >= 0 else "Verlust"
    t = Table([[P("Summe Betriebseinnahmen", s=11), R(E(d["summe_einnahmen"]), s=11)],
               [P("Summe Betriebsausgaben", s=11), R("− " + E(d["summe_ausgaben"]), s=11)],
               [P(f"{erg} (Übertrag in die Anlage G)", f=B, s=12), R(E(d["gewinn"]), f=B, s=13)]],
              colWidths=[120 * mm, 50 * mm])
    t.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.8, TEAL), ("BACKGROUND", (0, 0), (-1, -1), HELL),
                           ("LINEABOVE", (0, 2), (-1, 2), 1, TEAL), ("TOPPADDING", (0, 0), (-1, -1), 6),
                           ("BOTTOMPADDING", (0, 0), (-1, -1), 6), ("LEFTPADDING", (0, 0), (-1, -1), 8),
                           ("RIGHTPADDING", (0, 0), (-1, -1), 8)]))
    story += [KeepTogether([t]), Spacer(1, 2 * mm),
              P("* Zeilennummern laut Formular 2025 – sie können sich von Jahr zu Jahr verschieben. In ELSTER zählt die "
                "Kennzahl (Kz).", s=8, textColor=GRAU), Spacer(1, 7 * mm)]

    if d["anlagen"]:
        z = [[P("<b>Gekauft</b>"), P("<b>Wirtschaftsgut</b>"), R("<b>Anschaffung</b>"), R("<b>ND</b>"), R("<b>AfA bis Vorjahr</b>"),
              R(f"<b>AfA {jahr}</b>"), R("<b>Rest 31.12.</b>")]]
        for a in d["anlagen"]:
            z.append([P(datum_de(a["datum"]), s=8.5), P(x(a["bezeichnung"]), s=8.5), R(E(a["ak"]), s=8.5), R(f"{a['nd']} J.", s=8.5),
                      R(E(a["afa_vor"]), s=8.5), R(E(a["afa"]), s=8.5), R(E(a["rest"]), s=8.5)])
        z.append([P("<b>Summe</b>"), "", R(f"<b>{E(sum(a['ak'] for a in d['anlagen']))}</b>", s=8.5), "", "",
                  R(f"<b>{E(sum(a['afa'] for a in d['anlagen']))}</b>", s=8.5),
                  R(f"<b>{E(sum(a['rest'] for a in d['anlagen']))}</b>", s=8.5)])
        story += [CondPageBreak(50 * mm), P("Anlagenverzeichnis (Anschaffungen über 800 € netto)", f=B, s=12, textColor=TEAL),
                  Spacer(1, 2 * mm), tabelle(z, [20, 54, 22, 12, 22, 20, 20], summe=True), Spacer(1, 1.5 * mm),
                  P("Lineare Abschreibung, im Anschaffungsjahr monatsgenau. ND = Nutzungsdauer (beim Erfassen der Ausgabe "
                    "einstellbar). Diese Werte gehören zusätzlich in die Anlage AVEÜR.", s=8, textColor=GRAU), Spacer(1, 7 * mm)]

    hinweise = ["<b>Nicht im Programm erfasst</b> – bei Bedarf selbst in ELSTER ergänzen: Homeoffice-Tagespauschale (Kz 163), "
                "private Nutzung betrieblicher Sachen und für dich selbst gedruckte Teile (Sachentnahme, Kz 108), "
                "private Kfz-Nutzung (Kz 106)" + ("" if d["ku"] else ", an das Finanzamt gezahlte bzw. erstattete "
                                                                      "Umsatzsteuer (Kz 186 / Kz 141)") + ".",
                "Strom, Büromaterial und Sonstiges stehen unter den übrigen Betriebsausgaben (Kz 183). Fahrtkosten mit dem "
                "privaten Auto (0,30 € je km) gehören zu Kz 147."]
    if d.get("fahrten_einlage"):
        hinweise.append(f"Die Fahrtkosten aus dem Fahrtenbuch ({E(d['fahrten_einlage'])}) hast du privat bezahlt. In ELSTER "
                        "stehen sie unter Kz 147 und – je nach Formular – zusätzlich als Sach-Einlage (Kz 123). "
                        "Das Fahrtenbuch-PDF des Jahres ist der Nachweis.")
    if d["abweichung"]:
        hinweise.append(f"Der Gewinn weicht um {E(d['abweichung'])} von der Umsatzübersicht ab, weil Anschaffungen über "
                        "800 € hier nicht sofort, sondern über die Nutzungsdauer abgeschrieben werden.")
    if d["ohne_beleg"]:
        hinweise.append(f"<font color='#B3261E'>{d['ohne_beleg']} Ausgabe(n) ohne hinterlegten Beleg – bitte ergänzen.</font>")
    hinweise.append("Diese Zusammenstellung ist eine Ausfüllhilfe und ersetzt keine Steuerberatung. Abgabe der Anlage EÜR "
                    "elektronisch über ELSTER.")
    story += [KeepTogether([P("Hinweise", f=B, s=12, textColor=TEAL), Spacer(1, 2 * mm)] +
                           [P("• " + h, s=8.8, textColor=colors.HexColor("#33424A"), spaceAfter=3) for h in hinweise])]
    ziel = Path(ziel)
    doc = SimpleDocTemplate(str(ziel), pagesize=A4, leftMargin=20 * mm, rightMargin=20 * mm, topMargin=18 * mm,
                            bottomMargin=20 * mm, title=f"Anlage EÜR {jahr}", author=e.get("inhaber") or INHABER_NAME)
    doc.build(story, onFirstPage=seite, onLaterPages=seite)
    return ziel



def erzeuge_fahrtenbuch_pdf(d, ziel: Path) -> Path:
    """3.28: Fahrtenbuch der Geschäftsfahrten eines Jahres (Nachweis für die km-Pauschale) als PDF."""
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether
    from xml.sax.saxutils import escape as x

    N, B, I = _schriften()
    TEAL, GRAU, HELL, LINIE = (colors.HexColor(c) for c in ("#1F4E5F", "#6B7B83", "#EEF4F5", "#C5D0D4"))
    e, jahr = d["einstellungen"], d["jahr"]
    st = lambda f=N, s=8.8, **kw: ParagraphStyle("x", fontName=f, fontSize=s, leading=s * 1.3, **kw)
    P = lambda t, **kw: Paragraph(t, st(**kw))
    R = lambda t, **kw: Paragraph(t, st(alignment=2, **kw))

    def tabelle(zeilen, breiten, summe=False):
        t = Table(zeilen, colWidths=[b * mm for b in breiten], repeatRows=1)
        stil = [("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 2.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
                ("LINEBELOW", (0, 0), (-1, -1), 0.25, LINIE), ("BACKGROUND", (0, 0), (-1, 0), HELL),
                ("LINEBELOW", (0, 0), (-1, 0), 0.8, TEAL)]
        if summe:
            stil += [("LINEABOVE", (0, -1), (-1, -1), 1, TEAL), ("BACKGROUND", (0, -1), (-1, -1), HELL)]
        t.setStyle(TableStyle(stil))
        return t

    def seite(c, doc):
        c.saveState()
        c.setFont(N, 7.5)
        c.setFillColor(GRAU)
        c.drawString(15 * mm, 10 * mm, f"Fahrtenbuch {jahr} – {e.get('firma') or ''} – erstellt am {d['erstellt']}")
        c.drawRightString(282 * mm, 10 * mm, f"Seite {doc.page}")
        c.restoreState()

    story = [P(x(e.get("firma") or ""), f=B, s=11, textColor=TEAL),
             P(x(" · ".join(v for v in [e.get("inhaber"), e.get("strasse"), e.get("plz_ort")] if v)), s=8.5, textColor=GRAU),
             Spacer(1, 4 * mm), P(f"Fahrtenbuch {jahr} – Geschäftsfahrten mit dem privaten Pkw", f=B, s=18, textColor=colors.black),
             P("Start und Ende jeder Fahrt: Betriebssitz" + (f" ({x(e.get('strasse') or '')}, {x(e.get('plz_ort') or '')})"
                                                              if e.get("strasse") else "")
               + ". Kilometer = gefahrene Strecke, bei Hin- und Rückfahrt doppelt.", s=9, textColor=GRAU), Spacer(1, 5 * mm)]
    z = [[P("<b>Nr.</b>"), P("<b>Datum</b>"), P("<b>Ziel</b>"), P("<b>Zweck / Anlass</b>"), P("<b>Strecke</b>"), R("<b>km</b>"),
          R("<b>€/km</b>"), R("<b>Betrag</b>")]]
    for i, f in enumerate(d["fahrten"], 1):
        anlass = x(f["zweck"])
        if f.get("beleg_nr"):
            anlass += f" · {'Rechnung' if f['art'] == 'rechnung' else 'Angebot'} {x(f['beleg_nr'])}"
        if f.get("notiz"):
            anlass += f"<br/><font size=7.5 color='#6B7B83'>{x(f['notiz'])}</font>"
        z.append([P(str(i)), P(datum_de(f["datum"])), P(x(f["ziel"])), P(anlass),
                  P("hin und zurück" if f["hin_zurueck"] else "einfach"), R(zahl_de(f["km"], 1)),
                  R(zahl_de(f["satz"], 2)), R(x(euro(f["betrag"])))])
    if not d["fahrten"]:
        z.append([P(""), P(""), P("Keine Fahrten im Jahr.", textColor=GRAU), "", "", "", "", ""])
    z.append([P(""), P(""), P(f"<b>Summe {len(d['fahrten'])} Fahrten</b>"), "", "", R(f"<b>{zahl_de(d['km'], 1)}</b>"), "",
              R(f"<b>{x(euro(d['betrag']))}</b>")])
    story += [tabelle(z, [10, 20, 78, 70, 24, 18, 16, 22], summe=True), Spacer(1, 6 * mm)]
    if d["monate"]:
        zm = [[P("<b>Monat</b>"), R("<b>Fahrten</b>"), R("<b>km</b>"), R("<b>Fahrtkosten</b>")]]
        zm += [[P(m["monat"]), R(str(m["anzahl"])), R(zahl_de(m["km"], 1)), R(x(euro(m["betrag"])))] for m in d["monate"]]
        zm.append([P("<b>Jahr</b>"), R(f"<b>{len(d['fahrten'])}</b>"), R(f"<b>{zahl_de(d['km'], 1)}</b>"),
                   R(f"<b>{x(euro(d['betrag']))}</b>")])
        story += [KeepTogether([P("Je Monat (als Ausgabe „Fahrtkosten“ gebucht)", f=B, s=11, textColor=TEAL), Spacer(1, 2 * mm),
                                tabelle(zm, [40, 25, 25, 30], summe=True)]), Spacer(1, 5 * mm)]
    story.append(P("Pauschale für betriebliche Fahrten mit dem privaten Pkw je gefahrenem Kilometer. Die Summe ist als "
                   "Betriebsausgabe (Anlage EÜR Kz 147) gebucht. Fahrten zwischen Wohnung und Betrieb gehören nicht hierher.",
                   s=8, textColor=GRAU))
    ziel = Path(ziel)
    doc = SimpleDocTemplate(str(ziel), pagesize=landscape(A4), leftMargin=15 * mm, rightMargin=15 * mm, topMargin=14 * mm,
                            bottomMargin=16 * mm, title=f"Fahrtenbuch {jahr}", author=e.get("inhaber") or INHABER_NAME)
    doc.build(story, onFirstPage=seite, onLaterPages=seite)
    return ziel


def datev_csv(d) -> bytes:
    """DATEV-Buchungsstapel (EXTF, Version 700) – Spalten Umsatz bis Buchungstext. Kodierung Windows-1252, Trenner Semikolon."""
    jetzt = dt.datetime.now().strftime("%Y%m%d%H%M%S") + "000"
    j = d["jahr"]
    q = lambda t: '"' + str(t or "").replace('"', "'") + '"'
    kopf = ["EXTF", 700, 21, q("Buchungsstapel"), 13, jetzt, "", q("RE"), q(""), q(""), d["berater"] or "", d["mandant"] or "",
            f"{j}0101", 4, f"{j}0101", f"{j}1231", q(f"Druckverwaltung {j}"), q(""), 1, 0, 0, q("EUR"), "", q(""), "", "",
            q(d["skr"]), "", "", q(""), q("")]
    kopf[0] = q("EXTF")
    spalten = ["Umsatz (ohne Soll/Haben-Kz)", "Soll/Haben-Kennzeichen", "WKZ Umsatz", "Kurs", "Basis-Umsatz", "WKZ Basis-Umsatz",
               "Konto", "Gegenkonto (ohne BU-Schlüssel)", "BU-Schlüssel", "Belegdatum", "Belegfeld 1", "Belegfeld 2", "Skonto",
               "Buchungstext"]
    zeilen = [";".join(str(x) for x in kopf), ";".join(spalten)]
    for z in d["zeilen"]:
        tag = z["datum"][8:10] + z["datum"][5:7]
        zeilen.append(";".join([f"{z['betrag']:.2f}".replace(".", ","), q("S"), q("EUR"), "", "", q(""), z["soll"], z["haben"],
                                q(z["bu"]), tag, q(z["beleg"][:36]), q(""), "", q(z["text"])]))
    return ("\r\n".join(zeilen) + "\r\n").encode("cp1252", "replace")


def einnahmen_ausgaben_csv(d) -> bytes:
    """Einfache Liste für jede Steuerberatung: eine Zeile je Zahlungseingang und Ausgabe."""
    import csv
    import io
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";", lineterminator="\r\n")
    w.writerow(["Datum", "Art", "Betrag", "Kategorie", "Kunde / Lieferant", "Beleg", "Text", "Konto (Vorschlag)", "Gegenkonto", "BU"])
    for z in d["zeilen"]:
        w.writerow([datum_de(z["datum"]), z["art"], f"{z['betrag']:.2f}".replace(".", ","), z["kategorie"], z["kunde"], z["beleg"],
                    z["text"], z["soll"], z["haben"], z["bu"]])
    return ("﻿" + buf.getvalue()).encode("utf-8")

def oeffne_datei(pfad):
    if sys.platform.startswith("win"):
        os.startfile(str(pfad))
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(pfad)])
    else:
        subprocess.Popen(["xdg-open", str(pfad)])


# --------------------------------------------------------------------------
# E-Mail über Outlook (klassisches Outlook für Windows, per PowerShell-COM)
# --------------------------------------------------------------------------
PS_SKRIPT = r"""
param([string]$JsonPfad)
$ErrorActionPreference = 'Stop'
try {
  $d = Get-Content -Raw -Encoding UTF8 -LiteralPath $JsonPfad | ConvertFrom-Json
  $ol = New-Object -ComObject Outlook.Application
  $m = $ol.CreateItem(0)
  $m.To = $d.an
  $m.Subject = $d.betreff
  $m.Display()
  $sig = [string]$m.HTMLBody
  $i = $sig.IndexOf('<body')
  if ($i -ge 0) {
    $j = $sig.IndexOf('>', $i)
    $m.HTMLBody = $sig.Substring(0, $j + 1) + $d.html + $sig.Substring($j + 1)
  } else {
    $m.HTMLBody = $d.html + $sig
  }
  foreach ($a in @($d.anhaenge)) { [void]$m.Attachments.Add([string]$a) }
  exit 0
} catch {
  [Console]::Error.WriteLine($_.Exception.Message)
  exit 1
}
"""


ABSENDER_SCHLUESSEL = {"Rechnung": "mail_von_rechnung", "Stornorechnung": "mail_von_rechnung", "Zahlung": "mail_von_zahlung", "Versand": "mail_von_versand", "Brief": "mail_von_brief",
                       "Angebot": "mail_von_angebot", "Mahnung": "mail_von_mahnung"}


def absender_mail(e, art):
    """Absender-Adresse für eine Belegart (Rechnung/Stornorechnung/Angebot/Mahnung); leer = allgemeine E-Mail."""
    return (e.get(ABSENDER_SCHLUESSEL.get(art, "")) or "").strip() or (e.get("email") or "").strip()


def mail_texte(db: DB, rid):
    e = db.einstellungen()
    r = db.rechnung(rid)
    k = db.kunde(r["kunde_id"])
    name = (k["ansprechpartner"] or "").strip() or k["name"]
    ersetz = {"{NR}": r["nr"], "{NAME}": name, "{BETRAG}": euro(r["brutto"]),
              "{FAELLIG}": datum_de(r["faellig"]), "{FIRMA}": e["firma"], "{INHABER}": e["inhaber"],
              "{ANSPRECHPARTNER}": (ansprechpartner_von(r) or {}).get("name") or e["inhaber"]}
    betreff, text = e["mail_betreff"], e["mail_text"]
    for a, b in ersetz.items():
        betreff = betreff.replace(a, b or "")
        text = text.replace(a, b or "")
    return (k["email"] or "").strip(), betreff, text


def sende_mit_outlook(an, betreff, text, anhang):
    """Öffnet eine Outlook-Mail mit Anhang (eine Datei oder eine Liste) zur Kontrolle. Gibt (ok, fehlermeldung) zurück."""
    anhaenge = [str(a) for a in (anhang if isinstance(anhang, (list, tuple)) else [anhang])]
    if not sys.platform.startswith("win"):
        return False, "Outlook-Versand ist nur unter Windows möglich."
    from html import escape
    html = "<div style=\"font-family:Arial,sans-serif;font-size:11pt\">" + \
           escape(text).replace("\n", "<br>") + "</div><br>"
    tmp = Path(tempfile.mkdtemp(prefix="dv_"))
    (tmp / "mail.json").write_text(json.dumps({"an": an, "betreff": betreff, "html": html, "anhaenge": anhaenge},
                                              ensure_ascii=True), encoding="utf-8")
    (tmp / "mail.ps1").write_text(PS_SKRIPT, encoding="utf-8-sig")
    try:
        p = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                            str(tmp / "mail.ps1"), str(tmp / "mail.json")],
                           capture_output=True, text=True, timeout=120,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if p.returncode == 0:
            return True, ""
        return False, (p.stderr or p.stdout or "Unbekannter Fehler").strip()
    except Exception as ex:
        return False, str(ex)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def mailto_fallback(an, betreff, text, anhang):
    from urllib.parse import quote
    url = f"mailto:{an}?subject={quote(betreff)}&body={quote(text)}"
    import webbrowser
    webbrowser.open(url)
    if sys.platform.startswith("win"):
        erste = anhang[0] if isinstance(anhang, (list, tuple)) else anhang
        subprocess.Popen(["explorer", "/select,", str(erste)])
