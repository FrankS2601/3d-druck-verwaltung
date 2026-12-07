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

STANDARD_EINSTELLUNGEN = {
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
    "mail_text_mahnung": "Guten Tag {NAME},\n\nsicher ist es Ihrer Aufmerksamkeit entgangen: Die Rechnung {RECHNUNG} "
                         "über {BETRAG} ist noch offen. Anbei erhalten Sie die {STUFE} als PDF. Bitte überweisen Sie den "
                         "offenen Betrag bis zum {FRIST}.\n\nSollte sich Ihre Zahlung mit diesem Schreiben überschnitten haben, "
                         "betrachten Sie es bitte als gegenstandslos.\n\nViele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}",
}

ZAHLUNGSARTEN = ["Überweisung", "Bar", "PayPal", "Karte / EC", "Sonstiges"]
MAHNSTUFEN = {1: "Zahlungserinnerung", 2: "1. Mahnung", 3: "2. Mahnung"}
ANGEBOT_STATUS = ["Entwurf", "Versendet", "Angenommen", "Abgelehnt"]
VERBRAUCH_GRUENDE = ["Fehldruck", "Testdruck", "Eigenbedarf", "Muster / Werbung", "Sonstiges"]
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


def bambu_3mf_lesen(daten: bytes, dateiname="") -> dict:
    """Liest aus einer gesliceten Bambu-Studio-Datei (.3mf bzw. .gcode.3mf) je Druckplatte Druckzeit, Gewicht und Filamente."""
    import io
    import zipfile
    import xml.etree.ElementTree as ET
    try:
        z = zipfile.ZipFile(io.BytesIO(daten))
    except zipfile.BadZipFile:
        raise ValueError("Das ist keine 3MF-Datei aus Bambu Studio.")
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
    def wert(muster):
        m = re.search(muster, text, re.I | re.M)
        return m.group(1).strip() if m else ""
    d = {}
    zeit = wert(r"total estimated time:\s*([^;\n]+)") or wert(r"estimated printing time[^=:]*[=:]\s*([^;\n]+)") \
        or wert(r"model printing time:\s*([^;\n]+)")
    d["sek"] = _sekunden_aus_text(zeit)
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
    "Sonstiges",
]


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
                               ("ansprechpartner", "TEXT")],
                "kunden": [("logo", "INTEGER"), ("erechnung", "INTEGER DEFAULT 0"), ("anonymisiert", "TEXT")],
                "ausgaben": [("zahlungsart", "TEXT DEFAULT 'Überweisung'")],
                # 3.1: Modell / Lizenz je Position (nur intern, steht nicht auf Rechnung oder Angebot)
                "positionen": [("lizenz", "TEXT")],
                "angebot_positionen": [("lizenz", "TEXT")],
                # 3.3: Ansprechpartner – Telefon/E-Mail je Benutzer, Stand beim Anlegen je Beleg (JSON)
                "benutzer": [("telefon", "TEXT"), ("email", "TEXT")],
                "angebote": [("ansprechpartner", "TEXT")],
            }
            for tabelle, liste in neue_spalten.items():
                vorhanden = {r[1] for r in self.con.execute(f"PRAGMA table_info({tabelle})")}
                for sp, typ in liste:
                    if sp not in vorhanden:
                        self.con.execute(f"ALTER TABLE {tabelle} ADD COLUMN {sp} {typ}")
            # 3.3: Grußzeile der E-Mails mit dem Ansprechpartner statt immer mit dem Inhaber
            # (für eigene Belege ist das weiterhin der Inhaber)
            for sch in ("mail_text", "mail_text_angebot", "mail_text_storno", "mail_text_mahnung"):
                self.con.execute("UPDATE einstellungen SET wert=REPLACE(wert, ?, ?) WHERE schluessel=?",
                                 ("Viele Grüße\n{INHABER}\n{FIRMA}", "Viele Grüße\n{ANSPRECHPARTNER}\n{FIRMA}", sch))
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
                  "spulen_gekauft", "mindestbestand"]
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

    def speichere_rechnung(self, kopf: dict, positionen: list, rid=None):
        """kopf: nr, datum(iso), leistungsdatum(iso|None), kunde_id, notiz
           positionen: Liste von dicts (beschreibung, material_id, gramm, stunden, menge, preis_manuell)"""
        if not kopf.get("kunde_id"):
            raise ValueError("Bitte einen Kunden auswählen.")
        if not positionen:
            raise ValueError("Die Rechnung braucht mindestens eine Position.")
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
                self.con.execute("""INSERT INTO positionen (rechnung_id, pos, beschreibung, material_id, gramm, stunden, menge, preis_manuell, preis, lizenz)
                                    VALUES (?,?,?,?,?,?,?,?,?,?)""",
                                 (rid, i, p["beschreibung"], p.get("material_id"), p.get("gramm") or 0,
                                  p.get("stunden") or 0, p["menge"], p.get("preis_manuell"), preis, lizenz_text(p.get("lizenz"))))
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
        dienst = st.get("dienst") or self.einstellungen().get("versand_dienst") or "DHL"
        if dienst not in VERSANDDIENSTE:
            dienst = "DHL"
        etikett = bool(st.get("etikett_datei")) and (versand_ordner() / st["etikett_datei"]).exists()
        return dict(d, rid=rid, dienst=dienst, sendungsnummer=st.get("sendungsnummer") or "", etikett=etikett,
                    ausschnitt=st.get("ausschnitt") or "auto", geaendert=st.get("geaendert") or "",
                    verfolgen=verfolgen_url(dienst, st.get("sendungsnummer")),
                    dienste=[dict(name=k, frankieren=v["frankieren"], frankieren_text=v["frankieren_text"])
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

    def speichere_angebot(self, kopf: dict, positionen: list, aid=None):
        if not kopf.get("kunde_id"):
            raise ValueError("Bitte einen Kunden auswählen.")
        if not positionen:
            raise ValueError("Das Angebot braucht mindestens eine Position.")
        e = self.einstellungen()
        datum = kopf.get("datum") or dt.date.today().isoformat()
        gueltig = kopf.get("gueltig_bis") or (dt.date.fromisoformat(datum) +
                                              dt.timedelta(days=int(zahl(e.get("angebot_gueltig", "30"))))).isoformat()
        with self.con:
            if aid:
                alt = self.con.execute("SELECT status FROM angebote WHERE id=?", (aid,)).fetchone()
                if alt["status"] != "Entwurf":
                    raise ValueError("Nur Angebote im Status 'Entwurf' können geändert werden.")
                self.con.execute("UPDATE angebote SET datum=?, gueltig_bis=?, kunde_id=?, notiz=?, ku=?, ust_satz=? WHERE id=?",
                                 (datum, gueltig, kopf["kunde_id"], kopf.get("notiz", ""), int(e["ku"] == "1"),
                                  zahl(e["ust_satz"]), aid))
                self.con.execute("DELETE FROM angebot_positionen WHERE angebot_id=?", (aid,))
            else:
                nr = kopf.get("nr") or self.naechste_angebotsnr()
                try:
                    cur = self.con.execute("INSERT INTO angebote (nr, datum, gueltig_bis, kunde_id, notiz, status, ku, ust_satz, "
                                           "logo, erstellt_von, ansprechpartner) VALUES (?,?,?,?,?,'Entwurf',?,?,?,?,?)",
                                           (nr, datum, gueltig, kopf["kunde_id"], kopf.get("notiz", ""), int(e["ku"] == "1"),
                                            zahl(e["ust_satz"]), self.logo_waehlen(kopf["kunde_id"]), self.benutzer,
                                            self.ansprechpartner_jetzt()))
                except sqlite3.IntegrityError:
                    raise ValueError(f"Die Angebotsnummer {nr} gibt es schon.")
                aid = cur.lastrowid
            for i, p in enumerate(positionen, 1):
                preis = p["preis_manuell"] if p.get("preis_manuell") is not None else \
                    self.kalkuliere(p.get("material_id"), p.get("gramm") or 0, p.get("stunden") or 0)
                self.con.execute("""INSERT INTO angebot_positionen (angebot_id, pos, beschreibung, material_id, gramm, stunden, menge,
                                    preis_manuell, preis, lizenz) VALUES (?,?,?,?,?,?,?,?,?,?)""",
                                 (aid, i, p["beschreibung"], p.get("material_id"), p.get("gramm") or 0,
                                  p.get("stunden") or 0, p["menge"], p.get("preis_manuell"), preis, lizenz_text(p.get("lizenz"))))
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
                    menge=p["menge"], preis_manuell=p["preis"], lizenz=p["lizenz"]) for p in self.angebot_positionen(aid)]
        notiz = f"Gemäß Angebot {a['nr']} vom {datum_de(a['datum'])}." + (f"\n{a['notiz']}" if a["notiz"] else "")
        rid = self.speichere_rechnung({"datum": dt.date.today().isoformat(), "kunde_id": a["kunde_id"], "notiz": notiz,
                                       "angebot_id": aid}, pos)
        with self.con:
            self.con.execute("UPDATE angebote SET status='Angenommen', rechnung_id=? WHERE id=?", (rid, aid))
            # Der Kunde hat mit dem Ansprechpartner des Angebots gesprochen – der bleibt auch auf der Rechnung
            if a["ansprechpartner"]:
                self.con.execute("UPDATE rechnungen SET ansprechpartner=? WHERE id=?", (a["ansprechpartner"], rid))
        return rid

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
            for t in ("zahlungen", "mahnungen", "sendungen", "positionen", "rechnungen", "angebot_positionen", "angebote",
                      "ausgaben", "materialbuchungen", "kunden"):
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

    def speichere_ausgabe(self, d, aid=None):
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
        werte = (datum, lieferant, (d.get("beschreibung") or "").strip(), kategorie, runde(betrag), runde(vorsteuer),
                 (d.get("belegnr") or "").strip(), zart)
        with self.con:
            if aid:
                self.con.execute("UPDATE ausgaben SET datum=?, lieferant=?, beschreibung=?, kategorie=?, betrag=?, vorsteuer=?, "
                                 "belegnr=?, zahlungsart=? WHERE id=?", werte + (aid,))
                return aid
            cur = self.con.execute("INSERT INTO ausgaben (datum, lieferant, beschreibung, kategorie, betrag, vorsteuer, belegnr, "
                                   "zahlungsart, erstellt_von, erstellt) VALUES (?,?,?,?,?,?,?,?,?,?)",
                                   werte + (self.benutzer, dt.datetime.now().isoformat(timespec="seconds")))
            return cur.lastrowid

    def setze_beleg(self, aid, dateiname):
        with self.con:
            self.con.execute("UPDATE ausgaben SET beleg_datei=? WHERE id=?", (dateiname, aid))

    def loesche_ausgabe(self, aid):
        with self.con:
            self.con.execute("DELETE FROM ausgaben WHERE id=?", (aid,))

    def jahre(self):
        js = {r[0] for r in self.con.execute(
            "SELECT DISTINCT substr(datum,1,4) FROM ausgaben UNION SELECT DISTINCT substr(datum,1,4) FROM rechnungen "
            "UNION SELECT DISTINCT substr(bezahlt_am,1,4) FROM rechnungen WHERE bezahlt_am IS NOT NULL") if r[0]}
        js.add(str(dt.date.today().year))
        return sorted(js, reverse=True)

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
            "ohne_beleg": sum(1 for r in aus if not r["beleg_datei"]),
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
