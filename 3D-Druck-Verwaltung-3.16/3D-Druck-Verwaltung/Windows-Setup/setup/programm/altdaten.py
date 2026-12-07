# -*- coding: utf-8 -*-
"""Altdaten lesen: die Excel-Mappe „3D-Druck_Verwaltung.xlsx“ oder die Datenbank der Windows-Version 1 (daten.db).

Ergebnis ist immer dasselbe Format, das der Server mit importieren() übernimmt:
  {quelle, einstellungen: {...}, kunden: [...], material: [...], rechnungen: [{..., positionen: [...]}]}
Gelesen wird nur – die Quelldatei wird nicht verändert.
"""
import datetime as dt
import sqlite3
from pathlib import Path


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _datum(v):
    if v in (None, ""):
        return None
    if isinstance(v, dt.datetime):
        return v.date().isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return dt.datetime.strptime(s[:10], fmt).date().isoformat()
        except ValueError:
            pass
    return None


def _zahl(v):
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("€", "").replace("%", "").replace(" ", "")
    if not s or s.startswith("="):
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


# --------------------------------------------------------------------------
# Excel-Mappe
# --------------------------------------------------------------------------
EXCEL_EINSTELLUNGEN = {
    "firmenname": "firma", "inhaber/in": "inhaber", "straße & hausnr.": "strasse", "plz & ort": "plz_ort",
    "telefon": "telefon", "e-mail": "email", "website": "web", "steuernummer": "steuernr", "bank": "bank",
    "iban": "iban", "bic": "bic", "zahlungsziel (tage)": "zahlungsziel", "maschinensatz €/druckstunde": "maschinensatz",
    "e-mail-betreff": "mail_betreff", "e-mail-text": "mail_text",
}


def _zeilen(ws, pflicht):
    """Liefert Zeilen als dict (Spaltenüberschrift -> Wert) – leere Zeilen werden übersprungen."""
    kopf = None
    for zeile in ws.iter_rows(values_only=True):
        if kopf is None:
            if zeile and _text(zeile[0]) == pflicht:
                kopf = [_text(z) for z in zeile]
            continue
        if not zeile or not _text(zeile[0]):
            continue
        yield {kopf[i]: zeile[i] for i in range(min(len(kopf), len(zeile))) if kopf[i]}


def lies_excel(pfad):
    try:
        import openpyxl
    except ImportError:
        raise ValueError("Zum Lesen von Excel-Dateien fehlt das Paket „openpyxl“. Bitte das Setup erneut ausführen.")
    try:
        # data_only: die von Excel zuletzt berechneten Werte (z. B. Stückpreise) statt der Formeln
        wb = openpyxl.load_workbook(pfad, data_only=True, read_only=True)
    except Exception as ex:
        raise ValueError(f"Die Excel-Datei konnte nicht geöffnet werden: {ex}")
    namen = {ws.title.lower(): ws for ws in wb.worksheets}
    for blatt in ("kunden", "material", "rechnungen", "positionen"):
        if blatt not in namen:
            raise ValueError(f"Das ist nicht die 3D-Druck-Mappe – das Blatt „{blatt.title()}“ fehlt.")
    d = {"quelle": Path(pfad).name, "einstellungen": {}, "kunden": [], "material": [], "rechnungen": []}

    if "einstellungen" in namen:
        for zeile in namen["einstellungen"].iter_rows(values_only=True):
            if not zeile or len(zeile) < 2:
                continue
            label, wert = _text(zeile[0]).lower(), zeile[1]
            if label in EXCEL_EINSTELLUNGEN and wert not in (None, ""):
                d["einstellungen"][EXCEL_EINSTELLUNGEN[label]] = _text(wert) if not isinstance(wert, (int, float)) else wert
            elif label.startswith("kleinunternehmer"):
                d["einstellungen"]["ku"] = "1" if _text(wert).lower() in ("ja", "1", "true", "x") else "0"
            elif label.startswith("ust-satz") and _zahl(wert) is not None:
                z = _zahl(wert)
                d["einstellungen"]["ust_satz"] = round(z * 100, 2) if z < 1 else z   # Excel: 19 % = 0,19
            elif label.startswith("aufschlag") and _zahl(wert) is not None:
                z = _zahl(wert)
                d["einstellungen"]["aufschlag"] = round(z * 100, 2) if z < 5 else z
        for k in ("zahlungsziel", "maschinensatz", "ust_satz", "aufschlag"):
            if k in d["einstellungen"]:
                v = d["einstellungen"][k]
                d["einstellungen"][k] = (f"{v:.2f}".rstrip("0").rstrip(".") if isinstance(v, float) else str(v)).replace(".", ",")

    for z in _zeilen(namen["kunden"], "Kd-Nr"):
        d["kunden"].append({"kdnr": _text(z.get("Kd-Nr")), "name": _text(z.get("Firma / Name")),
                            "ansprechpartner": _text(z.get("Ansprechpartner")), "strasse": _text(z.get("Straße")),
                            "plz": _text(z.get("PLZ")), "ort": _text(z.get("Ort")), "email": _text(z.get("E-Mail")),
                            "telefon": _text(z.get("Telefon")), "notiz": _text(z.get("Notizen"))})
    for z in _zeilen(namen["material"], "Mat-Nr"):
        d["material"].append({"matnr": _text(z.get("Mat-Nr")), "bezeichnung": _text(z.get("Bezeichnung")),
                              "typ": _text(z.get("Typ")), "hersteller": _text(z.get("Hersteller")), "farbe": _text(z.get("Farbe")),
                              "spulengewicht": _zahl(z.get("Spulengewicht g")) or 1000, "spulenpreis": _zahl(z.get("Preis je Spule")) or 0,
                              "spulen_gekauft": _zahl(z.get("Gekaufte Spulen")) or 0, "mindestbestand": _zahl(z.get("Mindestbestand g")) or 0})
    positionen = {}
    for z in _zeilen(namen["positionen"], "Rechnungs-Nr"):
        nr = _text(z.get("Rechnungs-Nr"))
        manuell = _zahl(z.get("Stückpreis manuell"))
        berechnet = _zahl(z.get("Stückpreis (auto)"))
        positionen.setdefault(nr, []).append({
            "beschreibung": _text(z.get("Beschreibung")), "matnr": _text(z.get("Mat-Nr")),
            "gramm": _zahl(z.get("Gewicht g / Stück")) or 0, "stunden": _zahl(z.get("Druckzeit h / Stück")) or 0,
            "menge": _zahl(z.get("Menge")) or 1, "preis_manuell": manuell,
            "preis": manuell if manuell is not None else berechnet})   # None = Server kalkuliert neu
    for z in _zeilen(namen["rechnungen"], "Rechnungs-Nr"):
        nr = _text(z.get("Rechnungs-Nr"))
        leist = next((v for k, v in z.items() if k.startswith("Leistungsdatum")), None)
        d["rechnungen"].append({"nr": nr, "datum": _datum(z.get("Rechnungsdatum")), "leistungsdatum": _datum(leist),
                                "kdnr": _text(z.get("Kd-Nr")), "status": _text(z.get("Status")) or "Entwurf",
                                "versendet_am": _datum(z.get("Versendet am")), "bezahlt_am": _datum(z.get("Bezahlt am")),
                                "positionen": positionen.get(nr, [])})
    wb.close()
    return d


# --------------------------------------------------------------------------
# Windows-Version 1 (daten.db)
# --------------------------------------------------------------------------
def lies_v1(pfad):
    try:
        con = sqlite3.connect(f"file:{Path(pfad).as_posix()}?mode=ro", uri=True)
        con.row_factory = sqlite3.Row
        tabellen = {r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    except sqlite3.Error as ex:
        raise ValueError(f"Die Datei ist keine Datenbank der 3D-Druck-Verwaltung: {ex}")
    for t in ("kunden", "material", "rechnungen", "positionen"):
        if t not in tabellen:
            con.close()
            raise ValueError(f"Die Datei ist keine Datenbank der 3D-Druck-Verwaltung (Tabelle „{t}“ fehlt).")
    g = lambda r, k: r[k] if k in r.keys() else None
    d = {"quelle": Path(pfad).name, "einstellungen": {}, "kunden": [], "material": [], "rechnungen": []}
    if "einstellungen" in tabellen:
        d["einstellungen"] = {r[0]: r[1] for r in con.execute("SELECT * FROM einstellungen") if r[0] != "pdf_ordner"}
    kd = {}
    for r in con.execute("SELECT * FROM kunden"):
        kd[r["id"]] = r["kdnr"]
        d["kunden"].append({k: g(r, k) for k in ("kdnr", "name", "ansprechpartner", "strasse", "plz", "ort", "email", "telefon", "notiz")})
    mat = {}
    for r in con.execute("SELECT * FROM material"):
        mat[r["id"]] = r["matnr"]
        d["material"].append({k: g(r, k) for k in ("matnr", "bezeichnung", "typ", "hersteller", "farbe", "spulengewicht",
                                                   "spulenpreis", "spulen_gekauft", "mindestbestand")})
    for r in con.execute("SELECT * FROM rechnungen ORDER BY datum, nr"):
        pos = [{"beschreibung": p["beschreibung"], "matnr": mat.get(p["material_id"], ""), "gramm": g(p, "gramm") or 0,
                "stunden": g(p, "stunden") or 0, "menge": g(p, "menge") or 1, "preis_manuell": g(p, "preis_manuell"),
                "preis": g(p, "preis")}
               for p in con.execute("SELECT * FROM positionen WHERE rechnung_id=? ORDER BY pos", (r["id"],))]
        d["rechnungen"].append({"nr": r["nr"], "datum": r["datum"], "leistungsdatum": g(r, "leistungsdatum"),
                                "kdnr": kd.get(r["kunde_id"], ""), "status": r["status"], "versendet_am": g(r, "versendet_am"),
                                "bezahlt_am": g(r, "bezahlt_am"), "ku": g(r, "ku"), "ust_satz": g(r, "ust_satz"),
                                "zahlungsziel": g(r, "zahlungsziel"), "notiz": g(r, "notiz") or "", "positionen": pos})
    con.close()
    return d


def lies(pfad):
    p = Path(pfad)
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        return lies_excel(p)
    if p.suffix.lower() in (".db", ".sqlite"):
        return lies_v1(p)
    raise ValueError("Bitte die Excel-Mappe (.xlsx) oder die Datei daten.db der alten Windows-Version wählen.")


def zusammenfassung(d):
    stati = {}
    for r in d["rechnungen"]:
        stati[r["status"]] = stati.get(r["status"], 0) + 1
    ohne_preis = sum(1 for r in d["rechnungen"] for p in r["positionen"] if p.get("preis") is None)
    return (f"{len(d['kunden'])} Kunden, {len(d['material'])} Materialien, {len(d['rechnungen'])} Rechnungen"
            + (f" ({', '.join(f'{n}× {s}' for s, n in stati.items())})" if stati else "")
            + (f"\nFirmendaten: {d['einstellungen'].get('firma')}" if d["einstellungen"].get("firma") else "")
            + (f"\n{ohne_preis} Position(en) ohne gespeicherten Preis – werden mit den aktuellen Einstellungen neu kalkuliert."
               if ohne_preis else ""))
