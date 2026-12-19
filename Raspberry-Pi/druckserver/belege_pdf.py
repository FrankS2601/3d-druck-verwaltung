# -*- coding: utf-8 -*-
"""PDF-Belege: Rechnung, Angebot, Stornorechnung, Zahlungserinnerung/Mahnung – mit optionalem Logo."""
import io
import re
from pathlib import Path
from xml.sax.saxutils import escape as x

import kern
from kern import euro, zahl_de, datum_de

LOGO_ORDNER = Path(__file__).resolve().parent / "logos"


def logo_pfad(nr):
    if not nr:
        return None
    p = LOGO_ORDNER / f"logo{int(nr)}.png"
    return p if p.exists() else None


def dateiname(art, nr, stufe=None):
    sicher = re.sub(r"[^A-Za-z0-9_-]", "-", nr)
    if art == "Mahnung":
        return f"{ {1: 'Zahlungserinnerung', 2: 'Mahnung-1', 3: 'Mahnung-2'}[stufe] }_{sicher}.pdf"
    return f"{art}_{sicher}.pdf"


def _daten(db, art, bid):
    """Alles, was auf dem Beleg steht, in einer Form für alle Belegarten."""
    e = dict(db.einstellungen())
    e["email"] = kern.absender_mail(e, art)   # 3.17: z. B. rechnung@ auf Rechnungen
    if art == "Angebot":
        a = db.angebot(bid)
        if not a:
            raise ValueError("Unbekanntes Angebot.")
        pos = [dict(p) for p in db.angebot_positionen(bid)]
        return dict(e=e, art=art, titel=f"Angebot Nr. {a['nr']}", nr=a["nr"], kunde=db.kunde(a["kunde_id"]), kopf=a,
                    info=[("Angebots-Nr.", a["nr"]), ("Datum", datum_de(a["datum"])), ("Gültig bis", datum_de(a["gueltig_bis"])),
                          ("Kunden-Nr.", a["kdnr"])],
                    einleitung=e.get("einleitung_angebot"), schluss=e.get("schluss_angebot"), pos=pos, faktor=1,
                    ku=a["ku"], ust_satz=a["ust_satz"], logo=db.logo_fuer(a["logo"]), notiz=a["notiz"],
                    zahltext=f"Dieses Angebot ist gültig bis zum <b>{datum_de(a['gueltig_bis'])}</b>. "
                             f"Bei Auftragserteilung erhalten Sie eine Rechnung über die angebotenen Leistungen.",
                    widerruf=(a["widerruf"] if "widerruf" in a.keys() else None) or kern.WIDERRUF_STANDARD,
                    hinweise=db.materialhinweise("angebot", bid),
                    dateiname=dateiname("Angebot", a["nr"]))
    if art == "Mahnung":
        m = db.mahnung(bid)
        if not m:
            raise ValueError("Unbekannte Mahnung.")
        r = db.rechnung(m["rechnung_id"])
        stufe = kern.MAHNSTUFEN[m["stufe"]]
        return dict(e=e, art=art, titel=stufe, nr=r["nr"], kunde=db.kunde(r["kunde_id"]), kopf=r, mahnung=m,
                    info=[("Datum", datum_de(m["datum"])), ("Rechnungs-Nr.", r["nr"]), ("Rechnungsdatum", datum_de(r["datum"])),
                          ("Kunden-Nr.", r["kdnr"])],
                    logo=db.logo_fuer(r["logo"]), dateiname=dateiname("Mahnung", r["nr"], m["stufe"]))
    r = db.rechnung(bid)
    if not r:
        raise ValueError("Unbekannte Rechnung.")
    pos = [dict(p) for p in db.positionen(bid)]
    if art == "Stornorechnung":
        if not r["storno_nr"]:
            raise ValueError("Die Rechnung ist nicht storniert.")
        return dict(e=e, art=art, titel=f"Stornorechnung Nr. {r['storno_nr']}", nr=r["storno_nr"], kunde=db.kunde(r["kunde_id"]),
                    kopf=r, info=[("Storno-Nr.", r["storno_nr"]), ("Datum", datum_de(r["storno_am"])),
                                  ("zur Rechnung", r["nr"]), ("vom", datum_de(r["datum"])), ("Kunden-Nr.", r["kdnr"])],
                    einleitung=f"Hiermit stornieren wir die Rechnung Nr. {r['nr']} vom {datum_de(r['datum'])} vollständig:",
                    schluss=e.get("schluss"), pos=pos, faktor=-1, ku=r["ku"], ust_satz=r["ust_satz"],
                    logo=db.logo_fuer(r["logo"]), notiz=(f"Grund: {r['storno_grund']}" if r["storno_grund"] else ""),
                    zahltext=(f"Bereits gezahlte {euro(r['bezahlt'])} erstatten wir Ihnen." if r["bezahlt"] > 0.004
                              else "Die Rechnung ist damit aufgehoben, es ist keine Zahlung mehr zu leisten."),
                    dateiname=dateiname("Stornorechnung", r["storno_nr"]))
    return dict(e=e, art="Rechnung", titel=f"Rechnung Nr. {r['nr']}", nr=r["nr"], kunde=db.kunde(r["kunde_id"]), kopf=r,
                info=[("Rechnungs-Nr.", r["nr"]), ("Rechnungsdatum", datum_de(r["datum"])),
                      ("Leistungsdatum", datum_de(r["leistungsdatum"] or r["datum"])), ("Kunden-Nr.", r["kdnr"]),
                      ("Zahlbar bis", datum_de(r["faellig"]))],
                einleitung=e.get("einleitung"), schluss=e.get("schluss"), pos=pos, faktor=1, ku=r["ku"], ust_satz=r["ust_satz"],
                logo=db.logo_fuer(r["logo"]), notiz=r["notiz"], hinweise=db.materialhinweise("rechnung", bid),
                zahltext=f"Bitte überweisen Sie den Gesamtbetrag bis zum <b>{datum_de(r['faellig'])}</b> unter Angabe der "
                         f"Rechnungsnummer <b>{x(r['nr'])}</b> auf das unten genannte Konto.",
                dateiname=dateiname("Rechnung", r["nr"]))


def girocode_daten(e, betrag, rechnungs_nr):
    """Text des GiroCodes für einen offenen Betrag – oder None (abgeschaltet, keine/ungültige IBAN, nichts offen)."""
    if (e.get("girocode") or "1") != "1":
        return None
    name = (e.get("kontoinhaber") or "").strip() or (e.get("inhaber") or "").strip() or (e.get("firma") or "").strip()
    return kern.girocode_text(name, e.get("iban"), betrag, f"Rechnung {rechnungs_nr}", e.get("bic"))


def _girocode_block(text, betrag, nr, breite, P, grau, fett):
    """QR-Code (ca. 30 mm, Fehlerkorrektur M) mit kurzer Erklärung daneben."""
    from reportlab.lib.units import mm
    from reportlab.graphics.barcode.qr import QrCodeWidget
    from reportlab.graphics.shapes import Drawing
    from reportlab.platypus import Table, TableStyle
    w = QrCodeWidget(text, barLevel="M", barBorder=4)
    x0, y0, x1, y1 = w.getBounds()
    g = 30 * mm
    bild = Drawing(g, g, transform=[g / (x1 - x0), 0, 0, g / (y1 - y0), 0, 0])
    bild.add(w)
    info = [P("Bequem bezahlen mit GiroCode", f=fett, s=9),
            P("Den Code mit Ihrer Banking-App scannen (Foto- bzw. QR-Überweisung). "
              f"Empfänger, IBAN, Betrag {euro(betrag)} und Verwendungszweck „Rechnung {x(nr)}“ sind dann schon "
              "ausgefüllt – nur noch prüfen und freigeben.", s=8.5, textColor=grau)]
    t = Table([[bild, info]], colWidths=[g + 4 * mm, breite - g - 4 * mm])
    t.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (0, 0), 0),
                           ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    return t


AUSSCHNITT_BOX = {"auto": (0, 0, 1, 1), "ganz": (0, 0, 1, 1), "oben": (0, 0, 1, .5), "unten": (0, .5, 1, 1), "ol": (0, 0, .5, .5),
                  "or": (.5, 0, 1, .5), "ul": (0, .5, .5, 1), "ur": (.5, .5, 1, 1)}


def etikett_bild(pfad, ausschnitt="auto"):
    """Paketschein des Paketdienstes (PDF: erste Seite, oder PNG/JPG) als Bild, auf den gewählten Ausschnitt
    zugeschnitten und mit weißen Rändern entfernt. Gibt (Bild, mm je Pixel oder None) zurück –
    None heißt: echte Größe unbekannt (Foto/Bildschirmfoto), dann wird auf die Etikett-Hälfte eingepasst."""
    import shutil
    import subprocess
    import tempfile
    from PIL import Image, ImageOps
    pfad = Path(pfad)
    if pfad.suffix.lower() == ".pdf" and not shutil.which("pdftoppm"):
        # Windows (ohne Raspberry Pi): pdftoppm gibt es dort nicht – stattdessen pypdfium2 (kommt mit dem Setup)
        try:
            import pypdfium2 as pdfium
        except ImportError:
            raise ValueError("Zum Einlesen von PDF-Paketscheinen fehlt ein Hilfsprogramm. Raspberry Pi: "
                             "sudo apt install poppler-utils – Windows: Setup.bat noch einmal ausführen.")
        try:
            dok = pdfium.PdfDocument(str(pfad))
            bild = dok[0].render(scale=300 / 72).to_pil()
            dok.close()
        except Exception:
            raise ValueError("Die PDF-Datei ließ sich nicht lesen. Ist es wirklich der Paketschein als PDF?")
        mm_px = 25.4 / 300
    elif pfad.suffix.lower() == ".pdf":
        with tempfile.TemporaryDirectory() as t:
            r = subprocess.run(["pdftoppm", "-r", "300", "-f", "1", "-l", "1", "-png", "-singlefile", str(pfad), f"{t}/s"],
                               capture_output=True, timeout=90)
            if r.returncode or not Path(f"{t}/s.png").exists():
                raise ValueError("Die PDF-Datei ließ sich nicht lesen. Ist es wirklich der Paketschein als PDF?")
            bild = Image.open(f"{t}/s.png")
            bild.load()
        mm_px = 25.4 / 300
    else:
        bild = Image.open(pfad)
        bild.load()
        bild = ImageOps.exif_transpose(bild)
        dpi = (bild.info.get("dpi") or (0, 0))[0]
        mm_px = 25.4 / dpi if dpi and 150 <= dpi <= 1200 else None
    bild = bild.convert("RGB")
    b, h = bild.size
    x0, y0, x1, y1 = AUSSCHNITT_BOX.get(ausschnitt, AUSSCHNITT_BOX["auto"])
    bild = bild.crop((int(x0 * b), int(y0 * h), int(x1 * b), int(y1 * h)))
    # Weiße Ränder abschneiden (bis auf 0,5 mm)
    maske = bild.convert("L").point(lambda v: 255 if v < 215 else 0)
    if ausschnitt == "auto":
        # Nur den obersten Block nehmen: Paketscheine stehen oben, darunter folgen nach einer Lücke Quittung,
        # Hinweise oder Werbung. Dünne Linien (Schnittlinien) zählen nicht als Inhalt.
        zeilen = list(maske.resize((1, maske.height), Image.BOX).getdata())
        laeufe, start = [], None
        for i, v in enumerate(zeilen + [0]):
            if v and start is None:
                start = i
            elif not v and start is not None:
                laeufe.append([start, i])
                start = None
        px_mm = 1 / (mm_px or 0.25)
        laeufe = [l for l in laeufe if l[1] - l[0] >= 1.2 * px_mm]
        if laeufe:
            block = laeufe[0][:]
            for l in laeufe[1:]:
                if l[0] - block[1] >= 6 * px_mm:
                    break
                block[1] = l[1]
            maske = maske.crop((0, block[0], maske.width, block[1]))
            bild = bild.crop((0, block[0], bild.width, block[1]))
    bb = maske.getbbox()
    if not bb:
        raise ValueError("In diesem Ausschnitt ist nichts zu sehen – bitte einen anderen Ausschnitt wählen.")
    rand = int(0.5 / (mm_px or 0.1))
    bild = bild.crop((max(0, bb[0] - rand), max(0, bb[1] - rand), min(bild.width, bb[2] + rand), min(bild.height, bb[3] + rand)))
    return bild, mm_px


def _etikett_setzen(c, bild, mm_px, x0, y0, breite, hoehe):
    """Bild in den Bereich (x0, y0, breite, hoehe) setzen: in Originalgröße, wenn es passt (sonst gedreht),
    sonst so wenig wie möglich verkleinert. Gibt den Maßstab zurück (1.0 = Originalgröße)."""
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    if mm_px:
        bw, bh = bild.width * mm_px * mm, bild.height * mm_px * mm
    else:                                   # Größe unbekannt: einpassen
        bw, bh = bild.width, bild.height
    f_gerade = min(breite / bw, hoehe / bh)
    f_gedreht = min(breite / bh, hoehe / bw)
    drehen = f_gedreht > f_gerade * 1.02 and not (mm_px and f_gerade >= 1)
    f = f_gedreht if drehen else f_gerade
    if mm_px:
        f = min(1.0, f)                     # nie vergrößern – der Strichcode soll seine Originalgröße behalten
    dw, dh = bw * f, bh * f
    belegt_b, belegt_h = (dh, dw) if drehen else (dw, dh)
    xa, ya = x0 + (breite - belegt_b) / 2, y0 + (hoehe - belegt_h) / 2
    c.saveState()
    if drehen:
        c.translate(xa + belegt_b, ya)
        c.rotate(90)
    else:
        c.translate(xa, ya)
    c.drawImage(ImageReader(bild), 0, 0, width=dw, height=dh)
    c.restoreState()
    return f if mm_px else None


def erzeuge_briefumschlag(db, rid, ordner) -> Path:
    """3.24: Briefumschlag DIN lang (220 × 110 mm) bedrucken: Absenderzeile, Empfänger im Anschriftbereich,
    oben rechts die eingelesene Internetmarke (oder ein Feld zum Aufkleben)."""
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.pdfgen import canvas

    d = _daten(db, "Rechnung", rid)
    e, k, r = d["e"], d["kunde"], d["kopf"]
    N, B, _ = kern._schriften()
    GRAU = colors.HexColor("#6B7B83")
    W, H = 220 * mm, 110 * mm
    datei = Path(ordner) / f"Umschlag_{re.sub(r'[^A-Za-z0-9_-]', '_', r['nr'])}.pdf"
    c = canvas.Canvas(str(datei), pagesize=(W, H))
    c.setTitle(f"Briefumschlag Rechnung {r['nr']}")
    st = (db.sendung(rid) if hasattr(db, "sendung") else None) or {}
    marke = kern.versand_ordner() / st["etikett_datei"] if st.get("etikett_datei") else None
    # Internetmarke oben rechts (Briefmarkenbereich, max. 74 × 40 mm)
    bx, by, bw, bh = W - 10 * mm - 74 * mm, H - 8 * mm - 40 * mm, 74 * mm, 40 * mm
    if marke and marke.exists():
        bild, mm_px = etikett_bild(marke, st.get("ausschnitt") or "auto")
        from reportlab.lib.utils import ImageReader
        pw, ph = bild.size
        if mm_px:
            w_, h_ = pw * mm_px * mm, ph * mm_px * mm
            f = min(1.0, bw / w_, bh / h_)
        else:
            w_, h_ = pw, ph
            f = min(bw / w_, bh / h_)
        w_, h_ = w_ * f, h_ * f
        c.drawImage(ImageReader(bild), W - 10 * mm - w_, H - 8 * mm - h_, w_, h_)
    else:
        c.setStrokeColor(GRAU); c.setDash(3, 2); c.setLineWidth(0.5)
        c.rect(bx + 34 * mm, by + 10 * mm, 40 * mm, 30 * mm)
        c.setDash(); c.setFont(N, 7); c.setFillColor(GRAU)
        c.drawCentredString(bx + 54 * mm, by + 26 * mm, "Internetmarke /")
        c.drawCentredString(bx + 54 * mm, by + 22 * mm, "Briefmarke")
    # Absender (eine Zeile, klein) oben links
    c.setFillColor(colors.black); c.setFont(N, 8)
    absender = " · ".join(v for v in [e.get("firma"), e.get("strasse"), e.get("plz_ort")] if v)
    c.drawString(12 * mm, H - 12 * mm, absender[:90])
    # Empfänger: Anschriftbereich unten rechts (DIN 5008 für Umschläge ohne Fenster)
    empf = [k["name"], k["ansprechpartner"] if (k["ansprechpartner"] or "").strip() and k["ansprechpartner"] != k["name"] else "",
            k["strasse"], f"{k['plz'] or ''} {k['ort'] or ''}".strip()]
    empf = [z for z in empf if (z or "").strip()]
    y = 15 * mm + (len(empf) - 1) * 6 * mm
    for i, z in enumerate(empf):
        c.setFont(B if i == 0 or i == len(empf) - 1 else N, 12)
        c.drawString(100 * mm, y, z[:42])
        y -= 6 * mm
    c.setFont(N, 6.5); c.setFillColor(GRAU)
    c.drawString(12 * mm, 6 * mm, f"Rechnung {r['nr']}")
    c.showPage()
    c.save()
    return datei


def erzeuge_versandetikett(db, rid, ordner) -> Path:
    """A4-Blatt: eine Hälfte Adressetikett (Absender, Empfänger, Platz fürs Porto),
    die andere Hälfte Versandbeleg zum Abheften (Positionen, Gewicht, Felder für Sendungsnummer usw.)."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    from reportlab.platypus import Paragraph, Table, TableStyle

    d = _daten(db, "Rechnung", rid)
    e, k, r = d["e"], d["kunde"], d["kopf"]
    N, B, _ = kern._schriften()
    TEAL, GRAU, LINIE = colors.HexColor("#1F4E5F"), colors.HexColor("#6B7B83"), colors.HexColor("#B8C4C9")
    W, H = A4
    halb = H / 2
    etikett_oben = (e.get("etikett_haelfte") or "oben") != "unten"
    y_et, y_info = (halb, 0) if etikett_oben else (0, halb)   # Unterkante der beiden Hälften
    rand = 12 * mm

    def P(t, f=N, s=10, **kw):
        return Paragraph(t, ParagraphStyle("x", fontName=f, fontSize=s, leading=s * 1.25, **kw))

    def setzen(fl, x0, y_oben, breite):
        w, h = fl.wrap(breite, 500 * mm)
        fl.drawOn(c, x0, y_oben - h)
        return y_oben - h

    datei = Path(ordner) / f"Versand_{re.sub(r'[^A-Za-z0-9_-]', '_', r['nr'])}.pdf"
    c = canvas.Canvas(str(datei), pagesize=A4)
    c.setTitle(f"Versandetikett Rechnung {r['nr']}")
    st = db.sendung(rid) if hasattr(db, "sendung") else None
    st = st or {}
    dienst = st.get("dienst") or ""
    etikett = kern.versand_ordner() / st["etikett_datei"] if st.get("etikett_datei") else None
    if etikett and not etikett.exists():
        etikett = None
    massstab = None

    # ---------- Etikett ----------
    if etikett:
        # Paketschein des Paketdienstes (eingelesen) statt eigener Adresse
        bild, mm_px = etikett_bild(etikett, st.get("ausschnitt") or "auto")
        # zum Blattrand 4 mm (Druckerrand), zur Schnittlinie nur 1 mm – so passt ein A6-Schein fast in Originalgröße
        unten_r, oben_r = (1 * mm, 4 * mm) if etikett_oben else (4 * mm, 1 * mm)
        massstab = _etikett_setzen(c, bild, mm_px, 4 * mm, y_et + unten_r, W - 8 * mm, halb - unten_r - oben_r)
    oben = y_et + halb - rand
    absender = [v for v in [e.get("firma"), e.get("inhaber") if e.get("inhaber") != e.get("firma") else "",
                            e.get("strasse"), e.get("plz_ort")] if v]
    x_abs = rand
    logo = logo_pfad(d.get("logo")) if not etikett else None
    if logo:
        bild = ImageReader(str(logo))
        bw, bh = bild.getSize()
        h_logo = 14 * mm
        c.drawImage(bild, rand, oben - h_logo, width=h_logo * bw / bh, height=h_logo, mask="auto")
        x_abs = rand + h_logo * bw / bh + 4 * mm
    if not etikett:
        setzen(P("Absender", s=7, textColor=GRAU), x_abs, oben, 90 * mm)
        setzen(P("<br/>".join(x(v) for v in absender), s=9), x_abs, oben - 3.5 * mm, 90 * mm)

        # Feld fürs Porto (Internetmarke, Briefmarke, Paketmarke) – beschriftet je Paketdienst
        pb, ph = 62 * mm, 40 * mm
        c.setStrokeColor(LINIE); c.setDash(3, 2); c.setLineWidth(0.6)
        c.rect(W - rand - pb, oben - ph, pb, ph)
        c.setDash()
        c.setFont(N, 8); c.setFillColor(GRAU)
        if dienst in kern.VERSANDDIENSTE:
            c.drawCentredString(W - rand - pb / 2, oben - ph / 2 + 1 * mm, kern.VERSANDDIENSTE[dienst]["aufkleben"])
            c.drawCentredString(W - rand - pb / 2, oben - ph / 2 - 3 * mm, "hier aufkleben")
        else:
            c.drawCentredString(W - rand - pb / 2, oben - ph / 2 - 1.5 * mm, "Porto / Internetmarke")
        c.setFillColor(colors.black)

    # Empfänger groß
    empf = [k["name"], k["ansprechpartner"] if (k["ansprechpartner"] or "").strip() and k["ansprechpartner"] != k["name"] else "",
            k["strasse"], f"{k['plz'] or ''} {k['ort'] or ''}".strip()]
    empf = [z for z in empf if (z or "").strip()] if not etikett else []
    x_empf = 55 * mm
    y = y_et + halb * 0.62
    if empf:
        c.setFont(N, 8); c.setFillColor(GRAU); c.drawString(x_empf, y + 2 * mm, "An")
    c.setFillColor(colors.black)
    for i, z in enumerate(empf):
        gr = 17 if i == 0 else 15
        c.setFont(B if i == 0 or z == empf[-1] else N, gr)
        y -= gr * 0.45 * mm + 3.2 * mm
        c.drawString(x_empf, y, z[:48])
    if not etikett:
        c.setFont(N, 8); c.setFillColor(GRAU)
        c.drawString(rand, y_et + rand, f"Rechnung {r['nr']} · Kd.-Nr. {k['kdnr']}")
        c.setFillColor(colors.black)

    # Trennlinie zwischen den Hälften
    c.setStrokeColor(LINIE); c.setDash(1, 3); c.line(0, halb, W, halb); c.setDash()

    # ---------- Versandbeleg ----------
    oben = y_info + halb - rand
    # 3.47: neuestes Foto vom fertigen Teil oben rechts
    foto_b, foto_h = 44 * mm, 33 * mm
    foto = None
    try:
        if hasattr(db, "auftragsfoto"):
            _, fp = db.auftragsfoto("rechnung", rid)
            if fp:
                from PIL import Image as _Img, ImageOps as _Ops
                with _Img.open(fp) as _b:
                    _b = _Ops.exif_transpose(_b).convert("RGB")
                    _b.thumbnail((900, 900))
                    _buf = io.BytesIO(); _b.save(_buf, "JPEG", quality=85); _buf.seek(0)
                foto = ImageReader(_buf)
    except Exception:
        foto = None
    platz_foto = (foto_b + 4 * mm) if foto else 0
    if foto:
        fw, fh = foto.getSize()
        s_ = min(foto_b / fw, foto_h / fh)
        dw, dh = fw * s_, fh * s_
        fx, fy = W - rand - foto_b + (foto_b - dw) / 2, oben - foto_h + (foto_h - dh)
        c.drawImage(foto, fx, fy, width=dw, height=dh)
        c.setStrokeColor(LINIE); c.setLineWidth(0.5); c.rect(fx, fy, dw, dh)
        c.setFont(N, 6.5); c.setFillColor(GRAU); c.drawRightString(W - rand, fy - 3 * mm, "Foto vom fertigen Teil")
        c.setFillColor(colors.black)
    y = setzen(P(f"Versandbeleg zu Rechnung {x(r['nr'])}", f=B, s=13, textColor=TEAL), rand, oben, W - 2 * rand - platz_foto)
    y = setzen(P(f"Rechnungsdatum {datum_de(r['datum'])} · Kunde {x(k['kdnr'])} – {x(k['name'])}, "
                 f"{x(' '.join(v for v in [k['strasse'] or '', (k['plz'] or '') + ' ' + (k['ort'] or '')] if v.strip()))}",
                 s=9, textColor=GRAU), rand, y - 1.5 * mm, W - 2 * rand - platz_foto)
    breiten = [16 * mm, 98 * mm - platz_foto, 50 * mm, 22 * mm]

    def tabelle(zeilen):
        t = Table(zeilen, colWidths=breiten)
        t.setStyle(TableStyle([("FONT", (0, 0), (-1, 0), B, 8.5), ("FONT", (0, 1), (-1, -1), N, 8.5),
                               ("TEXTCOLOR", (0, 0), (-1, 0), TEAL), ("LINEBELOW", (0, 0), (-1, 0), 0.6, TEAL),
                               ("LINEABOVE", (0, -1), (-1, -1), 0.4, LINIE), ("ALIGN", (0, 0), (0, -1), "RIGHT"),
                               ("ALIGN", (-1, 0), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                               ("TOPPADDING", (0, 0), (-1, -1), 1.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5)]))
        return t

    kopf = [["Menge", "Beschreibung", "Material", "Gewicht"]]
    posz, summe_g = [], 0.0
    for p_ in db.positionen(rid):
        g = (p_["gramm"] or 0) * (p_["menge"] or 0)
        summe_g += g
        m_ = p_["menge"] or 0
        posz.append([zahl_de(m_, 0 if float(m_).is_integer() else 2), P(x(p_["beschreibung"] or ""), s=8.5),
                     P(x(p_["mat_bez"] or "–"), s=8.5), f"{zahl_de(round(g), 0)} g" if g else "–"])
    fuss = [["", P("Gedrucktes Gewicht gesamt (ohne Verpackung)", f=B, s=8.5), "", f"{zahl_de(round(summe_g), 0)} g" if summe_g else "–"]]
    # Unten bleibt Platz für die Ausfüllfelder; passen nicht alle Positionen, wird gekürzt
    platz = y - 3 * mm - (y_info + rand + 40 * mm)
    zeigen = len(posz)
    while True:
        extra = [] if zeigen == len(posz) else [["", P(f"… und {len(posz) - zeigen} weitere Position(en) – siehe Rechnung", s=8.5), "", ""]]
        t = tabelle(kopf + posz[:zeigen] + extra + fuss)
        _, h_ = t.wrap(W - 2 * rand - platz_foto, platz)
        if h_ <= platz or zeigen == 0:
            break
        zeigen -= 1
    t.drawOn(c, rand, y - 3 * mm - h_)

    # Ausfüllfelder
    yb = y_info + rand + 34 * mm
    c.setFont(B, 9); c.setFillColor(TEAL); c.drawString(rand, yb, "Versand")
    c.setFillColor(colors.black); c.setFont(N, 9)
    xk = rand + 18 * mm
    for d_ in ["DHL", "Deutsche Post", "Hermes", "DPD", "GLS", "Abholung"]:
        c.rect(xk, yb - 0.6 * mm, 3 * mm, 3 * mm)
        if d_ == dienst:   # gewählter Paketdienst
            c.setLineWidth(1.1)
            c.line(xk + 0.5 * mm, yb - 0.1 * mm, xk + 2.5 * mm, yb + 1.9 * mm)
            c.line(xk + 0.5 * mm, yb + 1.9 * mm, xk + 2.5 * mm, yb - 0.1 * mm)
            c.setLineWidth(0.5)
        c.drawString(xk + 4.5 * mm, yb, d_)
        xk += (4.5 * mm + c.stringWidth(d_, N, 9) + 7 * mm)
    def linie(text, x0, y0, laenge):
        c.setFont(N, 8); c.setFillColor(GRAU); c.drawString(x0, y0 + 1.2 * mm, text); c.setFillColor(colors.black)
        c.setStrokeColor(colors.HexColor("#8A9AA1")); c.setLineWidth(0.5)
        c.line(x0 + c.stringWidth(text, N, 8) + 2 * mm, y0, x0 + laenge, y0)
    linie("Sendungsnummer", rand, yb - 11 * mm, 120 * mm)
    if st.get("sendungsnummer"):
        c.setFont(B, 10)
        c.drawString(rand + c.stringWidth("Sendungsnummer", N, 8) + 3 * mm, yb - 10.2 * mm, st["sendungsnummer"])
    linie("Porto (€)", rand + 128 * mm, yb - 11 * mm, W - 2 * rand - 128 * mm)
    linie("Versendet am", rand, yb - 21 * mm, 60 * mm)
    linie("Gepackt von", rand + 68 * mm, yb - 21 * mm, 52 * mm)
    linie("Paketgewicht (g)", rand + 128 * mm, yb - 21 * mm, W - 2 * rand - 128 * mm)
    linie("Notiz", rand, yb - 31 * mm, W - 2 * rand)
    c.setFont(N, 7); c.setFillColor(GRAU)
    import datetime as _dt
    c.drawRightString(W - rand, y_info + 5 * mm, f"Erstellt am {datum_de(_dt.date.today().isoformat())}")
    if massstab is not None and massstab < 0.9:
        c.setFont(B, 7.5); c.setFillColor(colors.HexColor("#A33A2B"))
        c.drawString(rand, y_info + 5 * mm, f"Achtung: Paketschein auf {round(massstab * 100)} % verkleinert – lieber den Schein "
                                            f"des Paketdienstes direkt drucken.")
    elif massstab is not None and massstab < 0.995:
        c.drawString(rand, y_info + 5 * mm, f"Paketschein auf {round(massstab * 100)} % verkleinert, damit er auf das halbe Blatt passt.")
    c.showPage()
    c.save()
    return datei


# --------------------------------------------------------------------------
# 3.54: Quittung bei Barzahlung (A4: oben für den Kunden, unten Durchschrift)
# --------------------------------------------------------------------------
_EINER = ["null", "ein", "zwei", "drei", "vier", "fünf", "sechs", "sieben", "acht", "neun", "zehn", "elf", "zwölf",
          "dreizehn", "vierzehn", "fünfzehn", "sechzehn", "siebzehn", "achtzehn", "neunzehn"]
_ZEHNER = ["", "", "zwanzig", "dreißig", "vierzig", "fünfzig", "sechzig", "siebzig", "achtzig", "neunzig"]


def zahl_in_worten(n: int) -> str:
    """Ganze Zahl (0 … 999 999 999) als deutsches Zahlwort, z. B. 1234 → eintausendzweihundertvierunddreißig."""
    n = int(n)
    if n < 20:
        return "eins" if n == 1 else _EINER[n]

    def bis999(z):
        t = ""
        if z >= 100:
            t += _EINER[z // 100] + "hundert"
            z %= 100
        if z >= 20:
            t += (_EINER[z % 10] + "und" if z % 10 else "") + _ZEHNER[z // 10]
        elif z:
            t += _EINER[z]
        return t
    teile = []
    mio, rest = divmod(n, 1_000_000)
    tsd, rest = divmod(rest, 1000)
    if mio:
        teile.append("eine Million " if mio == 1 else bis999(mio) + " Millionen ")
    if tsd:
        teile.append(bis999(tsd) + "tausend")
    if rest:
        teile.append(bis999(rest) + ("s" if rest % 100 == 1 else ""))
    return "".join(teile).strip()


def betrag_in_worten(betrag) -> str:
    """23.5 → „dreiundzwanzig Euro fünfzig Cent“"""
    cent = int(round(abs(float(betrag)) * 100))
    e, c = divmod(cent, 100)
    wort = lambda n: "ein" if n == 1 else zahl_in_worten(n)
    t = f"{wort(e)} Euro"
    return t + (f" {wort(c)} Cent" if c else "")


def quittung_daten(db, zid):
    """Alles für die Quittung einer Zahlung (nur Eingänge, keine Erstattungen)."""
    z = db.con.execute("SELECT * FROM zahlungen WHERE id=?", (zid,)).fetchone()
    if not z:
        raise ValueError("Unbekannte Zahlung.")
    if z["betrag"] <= 0:
        raise ValueError("Für Erstattungen gibt es keine Quittung.")
    r = db.rechnung(z["rechnung_id"])
    k = db.kunde(r["kunde_id"])
    vorher = db.con.execute("SELECT id FROM zahlungen WHERE rechnung_id=? AND betrag>0 ORDER BY datum, id", (r["id"],)).fetchall()
    lfd = next((i for i, x in enumerate(vorher, 1) if x["id"] == zid), 1)
    nr = f"{r['nr']}-Q{lfd}"
    brutto = r["brutto"] or 0
    ust = round(z["betrag"] * (r["ust"] or 0) / brutto, 2) if brutto > 0.004 and not r["ku"] else 0.0
    # offener Rest nach dieser Zahlung (spätere Zahlungen nicht mitzählen)
    bis_hier = db.con.execute("SELECT COALESCE(SUM(betrag),0) FROM zahlungen WHERE rechnung_id=? AND (datum<? OR (datum=? AND id<=?))",
                              (r["id"], z["datum"], z["datum"], zid)).fetchone()[0]
    rest = round(brutto - bis_hier, 2)
    return {"z": z, "r": r, "k": k, "e": dict(db.einstellungen()), "nr": nr, "ust": ust, "rest": rest,
            "dateiname": dateiname("Quittung", nr)}


def erzeuge_quittung_pdf(db, zid, ordner) -> Path:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.pdfgen import canvas
    from reportlab.platypus import Paragraph

    d = quittung_daten(db, zid)
    z, r, k, e = d["z"], d["r"], d["k"], d["e"]
    N, B, I = kern._schriften()
    TEAL, GRAU = colors.HexColor("#1F4E5F"), colors.HexColor("#6B7B83")
    HELL = colors.HexColor("#F2F6F7")
    W, H = A4
    datei = Path(ordner) / d["dateiname"]
    c = canvas.Canvas(str(datei), pagesize=A4)
    c.setTitle(f"Quittung {d['nr']}")
    c.setAuthor(e.get("inhaber") or e.get("firma") or kern.INHABER_NAME or "")
    L, R = 20 * mm, W - 20 * mm

    def absatz(text, x, y, breite, f=N, s=9.5, farbe=colors.black):
        p = Paragraph(text, ParagraphStyle("q", fontName=f, fontSize=s, leading=s * 1.3, textColor=farbe))
        _, h = p.wrap(breite, 200 * mm)
        p.drawOn(c, x, y - h)
        return y - h

    firma = x(e.get("firma") or e.get("inhaber") or "")
    absender = [t for t in (e.get("inhaber") if e.get("inhaber") != e.get("firma") else "", e.get("strasse"), e.get("plz_ort")) if t]
    kontakt = " · ".join(t for t in ((("Tel. " + e["telefon"]) if e.get("telefon") else ""), e.get("email") or "") if t)
    kunde = [t for t in (k["name"], k["strasse"], " ".join(v for v in (k["plz"], k["ort"]) if v)) if t]
    fuer = f"Rechnung {x(r['nr'])} vom {datum_de(r['datum'])}"
    if z["notiz"]:
        fuer += f" ({x(z['notiz'])})"
    if r["ku"]:
        steuer = "Gemäß § 19 UStG wird keine Umsatzsteuer berechnet (Kleinunternehmerregelung)."
    else:
        steuer = f"Im Betrag enthalten: {euro(d['ust'])} Umsatzsteuer ({zahl_de(r['ust_satz'], 0)} %) · netto {euro(z['betrag'] - d['ust'])}"
    stand = "Die Rechnung ist damit vollständig bezahlt." if d["rest"] <= 0.004 else f"Noch offen: {euro(d['rest'])}"
    ort = (e.get("plz_ort") or "").split(" ", 1)[-1].strip()

    def haelfte(oben, titel_zusatz):
        y = oben - 14 * mm
        c.setFillColor(TEAL)
        c.setFont(B, 20)
        c.drawString(L, y, "Quittung")
        c.setFont(N, 9)
        c.setFillColor(GRAU)
        c.drawString(L + 38 * mm, y + 1, titel_zusatz)
        c.setFillColor(colors.black)
        c.setFont(B, 10)
        c.drawRightString(R, y + 4, f"Nr. {d['nr']}")
        c.setFont(N, 9.5)
        c.drawRightString(R, y - 8, f"Datum: {datum_de(z['datum'])}")
        # Absender links, Kunde rechts
        y2 = y - 10 * mm
        ya = absatz(f"<b>{firma}</b><br/>" + "<br/>".join(x(t) for t in absender) + (f"<br/>{x(kontakt)}" if kontakt else ""),
                    L, y2, 80 * mm, s=9)
        yk = absatz("<font color='#6B7B83'>Erhalten von</font><br/><b>" + x(kunde[0]) + "</b><br/>" + "<br/>".join(x(t) for t in kunde[1:]),
                    L + 95 * mm, y2, 75 * mm, s=9)
        y3 = min(ya, yk) - 6 * mm
        # Betrag
        hoehe = 19 * mm
        c.setFillColor(HELL)
        c.roundRect(L, y3 - hoehe, R - L, hoehe, 3 * mm, stroke=0, fill=1)
        c.setFillColor(TEAL)
        c.setFont(B, 18)
        c.drawString(L + 5 * mm, y3 - 9 * mm, euro(z["betrag"]))
        c.setFillColor(colors.black)
        c.setFont(N, 9.5)
        c.drawString(L + 5 * mm, y3 - 15 * mm, "in Worten: " + betrag_in_worten(z["betrag"]))
        c.setFont(B, 10)
        c.drawRightString(R - 5 * mm, y3 - 9 * mm, "bar erhalten")
        y4 = y3 - hoehe - 5 * mm
        y4 = absatz(f"<b>für:</b> {fuer}", L, y4, R - L)
        y4 = absatz(x(steuer), L, y4 - 1.5 * mm, R - L, s=8.5, farbe=GRAU)
        y4 = absatz(x(stand), L, y4 - 1.5 * mm, R - L, s=9)
        # Unterschrift
        yu = oben - 128 * mm
        c.setStrokeColor(GRAU)
        c.setLineWidth(0.5)
        c.line(L, yu, L + 70 * mm, yu)
        c.line(R - 75 * mm, yu, R, yu)
        c.setFont(N, 8)
        c.setFillColor(GRAU)
        c.drawString(L, yu - 4 * mm, f"Ort, Datum{(': ' + ort + ', ' + datum_de(z['datum'])) if ort else ''}")
        c.drawString(R - 75 * mm, yu - 4 * mm, f"Unterschrift Empfänger · {e.get('inhaber') or e.get('firma') or ''}"[:70])
        if e.get("steuernr"):
            c.drawRightString(R, yu - 9 * mm, f"Steuernummer {e['steuernr']}")
        c.setFillColor(colors.black)

    haelfte(H, "für den Kunden")
    # Schnittlinie
    c.setStrokeColor(GRAU)
    c.setDash(3, 3)
    c.line(10 * mm, H / 2, W - 10 * mm, H / 2)
    c.setDash()
    c.setFont(N, 7)
    c.setFillColor(GRAU)
    c.drawCentredString(W / 2, H / 2 + 1.5 * mm, "hier abtrennen")
    haelfte(H / 2, "Durchschrift für den Verkäufer")
    c.showPage()
    c.save()
    return datei


def erzeuge_beleg_pdf(db, art, bid, ordner) -> Path:
    if art == "Quittung":
        return erzeuge_quittung_pdf(db, bid, ordner)
    if art == "Versandetikett":
        return erzeuge_versandetikett(db, bid, ordner)
    if art == "Brief":
        return erzeuge_brief_pdf(db, bid, ordner)
    if art == "Briefumschlag":
        return erzeuge_briefumschlag(db, bid, ordner)
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.utils import ImageReader
    from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether

    d = _daten(db, art, bid)
    e, k = d["e"], d["kunde"]
    N, B, I = kern._schriften()
    TEAL = colors.HexColor("#1F4E5F")
    GRAU = colors.HexColor("#6B7B83")
    HELL = colors.HexColor("#F2F6F7")
    ROT = colors.HexColor("#B3261E")

    def P(t, f=N, s=10, **kw):
        return Paragraph(t, ParagraphStyle("x", fontName=f, fontSize=s, leading=s * 1.3, **kw))

    datei = Path(ordner) / d["dateiname"]
    W, H = A4
    links, rechts = 25 * mm, 20 * mm
    logo = logo_pfad(d.get("logo"))

    fusszeilen = [
        " · ".join(v for v in [e["firma"], e["inhaber"], e["strasse"], e["plz_ort"]] if v),
        " · ".join(v for v in [e["bank"] and "Bank: " + e["bank"], e["iban"] and "IBAN: " + e["iban"],
                               e["bic"] and "BIC: " + e["bic"]] if v),
        " · ".join(v for v in [e["steuernr"] and "Steuernr.: " + e["steuernr"],
                               e.get("ust_idnr") and "USt-IdNr.: " + e["ust_idnr"],
                               e["telefon"] and "Tel. " + e["telefon"], e["email"], e["web"]] if v),
    ]

    def seite(c, doc):
        c.saveState()
        c.setStrokeColor(TEAL)
        c.setLineWidth(0.6)
        c.line(links, 24 * mm, W - rechts, 24 * mm)
        c.setFont(N, 7.5)
        c.setFillColor(GRAU)
        for i, z in enumerate(fusszeilen):
            c.drawCentredString(W / 2, 19 * mm - i * 3.8 * mm, z)
        c.drawRightString(W - rechts, 28 * mm, f"Seite {doc.page}")
        if doc.page > 1:
            c.setFont(B, 9)
            c.setFillColor(TEAL)
            c.drawString(links, H - 15 * mm, f"{e['firma']} – {d['titel']} (Fortsetzung)")
        c.restoreState()

    def erste_seite(c, doc):
        seite(c, doc)
        c.saveState()
        if logo:
            bild = ImageReader(str(logo))
            bw, bh = bild.getSize()
            max_b, max_h = 48 * mm, 26 * mm
            f = min(max_b / bw, max_h / bh)
            c.drawImage(bild, W - rechts - bw * f, H - 12 * mm - bh * f, bw * f, bh * f, mask="auto")
        c.setFillColor(TEAL)
        c.setFont(B, 20)
        c.drawString(links, H - 22 * mm, e["firma"] or "")
        c.setFont(N, 8.5)
        c.setFillColor(GRAU)
        c.drawString(links, H - 28 * mm, " · ".join(v for v in [e["inhaber"], e["strasse"], e["plz_ort"]] if v))
        c.drawString(links, H - 32 * mm, " · ".join(v for v in [e["telefon"] and "Tel. " + e["telefon"], e["email"], e["web"]] if v))
        # Anschriftfeld (DIN 5008, Form B)
        y = H - 50 * mm
        c.setFont(N, 7)
        absender = " · ".join(v for v in [e["firma"], e["strasse"], e["plz_ort"]] if v)
        c.drawString(links, y, absender)
        c.setLineWidth(0.3)
        c.setStrokeColor(GRAU)
        c.line(links, y - 1.2 * mm, links + min(c.stringWidth(absender, N, 7), 85 * mm), y - 1.2 * mm)
        c.setFillColor(colors.black)
        c.setFont(N, 11)
        zeilen = [k["name"], k["ansprechpartner"], k["strasse"], f"{k['plz'] or ''} {k['ort'] or ''}".strip()]
        y -= 7 * mm
        for z in [z for z in zeilen if z]:
            c.drawString(links, y, z)
            y -= 5 * mm
        y = H - 50 * mm
        for i, (a, b) in enumerate(d["info"]):
            c.setFont(N, 8.5)
            c.setFillColor(GRAU)
            c.drawRightString(W - rechts - 32 * mm, y, a + ":")
            c.setFont(B if i == 0 else N, 10)
            c.setFillColor(colors.black)
            c.drawRightString(W - rechts, y, b)
            y -= 5.5 * mm
        c.restoreState()

    rahmen1 = Frame(links, 32 * mm, W - links - rechts, H - 32 * mm - 100 * mm, id="f1", leftPadding=0, rightPadding=0)
    rahmen2 = Frame(links, 32 * mm, W - links - rechts, H - 32 * mm - 22 * mm, id="f2", leftPadding=0, rightPadding=0)
    doc = BaseDocTemplate(str(datei), pagesize=A4, title=d["titel"], author=e.get("inhaber") or kern.INHABER_NAME)
    doc.addPageTemplates([PageTemplate("erste", [rahmen1], onPage=erste_seite, autoNextPageTemplate="folge"),
                          PageTemplate("folge", [rahmen2], onPage=seite)])
    breite = W - links - rechts
    story = [P(x(d["titel"]), f=B, s=16, textColor=ROT if d["art"] == "Stornorechnung" else colors.black), Spacer(1, 4 * mm)]
    # 3.3: wer den Beleg angelegt hat (Stand beim Anlegen – ältere Belege haben keinen Eintrag und bleiben unverändert)
    kontakt = kern.ansprechpartner_zeile(kern.ansprechpartner_von(d["kopf"]))
    if kontakt:
        story[1:1] = [Spacer(1, 1.5 * mm), P("Ihr Kontakt: " + x(kontakt), s=9, textColor=GRAU)]

    if d["art"] == "Mahnung":
        m, r = d["mahnung"], d["kopf"]
        name = (k["ansprechpartner"] or "").strip()
        story += [P(f"Guten Tag{' ' + x(name) if name else ''},"), Spacer(1, 3 * mm)]
        if m["stufe"] == 1:
            text = (f"sicher ist es Ihrer Aufmerksamkeit entgangen: Für die Rechnung Nr. <b>{x(r['nr'])}</b> vom "
                    f"{datum_de(r['datum'])} konnte ich bis heute keinen vollständigen Zahlungseingang feststellen.")
        else:
            text = (f"leider ist die Rechnung Nr. <b>{x(r['nr'])}</b> vom {datum_de(r['datum'])} trotz Zahlungserinnerung "
                    f"weiterhin offen. Ich bitte Sie, den offenen Betrag nun umgehend zu begleichen.")
        story += [P(text), Spacer(1, 5 * mm)]
        # Werte so, wie sie beim Erstellen der Mahnung galten (bleiben beim erneuten Öffnen gleich)
        gebuehren = sum(x_["gebuehr"] for x_ in db.mahnungen(r["id"]) if x_["stufe"] <= m["stufe"])
        bezahlt_damals = kern.runde(r["netto"] + r["ust"] + gebuehren - m["offen"])
        zeilen = [["Rechnungsbetrag", euro(r["netto"] + r["ust"])]]
        if bezahlt_damals > 0.004:
            zeilen.append(["bereits bezahlt", "− " + euro(bezahlt_damals)])
        if gebuehren > 0.004:
            zeilen.append(["Mahngebühren", euro(gebuehren)])
        zeilen.append([P("<b>Offener Betrag</b>"), P(f"<b>{euro(m['offen'])}</b>", alignment=2)])
        t = Table([[P(a) if isinstance(a, str) else a, P(b, alignment=2) if isinstance(b, str) else b] for a, b in zeilen],
                  colWidths=[breite - 45 * mm, 45 * mm])
        t.setStyle(TableStyle([("LINEABOVE", (0, -1), (-1, -1), 1, TEAL), ("LINEBELOW", (0, -1), (-1, -1), 1.5, TEAL),
                               ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
        story += [t, Spacer(1, 6 * mm),
                  P(f"Bitte überweisen Sie den offenen Betrag bis zum <b>{datum_de(m['frist'])}</b> unter Angabe der "
                    f"Rechnungsnummer <b>{x(r['nr'])}</b> auf das unten genannte Konto."),
                  Spacer(1, 3 * mm),
                  P("Sollte sich Ihre Zahlung mit diesem Schreiben überschnitten haben, betrachten Sie es bitte als gegenstandslos.",
                    s=9.5, textColor=GRAU)]
        qr = girocode_daten(e, m["offen"], r["nr"]) if m["offen"] > 0.004 else None
        if qr:
            story += [Spacer(1, 4 * mm), _girocode_block(qr, m["offen"], r["nr"], breite, P, GRAU, B)]
        if m["stufe"] == 3:
            story += [Spacer(1, 3 * mm), P("Sollte der Betrag bis zu diesem Termin nicht eingegangen sein, behalte ich mir "
                                           "weitere Schritte vor.", s=9.5)]
        story += [Spacer(1, 8 * mm), P("Mit freundlichen Grüßen"), P(x(e["inhaber"] or e["firma"] or ""))]
        doc.build(story)
        return datei

    if d.get("einleitung"):
        story += [P(x(d["einleitung"])), Spacer(1, 4 * mm)]
    fak = d["faktor"]
    kopf = [P("<b>Pos.</b>", f=B, s=9, textColor=colors.white, alignment=1),
            P("<b>Beschreibung</b>", f=B, s=9, textColor=colors.white),
            P("<b>Menge</b>", f=B, s=9, textColor=colors.white, alignment=2),
            P("<b>Einzelpreis</b>", f=B, s=9, textColor=colors.white, alignment=2),
            P("<b>Gesamt</b>", f=B, s=9, textColor=colors.white, alignment=2)]
    daten = [kopf]
    netto = 0.0
    for p in d["pos"]:
        menge = zahl_de(p["menge"], 0) if float(p["menge"]).is_integer() else zahl_de(p["menge"], 2)
        ges = kern.runde(p["preis"] * p["menge"])
        netto += ges
        daten.append([P(str(p["pos"]), s=9.5, alignment=1), P(x(p["beschreibung"]), s=9.5), P(menge, s=9.5, alignment=2),
                      P(euro(fak * p["preis"]), s=9.5, alignment=2), P(euro(fak * ges), s=9.5, alignment=2)])
    netto = kern.runde(netto)
    t = Table(daten, colWidths=[12 * mm, breite - 12 * mm - 18 * mm - 28 * mm - 28 * mm, 18 * mm, 28 * mm, 28 * mm], repeatRows=1)
    stil = [("BACKGROUND", (0, 0), (-1, 0), ROT if fak < 0 else TEAL), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#C5D0D4")),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]
    for i in range(2, len(daten), 2):
        stil.append(("BACKGROUND", (0, i), (-1, i), HELL))
    t.setStyle(TableStyle(stil))
    story += [t, Spacer(1, 5 * mm)]

    ust = 0 if d["ku"] else kern.runde(netto * d["ust_satz"] / 100)
    summen = []
    if d["ku"]:
        summen.append(["", P("Gesamtbetrag", f=B, alignment=2), P(euro(fak * netto), f=B, alignment=2)])
    else:
        summen += [["", P("Summe netto", alignment=2), P(euro(fak * netto), alignment=2)],
                   ["", P(f"zzgl. USt {zahl_de(d['ust_satz'], 0)} %", alignment=2), P(euro(fak * ust), alignment=2)],
                   ["", P("Gesamtbetrag", f=B, alignment=2), P(euro(fak * (netto + ust)), f=B, alignment=2)]]
    ts = Table(summen, colWidths=[breite - 72 * mm, 44 * mm, 28 * mm])
    ts.setStyle(TableStyle([("LINEABOVE", (1, -1), (-1, -1), 1, TEAL), ("LINEBELOW", (1, -1), (-1, -1), 1.5, TEAL),
                            ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
    schluss = [ts, Spacer(1, 7 * mm)]
    if d["ku"]:
        schluss += [P("Gemäß § 19 UStG wird keine Umsatzsteuer berechnet (Kleinunternehmerregelung).", f=I, s=9), Spacer(1, 2 * mm)]
    schluss.append(P(d["zahltext"]))
    if d["art"] == "Rechnung":
        r = d["kopf"]
        offen = kern.runde(r["netto"] + r["ust"] - r["bezahlt"])
        qr = girocode_daten(e, offen, r["nr"]) if r["status"] != "Storniert" and offen > 0.004 else None
        if qr:
            schluss += [Spacer(1, 4 * mm), _girocode_block(qr, offen, r["nr"], breite, P, GRAU, B)]
    if d.get("notiz"):
        schluss += [Spacer(1, 3 * mm), P(x(d["notiz"]).replace("\n", "<br/>"))]
    if d.get("hinweise"):     # 3.29: Hinweise zum Material
        schluss += [Spacer(1, 4 * mm), P("<b>Hinweise zum Material:</b> " + " ".join(x(h) for h in d["hinweise"]),
                                         s=8.8, textColor=colors.HexColor("#33424A"))]
    wtext = widerruf_hinweis(d.get("widerruf"), e) if d["art"] == "Angebot" else ""
    if wtext:
        schluss += [Spacer(1, 4 * mm), P(wtext, s=8.8, textColor=colors.HexColor("#33424A"))]
    schluss += [Spacer(1, 7 * mm), P(x(d.get("schluss") or "")), P(x(e["inhaber"] or ""))]
    story.append(KeepTogether(schluss))
    if d["art"] == "Angebot" and d.get("widerruf") in ("konstruktion", "standard"):
        story += widerrufsbelehrung_seite(d["widerruf"], e, P, B, TEAL)
    doc.build(story)
    return datei


def _web(e):
    return (e.get("web") or "").replace("https://", "").replace("http://", "").rstrip("/")


def widerruf_hinweis(art, e):
    """3.26: kurzer Hinweis unter dem Angebot – je nach Art des Auftrags."""
    from xml.sax.saxutils import escape as x
    if art == "sonder":
        return ("<b>Hinweis für Verbraucher:</b> Die angebotenen Teile werden nach Ihren Vorgaben bzw. eigens für Sie "
                "konstruiert und gefertigt. Ein Widerrufsrecht besteht dafür nicht (§ 312g Abs. 2 Nr. 1 BGB). "
                "Ihre gesetzlichen Rechte bei Mängeln bleiben unberührt.")
    if art == "konstruktion":
        return ("<b>Hinweis für Verbraucher:</b> Für die Konstruktionsleistung haben Sie ein Widerrufsrecht von 14 Tagen "
                "ab Vertragsschluss (Belehrung auf der nächsten Seite). Damit ich sofort beginnen kann, schreiben Sie bitte "
                "bei der Auftragserteilung dazu: <i>„Ich verlange ausdrücklich, dass Sie vor Ablauf der Widerrufsfrist mit "
                "der Leistung beginnen. Mir ist bekannt, dass mein Widerrufsrecht mit vollständiger Erbringung der "
                "Leistung erlischt.“</i>")
    if art == "standard":
        return ("<b>Hinweis für Verbraucher:</b> Für diese Artikel gilt das gesetzliche Widerrufsrecht von 14 Tagen. "
                f"Widerrufsbelehrung und Muster-Widerrufsformular finden Sie auf der nächsten Seite und unter "
                f"{x(_web(e))}/kundeninformationen.html.")
    return ""


def widerrufsbelehrung_seite(art, e, P, B, TEAL):
    """3.26: Widerrufsbelehrung (Muster nach Anlage 1 EGBGB) und Muster-Widerrufsformular als eigene Seite."""
    from reportlab.platypus import PageBreak, Spacer
    from reportlab.lib.units import mm
    from xml.sax.saxutils import escape as x
    anschrift = x(", ".join(v for v in [e.get("firma"), e.get("inhaber"), e.get("strasse"), e.get("plz_ort")] if v)
                  + (f", E-Mail: {e['email']}" if e.get("email") else ""))
    H = lambda t: P(t, f=B, s=11, textColor=TEAL, spaceBefore=6, spaceAfter=3)
    T = lambda t: P(t, s=9, spaceAfter=4)
    if art == "standard":
        frist = ("Die Widerrufsfrist beträgt vierzehn Tage ab dem Tag, an dem Sie oder ein von Ihnen benannter Dritter, der "
                 "nicht der Beförderer ist, die Waren in Besitz genommen haben bzw. hat.")
        folgen_extra = [T("Ich kann die Rückzahlung verweigern, bis ich die Waren wieder zurückerhalten habe oder bis Sie den "
                          "Nachweis erbracht haben, dass Sie die Waren zurückgesandt haben, je nachdem, welches der frühere "
                          "Zeitpunkt ist."),
                        T("Sie haben die Waren unverzüglich und in jedem Fall spätestens binnen vierzehn Tagen ab dem Tag, an "
                          "dem Sie mich über den Widerruf dieses Vertrags unterrichten, an mich zurückzusenden oder zu "
                          "übergeben. Die Frist ist gewahrt, wenn Sie die Waren vor Ablauf der Frist von vierzehn Tagen "
                          "absenden."),
                        T("Sie tragen die unmittelbaren Kosten der Rücksendung der Waren."),
                        T("Sie müssen für einen etwaigen Wertverlust der Waren nur aufkommen, wenn dieser Wertverlust auf einen "
                          "zur Prüfung der Beschaffenheit, Eigenschaften und Funktionsweise der Waren nicht notwendigen "
                          "Umgang mit ihnen zurückzuführen ist.")]
        gegenstand = "den Kauf der folgenden Waren"
    else:
        frist = "Die Widerrufsfrist beträgt vierzehn Tage ab dem Tag des Vertragsabschlusses."
        folgen_extra = [T("Haben Sie verlangt, dass die Dienstleistungen während der Widerrufsfrist beginnen sollen, so haben "
                          "Sie mir einen angemessenen Betrag zu zahlen, der dem Anteil der bis zu dem Zeitpunkt, zu dem Sie "
                          "mich von der Ausübung des Widerrufsrechts hinsichtlich dieses Vertrags unterrichten, bereits "
                          "erbrachten Dienstleistungen im Vergleich zum Gesamtumfang der im Vertrag vorgesehenen "
                          "Dienstleistungen entspricht.")]
        gegenstand = "die Erbringung der folgenden Dienstleistung"
    teile = [PageBreak(), P("Widerrufsbelehrung", f=B, s=15, textColor=TEAL, spaceAfter=6), H("Widerrufsrecht"),
             T("Sie haben das Recht, binnen vierzehn Tagen ohne Angabe von Gründen diesen Vertrag zu widerrufen."), T(frist),
             T(f"Um Ihr Widerrufsrecht auszuüben, müssen Sie mich ({anschrift}) mittels einer eindeutigen Erklärung (z. B. ein "
               "mit der Post versandter Brief oder E-Mail) über Ihren Entschluss, diesen Vertrag zu widerrufen, informieren. "
               "Sie können dafür das beigefügte Muster-Widerrufsformular verwenden, das jedoch nicht vorgeschrieben ist."),
             T("Zur Wahrung der Widerrufsfrist reicht es aus, dass Sie die Mitteilung über die Ausübung des Widerrufsrechts "
               "vor Ablauf der Widerrufsfrist absenden."),
             H("Folgen des Widerrufs"),
             T("Wenn Sie diesen Vertrag widerrufen, habe ich Ihnen alle Zahlungen, die ich von Ihnen erhalten habe, "
               + ("einschließlich der Lieferkosten (mit Ausnahme der zusätzlichen Kosten, die sich daraus ergeben, dass Sie "
                  "eine andere Art der Lieferung als die von mir angebotene, günstigste Standardlieferung gewählt haben), "
                  if art == "standard" else "")
               + "unverzüglich und spätestens binnen vierzehn Tagen ab dem Tag zurückzuzahlen, an dem die Mitteilung über "
               "Ihren Widerruf dieses Vertrags bei mir eingegangen ist. Für diese Rückzahlung verwende ich dasselbe "
               "Zahlungsmittel, das Sie bei der ursprünglichen Transaktion eingesetzt haben, es sei denn, mit Ihnen wurde "
               "ausdrücklich etwas anderes vereinbart; in keinem Fall werden Ihnen wegen dieser Rückzahlung Entgelte berechnet.")]
    teile += folgen_extra
    teile += [P("Ende der Widerrufsbelehrung", s=8, textColor=TEAL, spaceAfter=10), Spacer(1, 4 * mm),
              P("Muster-Widerrufsformular", f=B, s=12, textColor=TEAL, spaceAfter=4),
              P("(Wenn Sie den Vertrag widerrufen wollen, dann füllen Sie bitte dieses Formular aus und senden Sie es zurück.)", s=8.5),
              T(f"– An {anschrift}"),
              T(f"– Hiermit widerrufe(n) ich/wir (*) den von mir/uns (*) abgeschlossenen Vertrag über {gegenstand} (*)"),
              T("– Bestellt am (*)/erhalten am (*)"), T("– Name des/der Verbraucher(s)"), T("– Anschrift des/der Verbraucher(s)"),
              T("– Unterschrift des/der Verbraucher(s) (nur bei Mitteilung auf Papier)"), T("– Datum"),
              P("(*) Unzutreffendes streichen.", s=8)]
    return teile


def brief_platzhalter(db, b, text):
    """Platzhalter in Betreff/Text eines Briefs ersetzen (3.21)."""
    e = db.einstellungen()
    k = db.kunde(b["kunde_id"]) if b["kunde_id"] else None
    name = ((k["ansprechpartner"] or "").strip() or k["name"]) if k else (b["empfaenger"].splitlines() or [""])[0]
    werte = {"{NAME}": name, "{FIRMA}": e["firma"], "{INHABER}": e["inhaber"], "{DATUM}": datum_de(b["datum"]),
             "{KDNR}": k["kdnr"] if k else "", "{STEUERNR}": e.get("steuernr") or "", "{NR}": b["nr"]}
    for a_, b_ in werte.items():
        text = text.replace(a_, b_ or "")
    return text


def erzeuge_brief_pdf(db, bid, ordner) -> Path:
    """Brief nach DIN 5008 (Form B, Fensterumschlag DL) mit Briefkopf wie auf den Rechnungen."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.utils import ImageReader
    from reportlab.platypus import BaseDocTemplate, Frame, PageTemplate, Paragraph, Spacer

    b = db.brief(bid)
    if not b:
        raise ValueError("Unbekannter Brief.")
    e = dict(db.einstellungen())
    e["email"] = kern.absender_mail(e, "Brief")
    N, B, I = kern._schriften()
    TEAL = colors.HexColor("#1F4E5F")
    GRAU = colors.HexColor("#6B7B83")
    W, H = A4
    links, rechts = 25 * mm, 20 * mm
    logo = logo_pfad(db.logo_fuer(b["logo"]))
    betreff = brief_platzhalter(db, b, b["betreff"])
    text = brief_platzhalter(db, b, b["text"])
    datei = Path(ordner) / f"Brief_{re.sub(r'[^A-Za-z0-9_-]', '-', b['nr'])}.pdf"
    fusszeilen = [
        " · ".join(v for v in [e["firma"], e["inhaber"], e["strasse"], e["plz_ort"]] if v),
        " · ".join(v for v in [e["bank"] and "Bank: " + e["bank"], e["iban"] and "IBAN: " + e["iban"],
                               e["bic"] and "BIC: " + e["bic"]] if v),
        " · ".join(v for v in [e["steuernr"] and "Steuernr.: " + e["steuernr"],
                               e.get("ust_idnr") and "USt-IdNr.: " + e["ust_idnr"],
                               e["telefon"] and "Tel. " + e["telefon"], e["email"], e["web"]] if v),
    ]

    def seite(c, doc):
        c.saveState()
        c.setStrokeColor(TEAL)
        c.setLineWidth(0.6)
        c.line(links, 24 * mm, W - rechts, 24 * mm)
        c.setFont(N, 7.5)
        c.setFillColor(GRAU)
        for i, z in enumerate(fusszeilen):
            c.drawCentredString(W / 2, 19 * mm - i * 3.8 * mm, z)
        c.drawRightString(W - rechts, 28 * mm, f"Seite {doc.page}")
        if doc.page > 1:
            c.setFont(B, 9)
            c.setFillColor(TEAL)
            c.drawString(links, H - 15 * mm, f"{e['firma']} – {betreff} (Fortsetzung)")
        c.restoreState()

    def erste_seite(c, doc):
        seite(c, doc)
        c.saveState()
        # Falzmarken (105 mm / 210 mm) und Lochmarke (148,5 mm) für DIN-lang-Fensterumschläge
        c.setStrokeColor(GRAU)
        c.setLineWidth(0.3)
        for y_mm, l_mm in ((105, 5), (148.5, 7), (210, 5)):
            c.line(4 * mm, H - y_mm * mm, (4 + l_mm) * mm, H - y_mm * mm)
        if logo:
            bild = ImageReader(str(logo))
            bw, bh = bild.getSize()
            f = min(48 * mm / bw, 26 * mm / bh)
            c.drawImage(bild, W - rechts - bw * f, H - 12 * mm - bh * f, bw * f, bh * f, mask="auto")
        c.setFillColor(TEAL)
        c.setFont(B, 20)
        c.drawString(links, H - 22 * mm, e["firma"] or "")
        c.setFont(N, 8.5)
        c.setFillColor(GRAU)
        c.drawString(links, H - 28 * mm, " · ".join(v for v in [e["inhaber"], e["strasse"], e["plz_ort"]] if v))
        c.drawString(links, H - 32 * mm, " · ".join(v for v in [e["telefon"] and "Tel. " + e["telefon"], e["email"], e["web"]] if v))
        # Anschriftfeld (DIN 5008, Form B)
        y = H - 50 * mm
        c.setFont(N, 7)
        absender = " · ".join(v for v in [e["firma"], e["strasse"], e["plz_ort"]] if v)
        c.drawString(links, y, absender)
        c.line(links, y - 1.2 * mm, links + min(c.stringWidth(absender, N, 7), 85 * mm), y - 1.2 * mm)
        c.setFillColor(colors.black)
        c.setFont(N, 11)
        y -= 7 * mm
        for z in b["empfaenger"].splitlines()[:6]:
            c.drawString(links, y, z)
            y -= 5 * mm
        y = H - 50 * mm
        info = [("Datum", datum_de(b["datum"])), ("Unser Zeichen", b["nr"])] + ([("Kunden-Nr.", b["kdnr"])] if b["kdnr"] else [])
        for a_, w_ in info:
            c.setFont(N, 8.5)
            c.setFillColor(GRAU)
            c.drawRightString(W - rechts - 32 * mm, y, a_ + ":")
            c.setFont(N, 10)
            c.setFillColor(colors.black)
            c.drawRightString(W - rechts, y, w_)
            y -= 5.5 * mm
        c.restoreState()

    st = ParagraphStyle("t", fontName=N, fontSize=11, leading=15)
    rahmen1 = Frame(links, 32 * mm, W - links - rechts, H - 32 * mm - 100 * mm, id="f1", leftPadding=0, rightPadding=0)
    rahmen2 = Frame(links, 32 * mm, W - links - rechts, H - 32 * mm - 22 * mm, id="f2", leftPadding=0, rightPadding=0)
    doc = BaseDocTemplate(str(datei), pagesize=A4, title=betreff, author=e.get("inhaber") or kern.INHABER_NAME)
    doc.addPageTemplates([PageTemplate("erste", [rahmen1], onPage=erste_seite, autoNextPageTemplate="folge"),
                          PageTemplate("folge", [rahmen2], onPage=seite)])
    story = [Paragraph(x(betreff), ParagraphStyle("b", fontName=B, fontSize=12, leading=16)), Spacer(1, 7 * mm)]
    for absatz in re.split(r"\n\s*\n", text.strip()):
        story += [Paragraph(x(absatz).replace("\n", "<br/>"), st), Spacer(1, 4 * mm)]
    doc.build(story)
    return datei


def mail_texte_beleg(db, art, bid):
    """(Empfänger, Betreff, Text) für Rechnung, Angebot, Stornorechnung, Mahnung,
    Zahlung (bid = Zahlungs-ID, Zahlungsbestätigung) oder Versand (bid = Rechnungs-ID, Versandbestätigung)."""
    e = db.einstellungen()
    if art == "Rechnung":
        return kern.mail_texte(db, bid)
    if art == "Brief":
        b = db.brief(bid)
        if not b:
            raise ValueError("Unbekannter Brief.")
        betreff_b = brief_platzhalter(db, b, b["betreff"])
        t = {"{BETREFF}": betreff_b, "{NR}": b["nr"]}
        betreff, text = e["mail_betreff_brief"], e["mail_text_brief"]
        for a_, b_ in t.items():
            betreff, text = betreff.replace(a_, b_), text.replace(a_, b_)
        betreff, text = brief_platzhalter(db, b, betreff), brief_platzhalter(db, b, text)
        return (b["email"] or "").strip(), betreff, text
    if art == "Zahlung":
        z = db.con.execute("SELECT * FROM zahlungen WHERE id=?", (bid,)).fetchone()
        if not z:
            raise ValueError("Unbekannte Zahlung.")
        if z["betrag"] <= 0:
            raise ValueError("Für Erstattungen gibt es keine Zahlungsbestätigung.")
        r = db.rechnung(z["rechnung_id"])
        k = db.kunde(r["kunde_id"])
        offen = r["offen_betrag"]
        stand = ("Die Rechnung ist damit vollständig bezahlt." if offen <= 0.004
                 else f"Offen sind noch {euro(offen)}.")
        werte = {"{NR}": r["nr"], "{RECHNUNG}": r["nr"], "{BETRAG}": euro(z["betrag"]), "{DATUM}": datum_de(z["datum"]),
                 "{STAND}": stand, "{OFFEN}": euro(max(offen, 0))}
        betreff, text = e["mail_betreff_zahlung"], e["mail_text_zahlung"]
    elif art == "Versand":
        r = db.rechnung(bid)
        if not r:
            raise ValueError("Unbekannte Rechnung.")
        k = db.kunde(r["kunde_id"])
        v = db.versand_daten(bid)
        werte = {"{NR}": r["nr"], "{RECHNUNG}": r["nr"], "{DIENST}": v["dienst"], "{SENDUNGSNUMMER}": v["sendungsnummer"],
                 "{LINK}": v["verfolgen"]}
        betreff, text = e["mail_betreff_versand"], e["mail_text_versand"]
        if not v["sendungsnummer"]:
            # ohne Sendungsnummer die Zeilen mit Nummer/Link weglassen
            text = "\n".join(z for z in text.split("\n") if "{SENDUNGSNUMMER}" not in z and "{LINK}" not in z)
    elif art == "Angebot":
        a = db.angebot(bid)
        k = db.kunde(a["kunde_id"])
        werte = {"{NR}": a["nr"], "{BETRAG}": euro(a["brutto"]), "{GUELTIG}": datum_de(a["gueltig_bis"])}
        betreff, text = e["mail_betreff_angebot"], e["mail_text_angebot"]
    elif art == "Stornorechnung":
        r = db.rechnung(bid)
        k = db.kunde(r["kunde_id"])
        werte = {"{NR}": r["storno_nr"], "{RECHNUNG}": r["nr"], "{BETRAG}": euro(r["brutto"])}
        betreff, text = e["mail_betreff_storno"], e["mail_text_storno"]
    else:
        m = db.mahnung(bid)
        r = db.rechnung(m["rechnung_id"])
        k = db.kunde(r["kunde_id"])
        werte = {"{NR}": r["nr"], "{RECHNUNG}": r["nr"], "{BETRAG}": euro(m["offen"]), "{FRIST}": datum_de(m["frist"]),
                 "{STUFE}": kern.MAHNSTUFEN[m["stufe"]]}
        betreff, text = e["mail_betreff_mahnung"], e["mail_text_mahnung"]
    kopf = a if art == "Angebot" else r
    werte.update({"{NAME}": (k["ansprechpartner"] or "").strip() or k["name"], "{FIRMA}": e["firma"], "{INHABER}": e["inhaber"],
                  "{ANSPRECHPARTNER}": (kern.ansprechpartner_von(kopf) or {}).get("name") or e["inhaber"]})
    for a_, b_ in werte.items():
        betreff = betreff.replace(a_, b_ or "")
        text = text.replace(a_, b_ or "")
    return (k["email"] or "").strip(), betreff, text
