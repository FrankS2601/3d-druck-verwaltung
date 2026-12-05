# -*- coding: utf-8 -*-
"""Verfahrensdokumentation (GoBD) und Datenauskunft (DSGVO) – automatisch aus den aktuellen Daten befüllt."""
import datetime as dt
from pathlib import Path
from xml.sax.saxutils import escape as x

import kern
from kern import datum_de, euro


def _basis():
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, Table, TableStyle
    N, B, I = kern._schriften()
    TEAL = colors.HexColor("#1F4E5F")
    GRAU = colors.HexColor("#6B7B83")
    HELL = colors.HexColor("#EEF4F5")

    def P(t, f=N, s=10, **kw):
        return Paragraph(t, ParagraphStyle("x", fontName=f, fontSize=s, leading=s * 1.35, spaceAfter=kw.pop("after", 4), **kw))

    def H1(t):
        return P(x(t), f=B, s=15, textColor=TEAL, after=6, spaceBefore=10)

    def H2(t):
        return P(x(t), f=B, s=11.5, textColor=TEAL, after=3, spaceBefore=6)

    def tab(z, br):
        t = Table([[P(c, s=9) if isinstance(c, str) else c for c in zeile] for zeile in z], colWidths=[b * mm for b in br], repeatRows=1)
        t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), HELL), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                               ("LINEBELOW", (0, 0), (-1, -1), 0.25, colors.HexColor("#C5D0D4")),
                               ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3)]))
        return t

    def fuss(titel):
        def f(c, doc):
            c.saveState()
            c.setFont(N, 7.5)
            c.setFillColor(GRAU)
            c.drawString(20 * mm, 12 * mm, titel)
            c.drawRightString(190 * mm, 12 * mm, f"Seite {doc.page}")
            c.restoreState()
        return f
    return dict(A4=A4, mm=mm, P=P, H1=H1, H2=H2, tab=tab, fuss=fuss, GRAU=GRAU, B=B)


def verfahrensdokumentation_pdf(db, ziel: Path, version="", sicherung=None) -> Path:
    from reportlab.platypus import SimpleDocTemplate, Spacer, PageBreak
    b = _basis()
    P, H1, H2, tab, mm = b["P"], b["H1"], b["H2"], b["tab"], b["mm"]
    e = db.einstellungen()
    ku = e.get("ku") == "1"
    heute = dt.date.today()
    benutzer = db.con.execute("SELECT name, anzeigename, rolle, aktiv, erstellt FROM benutzer ORDER BY rolle, name").fetchall()
    erste = db.con.execute("SELECT MIN(datum) FROM rechnungen").fetchone()[0]
    LUECKE = "<font color='#B3261E'>[bitte ergänzen]</font>"

    s = [P(x(e.get("firma") or ""), f=b["B"], s=11, textColor=b["GRAU"]),
         P("Verfahrensdokumentation", f=b["B"], s=24, after=2),
         P("zur ordnungsmäßigen Buchführung und Aufbewahrung (GoBD)", s=12, textColor=b["GRAU"]),
         Spacer(1, 4 * mm),
         P(f"Stand: {heute.strftime('%d.%m.%Y')} · erstellt mit 3D-Druck-Verwaltung {x(version)} · "
           f"Teile in <font color='#B3261E'>Rot</font> fehlen noch – in den Einstellungen unter „Verfahrensdokumentation“ eintragen oder von Hand ergänzen; dann ausdrucken, unterschreiben und mit den "
           f"Unterlagen aufbewahren. Bei Änderungen am Ablauf eine neue Fassung erstellen und die alte aufheben.", s=9,
           textColor=b["GRAU"]),
         H1("1. Allgemeine Beschreibung"),
         tab([["Angabe", "Inhalt"],
              ["Unternehmen", x(e.get("firma") or "") or LUECKE],
              ["Inhaber/in", x(e.get("inhaber") or "") or LUECKE],
              ["Anschrift", x(", ".join(v for v in [e.get("strasse"), e.get("plz_ort")] if v)) or LUECKE],
              ["Steuernummer / USt-IdNr.", x(" / ".join(v for v in [e.get("steuernr"), e.get("ust_idnr")] if v)) or LUECKE],
              ["Tätigkeit", x(e.get("vd_taetigkeit") or "") or
               ("3D-Druck-Dienstleistungen und Verkauf von 3D-gedruckten Teilen (Kleingewerbe). " + LUECKE + " (ggf. genauer)")],
              ["Gewinnermittlung", "Einnahmen-Überschuss-Rechnung (§ 4 Abs. 3 EStG), Zuflussprinzip"],
              ["Umsatzsteuer", "Kleinunternehmer nach § 19 UStG – keine Umsatzsteuer auf Rechnungen" if ku
               else f"Regelbesteuerung, Steuersatz {x(e.get('ust_satz'))} %"],
              ["Beginn der Aufzeichnungen im Programm", datum_de(erste) if erste else "noch keine Rechnungen"],
              ["Verantwortlich für die Buchführung", x(e.get("inhaber") or "") or LUECKE],
              ["Steuerberatung", x(e.get("vd_steuerberatung") or "") or (LUECKE + " (Name, Anschrift – oder „keine“)")]], [55, 115]),
         H1("2. Eingesetzte Hard- und Software"),
         tab([["Komponente", "Beschreibung"],
              ["Server", "Raspberry Pi 4 im Heimnetz, Betriebssystem Raspberry Pi OS (Debian), Daten auf SSD. Standort: " + (x(e.get("vd_standort") or "") or LUECKE)],
              ["Programm", f"3D-Druck-Verwaltung {x(version)} (eigene Software): Server mit SQLite-Datenbank, Windows-Programm "
                           "am PC, Web-App am iPad. Alle Geräte arbeiten auf derselben Datenbank auf dem Server."],
              ["Arbeitsplätze", "Windows-PC (Windows-Programm, Versand über Microsoft Outlook) und iPad (Web-App in Safari)."],
              ["Zugriff von außen", "Nur über verschlüsseltes VPN (WireGuard, FRITZ!Box). Der Server ist nicht direkt aus dem Internet erreichbar."],
              ["Datensicherung", "Täglich automatisch auf dem Server und in Microsoft OneDrive (siehe Abschnitt 5)."]], [40, 130]),
         H1("3. Benutzer und Berechtigungen"),
         P("Jede Person arbeitet mit eigenem Benutzerkonto und Passwort. Die Rechte werden auf dem Server bei jeder Anfrage "
           "geprüft. Gesperrte Konten bleiben zur Nachvollziehbarkeit erhalten."),
         tab([["Benutzer", "Anzeigename", "Rolle", "Status", "angelegt"]] +
             [[x(u["name"]), x(u["anzeigename"] or ""), x(u["rolle"]), "aktiv" if u["aktiv"] else "gesperrt",
               datum_de((u["erstellt"] or "")[:10])] for u in benutzer], [32, 50, 32, 22, 34]),
         Spacer(1, 2 * mm),
         tab([["Rolle", "Berechtigung"],
              ["Inhaber", "alle Funktionen, Firmeneinstellungen, Stornos, Benutzerverwaltung, Protokoll, Datensicherung"],
              ["Mitarbeiter", "Angebote, Rechnungen, Zahlungen, Mahnungen, Kunden, Material und Ausgaben – keine Einstellungen, "
                              "Stornos oder Benutzer"],
              ["Nur ansehen", "Lesezugriff auf alle Daten, Belege und das Änderungsprotokoll (z. B. Steuerberatung)"]], [32, 138]),
         PageBreak(),
         H1("4. Abläufe"),
         H2("4.1 Angebot und Rechnung"),
         P("Angebote erhalten eine fortlaufende Nummer (A<Jahr>-<lfd. Nr.>), Rechnungen eine fortlaufende Nummer "
           "(<Jahr>-<lfd. Nr.>), die das Programm automatisch und lückenlos vergibt. Rechnungen enthalten die Pflichtangaben "
           "nach § 14 UStG. Solange eine Rechnung „Entwurf“ ist, kann sie geändert oder gelöscht werden. Mit dem Versand wird "
           "sie gesperrt; ihr PDF wird im selben Moment unveränderbar im Rechnungsarchiv abgelegt (Jahr/Monat)."),
         H2("4.2 Versand"),
         P("Versand als PDF per E-Mail (am PC über Microsoft Outlook, am iPad über die Mail-App). Auf Wunsch des Kunden "
           "zusätzlich als E-Rechnung im Format XRechnung (XML)."),
         H2("4.3 Zahlungseingang"),
         P("Zahlungseingänge werden mit Datum, Betrag und Zahlungsart (Überweisung, bar, PayPal, Karte, sonstiges) bei der "
           "Rechnung erfasst; Teilzahlungen sind möglich. Die Einnahmen werden nach dem Datum des Zahlungseingangs ermittelt. "
           "Barzahlungen werden zusätzlich durch eine Quittung belegt. " +
           (x(e.get("vd_bar") or "") or (LUECKE + " (z. B. Quittungsblock, Ablage)"))),
         H2("4.4 Mahnwesen"),
         P(f"Überfällige Rechnungen werden angezeigt. Es folgen Zahlungserinnerung, 1. und 2. Mahnung mit einer Frist von "
           f"{x(e.get('mahnfrist', '7'))} Tagen; die Schreiben werden archiviert."),
         H2("4.5 Korrekturen und Stornos"),
         P("Versendete Rechnungen werden nie gelöscht oder geändert. Eine fehlerhafte Rechnung wird durch eine Stornorechnung "
           "(ST-<Rechnungsnummer>) aufgehoben, die ebenfalls archiviert und dem Kunden geschickt wird; danach wird bei Bedarf "
           "eine neue Rechnung erstellt. Erstattungen werden als negative Zahlung erfasst."),
         H2("4.6 Ausgaben und Belege"),
         P("Jede betriebliche Ausgabe wird mit Datum, Lieferant, Betrag, Kategorie und Zahlungsart erfasst. Der Beleg wird als "
           "Foto oder PDF hinterlegt (Ablage Jahr/Monat). Papierbelege: " +
           (x(e.get("vd_papier") or "") or (LUECKE + " (aufbewahrt in Ordner … / nach dem Scannen vernichtet – nur zulässig, "
                                                    "wenn das Original kein Pflicht-Original ist)."))),
         H2("4.7 Material"),
         P("Filamentbestand: Einkäufe erhöhen den Bestand und werden zugleich als Ausgabe erfasst; Verbrauch ergibt sich aus "
           "den Rechnungspositionen sowie gebuchten Fehldrucken, Tests und Eigenbedarf; Abweichungen werden per Inventur korrigiert."),
         H1("5. Datensicherung, Archivierung und Aufbewahrung"),
         tab([["Was", "Wo", "Wie lange"],
              ["Datenbank (alle Daten)", "Server und OneDrive, täglich (Ordner Jahr/Monat)", "365 Tage (Tagesstände)"],
              ["Rechnungs-, Storno-, Mahn-PDFs", "Server und OneDrive (Rechnungen/Jahr/Monat)", "unbegrenzt, mind. 8 Jahre"],
              ["Belege zu Ausgaben", "Server und OneDrive (Belege/Jahr/Monat)", "unbegrenzt, mind. 8 Jahre"],
              ["Änderungsprotokoll", "in der Datenbank, nicht löschbar", "unbegrenzt"]], [50, 80, 40]),
         P(("Letzte OneDrive-Sicherung: " + x(sicherung)) if sicherung else "Letzte OneDrive-Sicherung: noch keine", s=9,
           textColor=b["GRAU"]),
         P("Die Wiederherstellung einer Sicherung ist in der Anleitung beschrieben und wurde zuletzt erprobt am: " +
           (x(e.get("vd_wiederherstellung") or "") or LUECKE)),
         H1("6. Internes Kontrollsystem"),
         P("• Fortlaufende, automatisch vergebene Nummern; keine Lücken durch Löschen (nur Entwürfe sind löschbar).<br/>"
           "• Versendete Rechnungen sind gesperrt; Korrektur nur per Stornorechnung.<br/>"
           "• Jede Änderung wird mit Zeit und Benutzer im Änderungsprotokoll festgehalten (inkl. alter und neuer Werte); "
           "das Protokoll kann im Programm nicht gelöscht oder geändert werden.<br/>"
           "• Persönliche Benutzerkonten mit Rollen; Sperre nach mehreren Fehlversuchen.<br/>"
           "• Tägliche, automatische Datensicherung außer Haus (OneDrive) mit Warnung bei Ausfall."),
         H1("7. Datenschutz (Verzeichnis der Verarbeitungstätigkeiten, Kurzfassung)"),
         tab([["Punkt", "Inhalt"],
              ["Verantwortlicher", x(", ".join(v for v in [e.get("firma"), e.get("inhaber"), e.get("strasse"), e.get("plz_ort"),
                                                         e.get("email")] if v)) or LUECKE],
              ["Zweck", "Angebots- und Auftragsabwicklung, Rechnungsstellung, Buchführung"],
              ["Rechtsgrundlage", "Art. 6 Abs. 1 lit. b DSGVO (Vertrag) und lit. c (gesetzliche Aufbewahrungspflichten)"],
              ["Daten", "Kundenname, Ansprechpartner, Anschrift, E-Mail, Telefon, Auftrags- und Rechnungsdaten"],
              ["Empfänger", "Steuerberatung, Finanzamt (bei Prüfung), Microsoft (OneDrive-Sicherung, Outlook), E-Mail-Anbieter"],
              ["Speicherdauer", f"Rechnungen und Belege {kern.AUFBEWAHRUNG_JAHRE} Jahre ab Ende des Kalenderjahres; danach "
                                "werden Kunden im Programm anonymisiert (Funktion „Kunde anonymisieren“)"],
              ["Schutzmaßnahmen", "Server im Heimnetz ohne Internetfreigabe, Zugriff von außen nur per VPN, persönliche Konten, "
                                  "Passwörter nur verschlüsselt gespeichert, verschlüsselte Verbindung (HTTPS), tägliche Sicherung"],
              ["Auskunft an Kunden", "Funktion „Datenauskunft“ beim Kunden (Art. 15 DSGVO)"]], [40, 130]),
         Spacer(1, 12 * mm),
         P("Ort, Datum: ______________________________    Unterschrift: ______________________________")]
    doc = SimpleDocTemplate(str(ziel), pagesize=b["A4"], leftMargin=20 * mm, rightMargin=20 * mm, topMargin=18 * mm,
                            bottomMargin=20 * mm, title="Verfahrensdokumentation")
    f = b["fuss"](f"Verfahrensdokumentation – {e.get('firma') or ''} – Stand {heute.strftime('%d.%m.%Y')}")
    doc.build(s, onFirstPage=f, onLaterPages=f)
    return ziel


def auskunft_pdf(db, kid, ziel: Path) -> Path:
    """Datenauskunft nach Art. 15 DSGVO für einen Kunden."""
    from reportlab.platypus import SimpleDocTemplate, Spacer
    b = _basis()
    P, H1, tab, mm = b["P"], b["H1"], b["tab"], b["mm"]
    e = db.einstellungen()
    d = db.auskunft(kid)
    k = d["kunde"]
    felder = [("Kunden-Nr.", "kdnr"), ("Name / Firma", "name"), ("Ansprechpartner", "ansprechpartner"), ("Straße", "strasse"),
              ("PLZ", "plz"), ("Ort", "ort"), ("E-Mail", "email"), ("Telefon", "telefon"), ("Notiz", "notiz")]
    s = [P(x(e.get("firma") or ""), f=b["B"], s=11, textColor=b["GRAU"]),
         P("Auskunft über gespeicherte personenbezogene Daten", f=b["B"], s=18),
         P(f"nach Art. 15 DSGVO · Stand {dt.date.today().strftime('%d.%m.%Y')}", textColor=b["GRAU"]),
         Spacer(1, 4 * mm),
         H1("Gespeicherte Stammdaten"),
         tab([["Feld", "Inhalt"]] + [[a, x(str(k.get(f) or "–"))] for a, f in felder], [45, 125]),
         H1("Zweck, Rechtsgrundlage, Dauer"),
         P("Die Daten werden zur Abwicklung von Angeboten und Aufträgen sowie zur Rechnungsstellung verarbeitet "
           "(Art. 6 Abs. 1 lit. b DSGVO) und wegen gesetzlicher Aufbewahrungspflichten gespeichert (Art. 6 Abs. 1 lit. c DSGVO, "
           f"§ 147 AO, § 14b UStG). Rechnungen werden {kern.AUFBEWAHRUNG_JAHRE} Jahre ab Ende des Kalenderjahres aufbewahrt und danach gelöscht."),
         P("Empfänger: Steuerberatung und Finanzbehörden im Rahmen der gesetzlichen Pflichten; technische Dienstleister für "
           "Datensicherung (Microsoft OneDrive) und E-Mail-Versand."),
         H1("Vorgänge"),
         tab([["Art", "Nummer", "Datum", "Status", "Betrag"]] +
             [["Rechnung", x(r["nr"]), datum_de(r["datum"]), x(r["status"]), euro(r["brutto"])] for r in d["rechnungen"]] +
             [["Angebot", x(a["nr"]), datum_de(a["datum"]), x(a["status"]), euro(a["brutto"])] for a in d["angebote"]] or
             [["–", "", "", "", ""]], [25, 35, 30, 40, 40]),
         Spacer(1, 6 * mm),
         P("Sie haben das Recht auf Berichtigung, Löschung (soweit keine Aufbewahrungspflicht besteht), Einschränkung der "
           "Verarbeitung, Datenübertragbarkeit sowie Beschwerde bei einer Datenschutz-Aufsichtsbehörde.", s=9),
         Spacer(1, 4 * mm),
         P(x(", ".join(v for v in [e.get("firma"), e.get("inhaber"), e.get("strasse"), e.get("plz_ort"), e.get("email")] if v)), s=9)]
    doc = SimpleDocTemplate(str(ziel), pagesize=b["A4"], leftMargin=20 * mm, rightMargin=20 * mm, topMargin=18 * mm,
                            bottomMargin=20 * mm, title="Datenauskunft")
    f = b["fuss"](f"Datenauskunft {k.get('kdnr')} – {e.get('firma') or ''}")
    doc.build(s, onFirstPage=f, onLaterPages=f)
    return ziel
