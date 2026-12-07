# 3D-Druck-Verwaltung – nur PC (ohne Raspberry Pi)

Rechnungen, Angebote, Kunden, Material, Ausgaben und Bambu-Lab-Drucker für das **deutsche 3D-Druck-Kleingewerbe** –
komplett auf einem Windows-PC, ohne zusätzliche Hardware. Die Daten bleiben auf deinem Rechner; gesichert wird täglich
als Kopie in deinen OneDrive-Ordner.

> Mehrere PCs, Mitarbeiter, iPad jederzeit oder eine Statusanzeige? Dann ist die Variante **mit Raspberry Pi** besser:
> [3d-druck-verwaltung](https://github.com/FrankS2601/3d-druck-verwaltung). Ein Umzug geht später per Sicherung.

## Was das Programm kann

- **Rechnungen und Angebote** als PDF, Versand per Outlook, Teilzahlungen, Zahlungserinnerung und Mahnung,
  Stornorechnung, Angebot → Rechnung mit einem Klick
- **Kleinunternehmerregelung** (§ 19 UStG) oder Umsatzsteuer, fortlaufende Nummern, Änderungsprotokoll
- **E-Rechnung (XRechnung)** senden und empfangen, **GiroCode** zum Bezahlen mit der Banking-App
- **Kalkulation** aus Gramm, Druckzeit, Maschinensatz und Aufschlag – Werte direkt aus der **.gcode.3mf** von Bambu Studio
- **Material-Lager** mit Mindestbestand, Material aus dem **AMS** übernehmen, Fehldrucke und Inventur
- **Drucker live** (Bambu Lab P1S/A1 im Heimnetz): Fortschritt, Restzeit, Temperaturen, AMS
- **Ausgaben und Belege**, Umsatzübersicht fürs Finanzamt, Verfahrensdokumentation
- **Versand**: A4-Versandetikett mit Versandbeleg, Adresse für die DHL-Onlinefrankierung kopieren
- Passt sich der **Windows-Skalierung** an (z. B. Surface)

## Installation

1. Release-ZIP herunterladen und entpacken (Rechtsklick → *Alle extrahieren …*).
2. **Setup.bat** doppelklicken. Python wird bei Bedarf automatisch installiert (Internet nötig).
3. Im Setup dein Inhaber-Konto anlegen, danach das Programm starten und anmelden.
4. Unter **Einstellungen** Firmenname, Anschrift, Steuernummer und Bankverbindung eintragen.

Ausführlich: **Schnellstart-ohne-Pi.pdf** (2 Seiten) und **Anleitung.pdf** (Kapitel 6–10, 15–24, 26–28, 30).

Updates: neues Paket entpacken und Setup.bat erneut starten – Daten und Einstellungen bleiben erhalten.

## Wichtige Hinweise – bitte lesen

- **Keine Steuerberatung.** Das Programm ist **nicht** von Steuerberatung, Wirtschaftsprüfung oder Finanzamt geprüft oder
  zertifiziert. Ob es für deinen Betrieb ausreicht, klärst du selbst bzw. mit deiner Steuerberatung.
- **Sicherung prüfen:** OneDrive muss auf dem PC angemeldet sein. Die Wiederherstellung einmal ausprobieren.
- **Laptop:** Geräteverschlüsselung bzw. BitLocker einschalten – die Geschäftsdaten liegen auf dem Gerät.
- **Ohne Gewähr.** Kostenlos und ohne jede Gewährleistung (siehe `LICENSE`). Keine Haftung für Datenverlust, falsche
  Rechnungen oder steuerliche Folgen, soweit gesetzlich zulässig.
- Unabhängiges Projekt, keine Verbindung zu Bambu Lab, Microsoft oder Raspberry Pi Ltd.

## Lizenz

MIT-Lizenz – siehe [`LICENSE`](LICENSE). Verwendete Software anderer Hersteller: [`DRITTANBIETER.md`](DRITTANBIETER.md).
Der Programmcode wurde mit Unterstützung von KI (Claude von Anthropic) erstellt.

## Ordner

| Ordner/Datei | Inhalt |
|---|---|
| `Setup.bat` | Installation und Updates |
| `setup/programm/` | Windows-Programm |
| `setup/server/` | Datenteil (läuft unsichtbar auf dem PC) mit Web-App |
| `setup/nur-pc` | Kennzeichen: ohne Raspberry Pi installieren |
