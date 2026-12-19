# Änderungen

## 3.54 (Dezember 2026)

- **Quittung bei Barzahlung:** Nach dem Erfassen einer Barzahlung fragt das Programm „Quittung jetzt drucken?“. A4-PDF:
  oben für den Kunden, unten Durchschrift; Quittungsnummer (z. B. 2026-008-Q1), Betrag in Ziffern und Worten,
  Kleinunternehmer-Hinweis bzw. enthaltene USt, Restbetrag, Unterschriftslinien.
- Quittungen werden im Rechnungsarchiv abgelegt (und damit gesichert).
- Zahlungsbestätigung einer Barzahlung: PC hängt die Quittung an; Web-App „Mit Quittung teilen …“.
- Nachträglich: Knopf „Quittung“ bei jeder Barzahlung in der Rechnung.

## 3.53 (Open-Source-Ausgabe, Dezember 2026)

**Drucker anderer Hersteller** – neben Bambu Lab jetzt auch:
- **Klipper / Moonraker** (Voron, Sovol, Qidi, Elegoo Neptune 4 …): Status, Restzeit, Schicht, Temperaturen, Vorschaubild, Gewicht, Kamera
- **Prusa – PrusaLink** (MK4, MK3.9, XL, MINI, CORE One): Status, Restzeit, Temperaturen, Vorschaubild
- **OctoPrint**: Status, Restzeit, Temperaturen, Kamera, Vorschaubild mit Plugin
- **Elegoo SDCP** (Centauri Carbon, Saturn/Mars): Status, Restzeit, Schicht, Temperaturen, Kamera, Licht
- Einstellungen → Drucker: Auswahl „Hersteller / Anschluss“, passende Felder und Hilfetexte je Drucker (Web-App und PC)
- Bestehende Bambu-Einträge bleiben unverändert gültig

**Kalkulation:** „Aus Slicer-Datei …“ liest jetzt auch normale **.gcode** aus PrusaSlicer, SuperSlicer und Cura.

**Ohne Raspberry Pi:** Die Einzelplatz-Variante ist auf den Stand 3.53 gebracht – Sicherungsprüfung im
OneDrive-Ordner, Hinweise in der Web-App, „Sicherung zurückholen“ im Windows-Programm.

**Website-Baukasten:** neutrale PHP-Dateien für Anfrageformular und Galerie mit Beispielseite.

## 3.17 – 3.52 (seit der letzten Open-Source-Ausgabe 3.16)

- Eigene Absender-Adressen je Belegart, Zahlungs- und Versandbestätigung per E-Mail, Outlook-Konto-Erkennung
- Mehrfarbdrucke als einzelne Positionen, Hinweise zum Material auf Belegen, Mindestpreis je Auftrag (abwählbar)
- Briefe und Briefvorlagen (DIN 5008), Absage-Mail mit Grund beim Ablehnen einer Anfrage
- Versand in Rechnung und Angebot, Deutsche Post als Versanddienst, Versandbeleg mit Foto
- Rechte einzeln je Benutzer, Änderungsprotokoll erweitert
- Kontoauszug einlesen (CSV, CAMT.053), Anlage-EÜR-Hilfe, DATEV-Paket für die Steuerberatung, Fahrtenbuch
- Widerrufshinweis im Angebot
- Auftragstafel, Druck-Warteschlange je Drucker, Lager für Zubehör, Wartungs-Erinnerungen nach Druckstunden
- Mehr Druckerdaten (Phase, Lüfter, AMS-Feuchte, Fehler-Klartexte), Vorschaubild und Gewicht der laufenden Datei,
  Kamera-Livebild, Lichtschalter, Detailansicht in der Statusanzeige
- Benachrichtigungen aufs Handy (ntfy), Sicherung per Knopf prüfen und einspielen
- Anfragen von der eigenen Website und Galerie mit freigegebenen Auftragsfotos
- Fotos mit der Handykamera direkt am Auftrag, automatische Verkleinerung
- Web-App als App auf Android, viele Korrekturen und Verbesserungen am PC-Programm (Skalierung, Fenstergrößen)
