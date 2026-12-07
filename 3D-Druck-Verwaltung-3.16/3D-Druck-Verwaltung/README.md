# 3D-Druck-Verwaltung

Rechnungen, Angebote, Kunden, Material und Drucker für ein kleines 3D-Druck-Gewerbe – auf einem
**Raspberry Pi** als Server, mit einem **Windows-Programm** am PC und einer **Web-App** fürs iPad oder Handy.
Alles läuft im eigenen Heimnetz; die Daten verlassen das Haus nur als Sicherung in deinem eigenen OneDrive
(über die verschlüsselte Verbindung zu OneDrive; die Dateien selbst liegen dort unverschlüsselt).

Gemacht für Kleingewerbe in Deutschland: Kleinunternehmerregelung (§ 19 UStG) oder normale Umsatzsteuer,
fortlaufende Rechnungsnummern, Stornorechnungen statt Löschen, E-Rechnung (XRechnung) senden und empfangen.

## Was das Programm kann

- **Rechnungen und Angebote** als PDF, Versand per Outlook (PC) oder Mail-App (iPad), Teilzahlungen,
  Zahlungserinnerung und Mahnung, Stornorechnung, Angebot → Rechnung mit einem Klick
- **GiroCode** (QR-Code zum Bezahlen mit der Banking-App) auf Rechnungen und Mahnungen
- **Versand:** A4-Versandetikett mit Versandbeleg zum Abheften, Adresse Feld für Feld für die DHL-Onlinefrankierung
  kopieren, Kunden als CSV fürs DHL-Adressbuch
- **Kalkulation** aus Material (Gramm), Druckzeit, Maschinensatz und Aufschlag;
  Druckzeit und Gewicht direkt aus einer **.3mf-Datei von Bambu Studio** übernehmen
- **Material-Lager** mit Mindestbestand, Material aus dem **AMS** übernehmen, Fehldrucke und Inventur
- **Drucker live** (Bambu Lab P1S/A1 im LAN-Modus): Fortschritt, Restzeit, Temperaturen, AMS-Fächer
- **Ausgaben und Belege** inklusive Empfang von XRechnungen, Umsatzübersicht fürs Finanzamt
- **Mehrere Benutzer** mit Rollen (Inhaber, Mitarbeiter, Nur ansehen) und Änderungsprotokoll
- **Statusanzeige** auf einem 7"-Display am Pi oder auf dem iPad
- **Updates aus dem Programm heraus:** ZIP hochladen, der Pi installiert selbst (mit Datenbank-Sicherung und automatischem
  Rückweg bei Fehlern), die PCs holen sich das neue Programm beim nächsten Start
- Passt sich der **Windows-Skalierung** an (z. B. Surface mit 150 %/200 %)
- **Sicherung** jede Nacht nach OneDrive, Wiederherstellung nach Totalausfall mit einem Befehl
- **Verfahrensdokumentation** als PDF aus den eigenen Angaben

## Zwei Betriebsarten

| | Mit Raspberry Pi | Ohne Pi (alles auf einem PC) |
|---|---|---|
| Für wen | mehrere PCs, iPad, Mitarbeiter, Statusanzeige am Pi | ein Arbeitsplatz, zum Ausprobieren |
| Daten | auf dem Pi im Heimnetz, immer erreichbar | auf dem Windows-PC, erreichbar solange er an ist |
| Sicherung | nachts per rclone nach OneDrive | täglich als Kopie in den OneDrive-Ordner des PCs |
| Updates | „Update einspielen“ im Programm | Setup.bat aus dem neuen Paket |

Die Auswahl trifft das Setup (`Windows-Setup\Setup.bat`) mit der Frage „Wo sollen die Daten liegen?“. Ohne Pi genügt
Schritt 4 der Kurzanleitung unten; Einzelheiten in Kapitel 30 der Anleitung.

## Was du brauchst

- Raspberry Pi 4 (oder neuer) mit Raspberry Pi OS (64 Bit), am besten mit SSD statt SD-Karte – oder ohne Pi nur einen Windows-PC
- Windows-PC (Windows 10/11) – Python wird bei der Installation per winget eingerichtet, sonst von python.org
- optional: iPad/Handy, OneDrive-Konto, Outlook (klassisch), Bambu-Lab-Drucker im LAN-Modus

## Installation in Kurzform

Die ausführliche Schritt-für-Schritt-Anleitung steht in **Anleitung.pdf**.

1. Raspberry Pi OS mit dem Raspberry Pi Imager installieren (Hostname `druckpi`, SSH einschalten).
2. Am PC in PowerShell den Ordner auf den Pi kopieren und installieren:
   ```
   scp -r Raspberry-Pi pi@druckpi.local:~/
   ssh pi@druckpi.local
   sudo bash ~/Raspberry-Pi/installieren.sh
   ```
   (`pi` durch deinen Benutzernamen auf dem Pi ersetzen.)
3. Optional die Sicherung einrichten: `sudo bash ~/Raspberry-Pi/onedrive-einrichten.sh`
4. Am PC `Windows-Setup\Setup.bat` doppelklicken.
5. Im Programm unter **Einstellungen** Firmenname, Inhaber/in, Anschrift, Steuernummer und Bankverbindung
   eintragen – diese Angaben erscheinen auf allen Rechnungen.

Spätere Updates: im Programm unter Einstellungen → **Update einspielen** die ZIP-Datei hochladen (der Pi installiert selbst,
die PCs fragen beim nächsten Start nach). Notlösung: neue Version entpacken und **Update.bat** doppelklicken.

## Wichtige Hinweise – bitte lesen

- **Keine Steuerberatung.** Das Programm hilft beim Erstellen von Rechnungen und beim Aufbewahren von
  Belegen. Es ist **nicht** von einem Steuerberater, Wirtschaftsprüfer oder dem Finanzamt geprüft oder
  zertifiziert („GoBD-Testat“ o. Ä.). Ob es für deinen Betrieb ausreicht, klärst du bitte selbst bzw. mit
  deiner Steuerberatung.
- **E-Rechnungen** vor dem ersten echten Einsatz mit einem Prüfprogramm (z. B. dem KoSIT-Validator) testen.
- **Sicherungen** regelmäßig prüfen und die Wiederherstellung einmal ausprobieren.
- **Ohne Gewähr.** Die Software wird kostenlos und ohne jede Gewährleistung bereitgestellt (siehe `LICENSE`).
  Für Datenverlust, falsche Rechnungen oder steuerliche Folgen wird keine Haftung übernommen, soweit das
  gesetzlich zulässig ist.
- Das Projekt ist **unabhängig** und steht in keiner Verbindung zu Bambu Lab, Microsoft oder Raspberry Pi Ltd.

## Lizenz

MIT-Lizenz – siehe [`LICENSE`](LICENSE). Verwendete Software anderer Hersteller und deren Lizenzen:
[`DRITTANBIETER.md`](DRITTANBIETER.md).

Der Programmcode wurde mit Unterstützung von KI (Claude von Anthropic) erstellt.

## Ordner im Paket

(`Windows-Setup/setup/server/` ist eine Kopie von `Raspberry-Pi/druckserver/` für den Betrieb ohne Pi.)


| Ordner/Datei | Inhalt |
|---|---|
| `Raspberry-Pi/` | Server, Web-App, Statusanzeige und alle Skripte für den Pi |
| `Windows-Setup/` | PC-Programm und Installationsprogramm (`Setup.bat`) |
| `Update.bat` | Aktualisiert Pi und PC in einem Rutsch |
| `Anleitung.pdf` | Ausführliche Anleitung |
