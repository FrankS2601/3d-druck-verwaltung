# 3D-Druck-Verwaltung

**Kostenlose Verwaltungssoftware für das deutsche 3D-Druck-Kleingewerbe** – Rechnungen, Angebote, Kunden,
Material, Ausgaben, Versand und eine Live-Anzeige deiner 3D-Drucker. Läuft komplett bei dir zuhause:
auf einem **Raspberry Pi** als kleinem Server oder **nur auf einem Windows-PC**. Keine Cloud, kein Abo, keine Werbung.

> **Neu in 3.54:** **Quittung bei Barzahlung** – A4-PDF (oben für den Kunden, unten Durchschrift), Betrag in Worten,
> automatisch archiviert, auf Wunsch als PDF an die Zahlungsbestätigung angehängt.
>
> **Neu in 3.53:** Drucker **anderer Hersteller** – neben Bambu Lab auch **Klipper/Moonraker**, **Prusa (PrusaLink)**,
> **OctoPrint** und **Elegoo (SDCP)**. Die Kalkulation liest jetzt auch normale **.gcode**-Dateien aus PrusaSlicer,
> SuperSlicer und Cura. Details: [`DRUCKER.md`](DRUCKER.md).

---

## Inhalt

1. [Was das Programm kann](#was-das-programm-kann)
2. [Welche Drucker unterstützt werden](#welche-drucker-unterstützt-werden)
3. [Zwei Varianten: mit Raspberry Pi oder nur PC](#zwei-varianten-mit-raspberry-pi-oder-nur-pc)
4. [Was du brauchst](#was-du-brauchst)
5. [Installation mit Raspberry Pi](#installation-mit-raspberry-pi)
6. [Installation nur auf dem PC](#installation-nur-auf-dem-pc)
7. [Erste Schritte nach der Installation](#erste-schritte-nach-der-installation)
8. [Drucker einrichten](#drucker-einrichten)
9. [Web-App auf iPad und Handy](#web-app-auf-ipad-und-handy)
10. [Anfragen und Galerie für die eigene Website](#anfragen-und-galerie-für-die-eigene-website)
11. [Sicherung und Wiederherstellung](#sicherung-und-wiederherstellung)
12. [Updates](#updates)
13. [Datenschutz und Sicherheit](#datenschutz-und-sicherheit)
14. [Aufbau des Projekts](#aufbau-des-projekts)
15. [Häufige Fragen und Probleme](#häufige-fragen-und-probleme)
16. [Wichtige Hinweise](#wichtige-hinweise--bitte-lesen)
17. [Mitmachen](#mitmachen)
18. [Lizenz](#lizenz)

---

## Was das Programm kann

**Belege und Geld**
- **Rechnungen und Angebote** als PDF mit fortlaufenden Nummern, Teilzahlungen, Angebot → Rechnung mit einem Klick
- **Stornorechnungen** statt Löschen, Änderungsprotokoll, festgeschriebene Rechnungen (GoBD-orientiert)
- **Kleinunternehmerregelung** (§ 19 UStG) oder normale Umsatzsteuer, Warnung vor der Umsatzgrenze
- **E-Rechnung (XRechnung)** erstellen und empfangen, **GiroCode** (QR-Code für die Banking-App) auf der Rechnung
- **Quittung bei Barzahlung** (A4: Kunde + Durchschrift, Betrag in Worten), **Zahlungserinnerung und Mahnungen**, Kontoauszug (CSV) einlesen und Zahlungen zuordnen
- **Ausgaben und Belege** mit Foto/PDF, Fahrtenbuch, **Umsatzübersicht** und Anlage-EÜR-Hilfe, DATEV-Export für die Steuerberatung
- **Verfahrensdokumentation** als PDF aus deinen eigenen Angaben

**Aufträge und Kunden**
- Kundenkartei mit Ansprechpartnern, Lieferadressen, Datenschutz-Funktionen (Auskunft, Anonymisieren)
- **Auftragstafel** (Angefragt → Angebot → Druck → Versand), Druck-Warteschlange je Drucker
- **Fotos und Druckdateien** am Auftrag, Foto mit der Handykamera direkt aufnehmen
- **Briefe** mit Vorlagen, **Absage-Mail** mit passendem Grund beim Ablehnen einer Anfrage
- **Versand**: A4-Etikett, Versandbeleg mit Foto, Versandbestätigung, Daten für DHL/Hermes/DPD-Onlinefrankierung

**Kalkulation und Material**
- Preis aus Gramm, Druckzeit, Maschinensatz, Strom, Aufschlag und Mindestpreis
- Werte direkt aus der **Slicer-Datei** übernehmen: `.gcode.3mf` (Bambu Studio, OrcaSlicer) und `.gcode`
  (PrusaSlicer, SuperSlicer, Cura)
- **Material-Lager** mit Mindestbestand, Inventur, Fehldrucke; bei Bambu Lab Material direkt aus dem **AMS** übernehmen
- Wartungs-Erinnerungen nach Druckstunden

**Drucker live** – siehe [Welche Drucker unterstützt werden](#welche-drucker-unterstützt-werden)
- Fortschritt, Restzeit („fertig um 14:35“), Temperaturen, Vorschaubild, Kamera-Livebild, Fehlermeldungen
- **Statusanzeige** im Vollbild – z. B. auf einem 7"-Display am Raspberry Pi oder im Browser
- Benachrichtigung aufs Handy (über die kostenlose App **ntfy**), wenn ein Druck fertig ist oder hängt

**Organisation**
- **Mehrere Benutzer** mit Rollen (Inhaber, Mitarbeiter, Nur ansehen) und feinen Einzelrechten
- **Windows-Programm** am PC und **Web-App** für iPad/Handy (als App auf den Home-Bildschirm)
- Tägliche **Sicherung nach OneDrive**, Prüfung der Sicherung, Wiederherstellung mit wenigen Klicks

---

## Welche Drucker unterstützt werden

Bis zu **4 Drucker** gleichzeitig, auch gemischt. Das Programm **liest nur mit** – es startet, pausiert oder stoppt
keinen Druck. Hersteller-App, Slicer und Cloud funktionieren weiter wie gewohnt.

| Anschluss | Typische Drucker | Status & Restzeit | Vorschaubild | Kamera | Licht | AMS |
|---|---|:-:|:-:|:-:|:-:|:-:|
| **Bambu Lab** (LAN, MQTT) | P1S, P1P, A1, A1 mini, X1C | ✓ | ✓ | ✓ | ✓ | ✓ |
| **Klipper / Moonraker** | Voron, Sovol SV06/SV08, Qidi Q1/X-Plus, Elegoo Neptune 4, Creality mit Moonraker | ✓ | ✓ | ✓ | – | – |
| **Prusa – PrusaLink** | MK4/MK4S, MK3.9, XL, MINI/MINI+, CORE One | ✓ | ✓ | – | – | – |
| **OctoPrint** | jeder Drucker an einem OctoPrint-Rechner (z. B. Ender 3 mit OctoPi) | ✓ | mit Plugin | ✓ | – | – |
| **Elegoo SDCP** | Centauri Carbon, Saturn/Mars (Harz) | ✓ | – | ✓ | ✓ | – |

Was wo einzutragen ist, wie man die Verbindung prüft und wie man **weitere Hersteller** einbaut:
**[`DRUCKER.md`](DRUCKER.md)**.

---

## Zwei Varianten: mit Raspberry Pi oder nur PC

| | **Mit Raspberry Pi** (`3D-Druck-Verwaltung`) | **Nur PC** (`3D-Druck-Verwaltung-PC`) |
|---|---|---|
| Wo liegen die Daten? | auf dem Pi im Heimnetz | auf dem Windows-PC |
| Mehrere PCs | ✓ | – |
| iPad / Handy | ✓ jederzeit | ✓ solange der PC läuft (wenn bei der Installation erlaubt) |
| Statusanzeige mit Display | ✓ 7"-Display am Pi | im Browser |
| Drucker-Überwachung | rund um die Uhr | solange der PC läuft |
| Sicherung | jede Nacht nach OneDrive (rclone) | täglich in den OneDrive-Ordner des PCs |
| Zusätzliche Hardware | Raspberry Pi 4/5 (ca. 60–100 €) | keine |

Ein späterer Umzug vom PC auf einen Pi (oder umgekehrt) geht über eine Sicherung.

---

## Was du brauchst

**Variante mit Raspberry Pi**
- Raspberry Pi 4 oder 5 (2 GB RAM reichen) mit **Raspberry Pi OS 64 Bit** (Bookworm oder neuer), besser mit SSD als mit SD-Karte
- optional: offizielles 7"-Touchdisplay für die Statusanzeige
- Windows-PC mit Windows 10/11

**Variante nur PC**
- Windows-PC mit Windows 10/11

**Beide Varianten**
- Internet nur für die Installation (Python und zwei Python-Module werden geladen) und für die Sicherung nach OneDrive
- optional: OneDrive-Konto, klassisches Outlook (für den Mailversand mit einem Klick), iPad/Handy, 3D-Drucker im Heimnetz

---

## Installation mit Raspberry Pi

Die ausführliche Schritt-für-Schritt-Anleitung mit Bildern steht in **`Anleitung.pdf`** (Kapitel 2–5).

1. **Raspberry Pi OS installieren** – mit dem *Raspberry Pi Imager*: Hostname `druckpi`, SSH einschalten,
   Benutzername und Passwort festlegen (im Folgenden `pi`).
2. **Paket entpacken** (Rechtsklick → *Alle extrahieren …*) und in **PowerShell** im entpackten Ordner:
   ```powershell
   scp -r Raspberry-Pi pi@druckpi.local:~/
   ssh pi@druckpi.local
   sudo bash ~/Raspberry-Pi/installieren.sh
   ```
   Das Skript installiert alles Nötige, legt den Dienst an und fragt nach deinem **Inhaber-Konto**.
3. **Optional: Sicherung nach OneDrive** einrichten:
   ```bash
   sudo bash ~/Raspberry-Pi/onedrive-einrichten.sh
   ```
4. **Optional: Statusanzeige** auf dem Display am Pi: `sudo bash ~/Raspberry-Pi/anzeige-einrichten.sh`
5. **Optional, empfohlen: Verschlüsselung (HTTPS)** im Heimnetz: `sudo bash ~/Raspberry-Pi/zertifikat-erstellen.sh`
6. **Am PC:** `Windows-Setup\Setup.bat` doppelklicken → „[1] Auf einem Raspberry Pi“ wählen. Programm starten,
   Adresse `druckpi.local` eingeben und anmelden.

---

## Installation nur auf dem PC

1. Paket `3D-Druck-Verwaltung-PC` herunterladen und **entpacken**.
2. **`Setup.bat`** doppelklicken. Python wird bei Bedarf automatisch installiert (über winget bzw. python.org).
3. Frage „Sollen iPad oder Handy im Heimnetz darauf zugreifen können?“ beantworten:
   - **n** (Standard): alles nur auf diesem PC, von außen nicht erreichbar.
   - **j**: Web-App unter `http://<IP-des-PCs>:8080`. Windows fragt einmal, ob Python ins Netz darf → *Private Netzwerke* erlauben.
4. Dein **Inhaber-Konto** anlegen (Benutzername, Anzeigename, Passwort mit mindestens 8 Zeichen).
5. Programm über die Verknüpfung auf dem Desktop starten und anmelden.

Die Daten liegen unter `%LOCALAPPDATA%\3D-Druck-Verwaltung\Daten` – bewusst **nicht** im Dokumente-Ordner, weil der
oft von OneDrive synchronisiert wird und eine laufende Datenbank dabei beschädigt werden kann.
Der Datenteil startet beim Anmelden an Windows unsichtbar mit (Autostart-Verknüpfung „3D-Druck-Verwaltung Server“).

Mit dem großen Paket (mit Pi) geht das übrigens auch: `Windows-Setup\Setup.bat` → „[2] Alles auf diesem PC“.

---

## Erste Schritte nach der Installation

1. **Einstellungen → Firmendaten**: Firmenname, Inhaber/in, Anschrift, E-Mail, Telefon, Steuernummer,
   Bankverbindung (IBAN), Kleinunternehmer ja/nein. Diese Angaben stehen auf jeder Rechnung.
2. **Einstellungen → Rechnung**: Nummernkreis, Zahlungsziel, Texte, Logo (drei mitgelieferte 3D-Druck-Logos oder ein eigenes).
3. **Material** anlegen (Typ, Farbe, Preis je kg) – oder bei Bambu Lab direkt aus dem AMS übernehmen.
4. **Kalkulation** prüfen: Maschinensatz je Stunde, Strompreis, Aufschlag, Mindestpreis.
5. **Drucker** eintragen (nächster Abschnitt).
6. Erste **Testrechnung** schreiben. Wenn alles passt: Einstellungen → **„Testphase beenden – neu beginnen“**
   löscht die Testdaten und startet die Nummern bei 1 (Firmendaten und Material bleiben).

---

## Drucker einrichten

**Einstellungen → Drucker für die Statusanzeige** (Web-App) bzw. **Einstellungen → „Drucker für die Statusanzeige …“** (PC).

1. Name vergeben (z. B. „P1S“, „MK4“, „Voron“).
2. **Hersteller / Anschluss** wählen.
3. Nur die Felder ausfüllen, die dann angezeigt werden – Kurzfassung:

| Anschluss | IP-Adresse | Seriennummer | Benutzer | Code / Schlüssel |
|---|---|---|---|---|
| Bambu Lab | ✓ | ✓ (Geräteinfo) | – | LAN-Zugangscode |
| Klipper / Moonraker | ✓ (Port 7125 automatisch) | – | – | API-Schlüssel, meist leer |
| Prusa (PrusaLink) | ✓ | – | `maker` | PrusaLink-Passwort |
| OctoPrint | ✓ oder `octopi.local` | – | – | API-Schlüssel |
| Elegoo (SDCP) | ✓ | (wird gesucht) | – | – |

4. **Speichern** – nach wenigen Sekunden steht „verbunden“ neben dem Drucker.

Zugangscodes und API-Schlüssel liegen nur in der Datei `drucker.json` im Datenordner (Rechte 600), **nicht** in der
Datenbank und damit auch nicht in der Sicherung. Ausführlich mit Fehlersuche: [`DRUCKER.md`](DRUCKER.md).

**Tipp:** Gib den Druckern im Router (z. B. FRITZ!Box → Heimnetz → Netzwerk → Gerät → „Immer dieselbe IPv4-Adresse“)
eine feste IP-Adresse.

---

## Web-App auf iPad und Handy

- Im Browser `http://druckpi.local:8080` (Pi) bzw. `http://<IP-des-PCs>:8080` (nur PC) öffnen und anmelden.
- **iPad/iPhone:** Safari → Teilen → „Zum Home-Bildschirm“. **Android:** Chrome → ⋮ → „App installieren“.
- Mit HTTPS (Zertifikat) ist die Verbindung verschlüsselt; die Anleitung erklärt, wie das Zertifikat aufs iPad kommt.

---

## Anfragen und Galerie für die eigene Website

Im Ordner **`Website-Baukasten`** liegen die Dateien, mit denen deine eigene Website (normaler Webspace mit PHP, z. B.
bei All-Inkl, IONOS, Strato) **Anfragen** entgegennimmt und eine **Galerie** mit freigegebenen Auftragsfotos zeigt:

- `anfrage.php` – nimmt das Formular entgegen (Datei bis 25 MB, Spam-Schutz ohne Cookies und ohne fremde Dienste)
- `anfrage-abholen.php` – hier holt das Programm alle 5 Minuten neue Anfragen ab und löscht sie danach vom Webspace
- `galerie.php` + Ordner `galerie/` – das Programm lädt freigegebene Fotos hoch (verkleinert, ohne GPS-/Kameradaten)
- `beispiel.html` – fertiges Formular und Galerie-Block zum Übernehmen in die eigene Seite

Einrichten: Dateien hochladen → im Programm **Einstellungen → Anfragen von der Website** die Adresse der Abholstelle
eintragen → **„Zugangsdatei herunterladen“** → `konfig.php` in den Ordner `anfragen/` auf dem Webspace laden →
„Jetzt abrufen“. Details: `Website-Baukasten/LIES-MICH.md`.

> Impressum, Datenschutzerklärung und Widerrufsbelehrung deiner Website musst du selbst erstellen – sie hängen von
> deinem Betrieb ab. Die Baukasten-Dateien speichern Anfragen nur so lange, bis das Programm sie abholt.

---

## Sicherung und Wiederherstellung

**Mit Raspberry Pi:** Jede Nacht um 02:30 sichert der Pi Datenbank, Rechnungs-PDFs und Belege über **rclone** in dein
OneDrive (Ordner `3D-Druck-Verwaltung`). Einmal pro Woche holt er die neueste Sicherung zurück und prüft sie.
Wiederherstellen: Web-App → Einstellungen → **„Sicherung einspielen …“** oder nach einem Totalausfall auf einem
neuen Pi `sudo bash ~/Raspberry-Pi/wiederherstellen.sh`.

**Nur PC:** Täglich kurz nach dem Start legt der PC eine geprüfte Kopie in den **OneDrive-Ordner** des PCs
(Unterordner `3D-Druck-Verwaltung`), OneDrive lädt sie hoch. Lokal bleiben die letzten 30 Tage unter `Daten\Sicherungen`.
Wiederherstellen: Windows-Programm → Einstellungen → **„Sicherung zurückholen …“**.

Zusätzlich jederzeit: Web-App → Einstellungen → **„Sicherung herunterladen“** (ZIP).

**Bitte die Wiederherstellung einmal ausprobieren**, bevor du dich auf die Sicherung verlässt.

---

## Updates

- **Mit Raspberry Pi:** neues Paket entpacken → **`Update.bat`** doppelklicken (aktualisiert Pi und PC), oder in der
  Web-App Einstellungen → „Update einspielen …“ mit der ZIP-Datei. Der Pi sichert vorher die Datenbank und geht bei
  einem Fehler automatisch auf die alte Version zurück. Die PCs bieten das neue Programm beim nächsten Start an.
- **Nur PC:** neues Paket entpacken → **`Setup.bat`** erneut starten. Daten und Einstellungen bleiben erhalten.

---

## Datenschutz und Sicherheit

- Alle Daten bleiben **bei dir** (Pi oder PC). Das Programm schickt nichts an den Entwickler oder an Dritte.
- Verbindungen nach außen nur, wenn du sie einrichtest: OneDrive-Sicherung, ntfy-Benachrichtigungen, Abholung von
  Website-Anfragen, Galerie-Upload, bei Bambu Lab einmal im Monat die Klartexte der Fehlercodes von bambulab.com.
- Passwörter werden mit PBKDF2 (salted) gespeichert; Anmeldungen laufen über signierte Tokens mit Ablaufzeit;
  wiederholte Fehlversuche werden gebremst.
- Drucker-Zugangscodes liegen nur in `drucker.json` (nicht in Datenbank und Sicherung).
- Der Server ist für das **Heimnetz** gedacht. **Nicht** per Portfreigabe ins Internet stellen – für unterwegs ein
  VPN nutzen (z. B. FRITZ!Box-VPN, WireGuard, Tailscale).
- Laptop ohne Pi: Geräteverschlüsselung bzw. BitLocker einschalten.

---

## Aufbau des Projekts

```
3D-Druck-Verwaltung/
├─ Raspberry-Pi/
│  ├─ druckserver/            Server (Python, nur Standardbibliothek + ReportLab/Pillow)
│  │  ├─ server.py            HTTP-Server, API, Anmeldung, Sicherung, Website-Abruf
│  │  ├─ kern.py              Datenbank (SQLite), Geschäftslogik, PDF-Berichte
│  │  ├─ belege_pdf.py        Rechnungen, Angebote, Mahnungen, Briefe, Etiketten als PDF
│  │  ├─ erechnung.py         XRechnung (UBL) erzeugen und lesen
│  │  ├─ doku.py              Verfahrensdokumentation
│  │  ├─ drucker.py           Druckerpark + Bambu-Lab-Treiber (MQTT, Kamera, FTPS)
│  │  ├─ drucker_andere.py    Treiber Moonraker, PrusaLink, OctoPrint, Elegoo SDCP
│  │  ├─ anzeige.html         Statusanzeige (Vollbild)
│  │  └─ web/                 Web-App (eine Datei index.html, PWA)
│  ├─ installieren.sh         Installation auf dem Pi (Dienst, Pakete, Konto)
│  ├─ onedrive-einrichten.sh  rclone + nächtliche Sicherung
│  ├─ wiederherstellen.sh     Sicherung einspielen (Totalausfall)
│  └─ …                       Anzeige, Zertifikat, SSD-Umzug, Selbst-Update
├─ Windows-Setup/
│  ├─ Setup.bat               Installation am PC
│  └─ setup/
│     ├─ programm/            Windows-Programm (tkinter): druckverwaltung.pyw, fernzugriff.py, kern.py
│     ├─ server/              Datenteil für „alles auf diesem PC“
│     └─ installieren.ps1     Installer (venv, Verknüpfungen, Autostart)
├─ Website-Baukasten/         PHP-Dateien für Anfrageformular und Galerie
├─ Update.bat / Update.ps1    Pi und PC in einem Rutsch aktualisieren
├─ Anleitung.pdf              ausführliche Anleitung (67 Kapitel)
├─ Mitarbeiter-Anleitung.pdf  Kurzanleitung für Mitarbeiter
├─ DRUCKER.md                 Drucker einrichten + eigene Treiber schreiben
└─ DRITTANBIETER.md           verwendete Software und Lizenzen
```

**Technik in Kürze:** Python 3.11+, SQLite (WAL), eigener HTTP-Server (`http.server`, Threading), keine Web-Frameworks.
Die Web-App ist eine einzige HTML-Datei ohne Build-Schritt. Das Windows-Programm nutzt tkinter und spricht über
dieselbe JSON-API mit dem Server. PDFs mit ReportLab. Alle Drucker-Treiber nur mit der Standardbibliothek
(eigener kleiner MQTT- und WebSocket-Client).

**Lokal ausprobieren (Linux/macOS, ohne Pi):**
```bash
cd Raspberry-Pi/druckserver
pip install reportlab pillow
DRUCKVERWALTUNG_DATEN=/tmp/dv python3 server.py --konto      # Inhaber-Konto anlegen
DRUCKVERWALTUNG_DATEN=/tmp/dv python3 server.py --port 8080  # dann http://localhost:8080
```

---

## Häufige Fragen und Probleme

**Das PC-Programm findet den Pi nicht.** `druckpi.local` funktioniert nicht in jedem Netz – dann die IP-Adresse des Pi
eingeben (steht in der Statusanzeige unter „System“ oder in der FRITZ!Box).

**Ein Drucker bleibt „nicht erreichbar“.** IP prüfen, Drucker an? Im selben Netz (nicht Gäste-WLAN)? Bei Bambu Lab
muss der **LAN-Modus/LAN-Zugriff** erlaubt sein. Weitere Tipps je Hersteller in [`DRUCKER.md`](DRUCKER.md).

**„Anmeldung abgelehnt“ beim Drucker.** Zugangscode, Passwort oder API-Schlüssel falsch – neu eintragen und speichern.

**Outlook nimmt den falschen Absender.** Das Konto muss im klassischen Outlook eingerichtet sein; Outlook einmal ganz
schließen (auch im Task-Manager) und neu starten.

**Kann ich das neue Outlook oder Thunderbird nutzen?** Der Ein-Klick-Versand braucht das klassische Outlook. Sonst
speichert das Programm das PDF und du hängst es selbst an.

**Läuft das auch auf macOS oder Linux?** Server und Web-App ja (Python). Das Windows-Programm ist auf Windows
ausgelegt; die Web-App kann auf jedem Gerät alles Wichtige.

**Ist das GoBD-konform / vom Finanzamt anerkannt?** Das Programm orientiert sich an den GoBD (unveränderbare
Rechnungen, Storno statt Löschen, Protokoll, Verfahrensdokumentation), ist aber **nicht zertifiziert**. Siehe Hinweise.

---

## Wichtige Hinweise – bitte lesen

- **Keine Steuer- oder Rechtsberatung.** Das Programm hilft beim Erstellen von Rechnungen und beim Aufbewahren von
  Belegen. Es ist **nicht** von Steuerberatung, Wirtschaftsprüfung oder Finanzamt geprüft oder zertifiziert. Ob es für
  deinen Betrieb ausreicht, klärst du bitte selbst bzw. mit deiner Steuerberatung.
- **E-Rechnungen** vor dem ersten echten Einsatz mit einem Prüfprogramm (z. B. dem KoSIT-Validator) testen.
- **Sicherungen** regelmäßig prüfen und die Wiederherstellung einmal ausprobieren.
- **Drucker:** Das Programm liest nur mit. Für Schäden an Druckern oder Drucken wird keine Haftung übernommen.
- **Ohne Gewähr.** Die Software wird kostenlos und ohne jede Gewährleistung bereitgestellt (siehe `LICENSE`). Für
  Datenverlust, falsche Rechnungen oder steuerliche Folgen wird keine Haftung übernommen, soweit gesetzlich zulässig.
- **Kein Support-Versprechen.** Fehlermeldungen und Vorschläge gern als *Issue* – Antworten kommen, wenn Zeit ist.
- Unabhängiges Projekt, keine Verbindung zu Bambu Lab, Prusa Research, Elegoo, Klipper/Moonraker, OctoPrint,
  Microsoft oder Raspberry Pi Ltd. Alle Marken gehören ihren Inhabern.

---

## Mitmachen

Fehler gefunden, Drucker getestet, neuen Treiber geschrieben? Gern als Issue oder Pull Request.

- **Drucker testen:** Besonders willkommen sind Rückmeldungen zu Moonraker-, PrusaLink-, OctoPrint- und
  Elegoo-Druckern (Modell, Firmware, was angezeigt wird und was nicht).
- **Neuer Hersteller:** Anleitung in [`DRUCKER.md`](DRUCKER.md#eigenen-treiber-schreiben).
- **Stil:** Deutsch im Code und in der Oberfläche, nur Python-Standardbibliothek wo möglich, keine Build-Werkzeuge.
- **Niemals echte Kundendaten, Zugangscodes oder `drucker.json`** in Issues, Screenshots oder Commits (siehe `.gitignore`).

---

## Lizenz

**MIT-Lizenz** – siehe [`LICENSE`](LICENSE). Du darfst die Software kostenlos nutzen, verändern und weitergeben.
Verwendete Software anderer Hersteller und deren Lizenzen: [`DRITTANBIETER.md`](DRITTANBIETER.md).

Der Programmcode wurde mit Unterstützung von KI (Claude von Anthropic) erstellt.
