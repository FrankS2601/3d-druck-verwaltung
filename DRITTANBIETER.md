# Verwendete Software von Drittanbietern

Die 3D-Druck-Verwaltung enthält – mit einer Ausnahme (pdf.js, siehe unten) – **keinen** fremden Programmcode.
Die folgenden Programme und Bibliotheken werden bei der Installation aus den offiziellen Quellen geladen und
verwendet. Für sie gelten jeweils ihre eigenen Lizenzen.

| Software | Wofür | Lizenz | Woher |
|---|---|---|---|
| Python | Programmiersprache für Server und PC-Programm | Python Software Foundation License | python.org bzw. Raspberry Pi OS |
| ReportLab (Open-Source-Version) | PDF-Rechnungen, -Belege und -Berichte | BSD-Lizenz | PyPI (PC), Paket `python3-reportlab` (Pi) |
| Pillow | Bilder verkleinern, Etiketten, Logos | MIT-CMU (HPND) | PyPI bzw. Raspberry Pi OS (kommt mit ReportLab) |
| openpyxl | Import alter Excel-Daten am PC | MIT-Lizenz | PyPI |
| pypdfium2 | PDF-Paketscheine einlesen am PC ohne Raspberry Pi | Apache-2.0 / BSD-3-Clause | PyPI |
| SQLite | Datenbank | Public Domain | in Python enthalten |
| Tcl/Tk (tkinter) | Fenster des PC-Programms | BSD-artige Tcl/Tk-Lizenz | in Python für Windows enthalten |
| rclone | Sicherung nach OneDrive (Raspberry Pi) | MIT-Lizenz | rclone.org |
| rpi-clone | nur beim SSD-Umzug (ssd-umzug.sh) geladen | BSD-3-Clause | github.com/geerlingguy/rpi-clone |
| poppler-utils (pdftoppm) | PDF-Paketscheine einlesen (Raspberry Pi) | GPL-2.0 | Raspberry Pi OS |
| OpenSSL | Zertifikat für die verschlüsselte Verbindung | Apache-Lizenz 2.0 | Raspberry Pi OS |
| Liberation Fonts / DejaVu | Schrift in den PDFs auf dem Pi | SIL Open Font License 1.1 / freie Lizenz | Raspberry Pi OS |

## Mitgelieferter Fremdcode

| Software | Wo | Lizenz |
|---|---|---|
| **pdf.js** (Mozilla) | `Raspberry-Pi/druckserver/web/pdfjs/` – PDF-Vorschau in der Web-App | Apache-Lizenz 2.0, Lizenztext liegt daneben (`LICENSE.txt`) |

Am Windows-PC wird für die PDFs die Schrift **Arial** aus Windows verwendet (nur eingebettet in die
erzeugten PDFs, nicht mitgeliefert).

## Drucker-Schnittstellen

Die Drucker werden ausschließlich **lesend** über ihre dokumentierten bzw. im Gerät vorgesehenen
Netzwerk-Schnittstellen abgefragt (Bambu Lab: LAN-MQTT; Moonraker: HTTP-API; PrusaLink: HTTP-API v1;
OctoPrint: REST-API; Elegoo: SDCP über WebSocket). Es wird **kein** Code dieser Projekte verwendet oder
mitgeliefert – Klipper, Moonraker und OctoPrint stehen unter eigenen Lizenzen (GPL-3.0 bzw. AGPL-3.0), die
für die Nutzung ihrer Schnittstelle über das Netzwerk keine Pflichten für dieses Projekt auslösen.

## Marken

„Bambu Lab“, „P1S“, „A1“, „X1“ und „AMS“ sind Marken der jeweiligen Inhaber. „Prusa“, „Original Prusa“ und
„PrusaLink“ sind Marken der Prusa Research a.s. „Elegoo“ und „Centauri Carbon“ sind Marken der Elegoo Inc.
„OctoPrint“, „Klipper“, „Moonraker“, „Voron“, „Sovol“, „Qidi“, „Creality“ und „Anycubic“ gehören ihren jeweiligen
Inhabern. Die 3D-Druck-Verwaltung ist ein **unabhängiges Projekt** und steht mit keinem dieser Hersteller oder
Projekte in Verbindung.

„Microsoft“, „Windows“, „OneDrive“ und „Outlook“ sind Marken der Microsoft Corporation; „Raspberry Pi“ ist eine
Marke der Raspberry Pi Ltd; „FRITZ!Box“ ist eine Marke der AVM GmbH; „iPad“ und „iPhone“ sind Marken der Apple Inc.;
„DHL“, „Deutsche Post“, „Hermes“ und „DPD“ gehören ihren jeweiligen Inhabern.
