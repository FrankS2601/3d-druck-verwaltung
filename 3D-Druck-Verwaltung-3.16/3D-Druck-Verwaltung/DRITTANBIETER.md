# Verwendete Software von Drittanbietern

Die 3D-Druck-Verwaltung enthält selbst nur **einen** fremden Programmteil: pdf.js (siehe unten, mit Lizenztext). Die übrigen
Programme und Bibliotheken werden bei der Installation aus den offiziellen Quellen geladen und verwendet.
Für sie gelten jeweils ihre eigenen Lizenzen.

| Software | Wofür | Lizenz | Woher |
|---|---|---|---|
| Python | Programmiersprache für Server und PC-Programm | Python Software Foundation License | python.org bzw. Raspberry Pi OS |
| ReportLab (Open-Source-Version) | Erzeugt die PDF-Rechnungen und -Belege | BSD-Lizenz | PyPI (PC), Paket `python3-reportlab` (Pi) |
| openpyxl | Import alter Excel-Daten am PC | MIT-Lizenz | PyPI |
| pdf.js (Mozilla) | Zeigt PDFs in der Web-App auf iPad/Handy an (Ordner `web/pdfjs`, Lizenztext liegt bei) | Apache-Lizenz 2.0 | mozilla.github.io/pdf.js |
| pypdfium2 (mit PDFium) | Liest Paketschein-PDFs am Windows-PC ohne Raspberry Pi | Apache-Lizenz 2.0 bzw. BSD-3-Clause | PyPI |
| Poppler (pdftoppm) | Liest Paketschein-PDFs auf dem Raspberry Pi | GPL | Paket `poppler-utils` (Raspberry Pi OS) |
| SQLite | Datenbank | Public Domain | in Python enthalten / Paket `sqlite3` |
| Tcl/Tk (tkinter) | Fenster des PC-Programms | BSD-artige Tcl/Tk-Lizenz | in Python für Windows enthalten |
| rclone | Sicherung nach OneDrive | MIT-Lizenz | rclone.org |
| OpenSSL | Zertifikat für die verschlüsselte Verbindung | Apache-Lizenz 2.0 | Raspberry Pi OS |
| Liberation Fonts / DejaVu | Schrift in den PDFs auf dem Pi | SIL Open Font License 1.1 / freie Lizenz | Raspberry Pi OS |

Am Windows-PC wird für die PDFs die Schrift **Arial** aus Windows verwendet (nur eingebettet in die
erzeugten PDFs, nicht mitgeliefert).

## Marken

„Bambu Lab“, „P1S“, „A1“ und „AMS“ sind Marken der jeweiligen Inhaber. Die 3D-Druck-Verwaltung ist ein
unabhängiges Projekt und steht in keiner Verbindung zu Bambu Lab. Die Drucker werden ausschließlich lesend
über die im Drucker vorgesehene LAN-Schnittstelle abgefragt.

„DHL“, „Deutsche Post“, „Hermes“ und „DPD“ sind Marken der jeweiligen Unternehmen; das Programm verlinkt nur
auf deren Websites und liest selbst heruntergeladene Paketscheine ein – eine Schnittstelle zu den Paketdiensten gibt es nicht.

„Microsoft“, „Windows“, „OneDrive“ und „Outlook“ sind Marken der Microsoft Corporation; „Raspberry Pi“
ist eine Marke der Raspberry Pi Ltd; „FRITZ!Box“ ist eine Marke der AVM GmbH; „iPad“ ist eine Marke der Apple Inc.
