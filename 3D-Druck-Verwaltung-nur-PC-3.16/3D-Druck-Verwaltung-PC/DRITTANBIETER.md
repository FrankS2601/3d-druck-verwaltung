# Verwendete Software von Drittanbietern

Die 3D-Druck-Verwaltung enthält selbst nur **einen** fremden Programmteil: pdf.js (siehe unten, mit Lizenztext). Die übrigen
Programme und Bibliotheken werden bei der Installation aus den offiziellen Quellen geladen bzw. sind Teil von Windows. Es gelten jeweils ihre eigenen Lizenzen.

| Software | Wofür | Lizenz | Woher |
|---|---|---|---|
| Python | Programmiersprache für Programm und Datenteil | Python Software Foundation License | python.org / winget |
| ReportLab (Open-Source-Version) | PDF-Rechnungen und -Belege | BSD-Lizenz | PyPI |
| openpyxl | Import alter Excel-Daten | MIT-Lizenz | PyPI |
| pdf.js (Mozilla) | Zeigt PDFs in der Web-App auf iPad/Handy an (Ordner `web/pdfjs`, Lizenztext liegt bei) | Apache-Lizenz 2.0 | mozilla.github.io/pdf.js |
| pypdfium2 (mit PDFium) | Liest Paketschein-PDFs am Windows-PC ohne Raspberry Pi | Apache-Lizenz 2.0 bzw. BSD-3-Clause | PyPI |
| SQLite | Datenbank | Public Domain | in Python enthalten |
| Tcl/Tk (tkinter) | Fenster des Programms | BSD-artige Tcl/Tk-Lizenz | in Python für Windows enthalten |

Für die PDFs wird die Schrift **Arial** aus Windows verwendet (nur in die erzeugten PDFs eingebettet, nicht mitgeliefert).

## Marken

„Bambu Lab“, „P1S“, „A1“ und „AMS“ sind Marken der jeweiligen Inhaber. Die 3D-Druck-Verwaltung ist ein unabhängiges Projekt
und steht in keiner Verbindung zu Bambu Lab; die Drucker werden nur lesend über ihre LAN-Schnittstelle abgefragt.
„DHL“, „Deutsche Post“, „Hermes“ und „DPD“ sind Marken der jeweiligen Unternehmen; das Programm verlinkt nur
auf deren Websites und liest selbst heruntergeladene Paketscheine ein – eine Schnittstelle zu den Paketdiensten gibt es nicht.

„Microsoft“, „Windows“, „OneDrive“ und „Outlook“ sind Marken der Microsoft Corporation.
