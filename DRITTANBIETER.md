# Verwendete Software von Drittanbietern

Die 3D-Druck-Verwaltung enthält selbst **keinen** fremden Programmcode. Die folgenden Programme und
Bibliotheken werden aber bei der Installation aus den offiziellen Quellen geladen und verwendet.
Für sie gelten jeweils ihre eigenen Lizenzen.

| Software | Wofür | Lizenz | Woher |
|---|---|---|---|
| Python | Programmiersprache für Server und PC-Programm | Python Software Foundation License | python.org bzw. Raspberry Pi OS |
| ReportLab (Open-Source-Version) | Erzeugt die PDF-Rechnungen und -Belege | BSD-Lizenz | PyPI (PC), Paket `python3-reportlab` (Pi) |
| openpyxl | Import alter Excel-Daten am PC | MIT-Lizenz | PyPI |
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

„Microsoft“, „Windows“, „OneDrive“ und „Outlook“ sind Marken der Microsoft Corporation; „Raspberry Pi“
ist eine Marke der Raspberry Pi Ltd; „FRITZ!Box“ ist eine Marke der AVM GmbH; „iPad“ ist eine Marke der Apple Inc.
