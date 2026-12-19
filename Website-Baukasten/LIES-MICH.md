# Website-Baukasten

Mit diesen Dateien nimmt deine eigene Website **Anfragen** entgegen, die automatisch in der 3D-Druck-Verwaltung
landen, und zeigt eine **Galerie** mit Fotos, die du im Programm freigibst. Nötig ist nur ein normaler Webspace
mit **PHP 7.4 oder neuer** (z. B. All-Inkl, IONOS, Strato, Netcup) und **HTTPS**.

## Dateien

| Datei / Ordner | Zweck |
|---|---|
| `anfrage.php` | nimmt das Formular entgegen, speichert die Anfrage in `anfragen/`, schickt eine kurze Hinweis-Mail |
| `anfrage-abholen.php` | Abholstelle: hier holt das Programm alle 5 Minuten neue Anfragen ab und löscht sie danach |
| `galerie.php` | hier lädt das Programm freigegebene Fotos hoch bzw. löscht sie |
| `anfragen/` (mit `.htaccess`) | geschützter Ordner für eingegangene Anfragen und die Zugangsdatei `konfig.php` |
| `galerie/` (mit `.htaccess`) | öffentliche Fotos und `galerie.json` (in diesem Ordner läuft kein Skript) |
| `beispiel.html` | fertiges Formular und Galerie-Block zum Übernehmen in die eigene Seite |

Die Dateien `.htaccess` sind „versteckt“ – beim Hochladen darauf achten, dass sie mitkommen (im FTP-Programm
versteckte Dateien anzeigen).

## Einrichten

1. Alle Dateien und beide Ordner in das Hauptverzeichnis deiner Website hochladen.
2. In `anfrage.php` oben (Abschnitt „Hier anpassen“) optional den **Abholort** und den **Danke-Text** eintragen.
3. Formular und/oder Galerie aus `beispiel.html` in deine Seite übernehmen (oder `beispiel.html` umbenennen und anpassen).
4. Im Programm: **Einstellungen → Firmendaten** E-Mail-Adresse eintragen (an sie gehen die Hinweis-Mails).
5. **Einstellungen → Anfragen von der Website**: Adresse der Abholstelle eintragen, z. B.
   `https://deine-domain.de/anfrage-abholen.php`, speichern.
6. **„Zugangsdatei herunterladen“** (PC: „Zugangsdatei speichern …“) und die Datei **`konfig.php`** in den Ordner
   **`anfragen/`** auf dem Webspace laden.
7. **„Jetzt abrufen“** – es muss „Keine neuen Anfragen“ erscheinen. Danach eine Testanfrage über das Formular schicken.

Die Zugangsdatei enthält nur einen **Prüfwert** (SHA-256), nicht den Schlüssel selbst. Wird im Programm eine neue
Zugangsdatei erzeugt, gilt die alte nicht mehr.

## Galerie

Im Programm an einer Rechnung oder einem Angebot unter *Fotos & Druckdateien* beim Foto auf **Website** – Titel und
optional Material eintragen, bestätigen, dass das Foto gezeigt werden darf. Das Programm lädt eine verkleinerte Kopie
(max. 1600 px) **ohne Aufnahmedaten** (GPS, Kameramodell) hoch, höchstens 30 Fotos. „Von der Website nehmen“ löscht
es wieder.

## Datenschutz

- Anfragen liegen nur so lange auf dem Webspace, bis das Programm sie abholt (normalerweise wenige Minuten).
- Spam-Schutz ohne Cookies und ohne fremde Dienste: unsichtbares Feld, Mindestzeit zum Ausfüllen, höchstens
  5 Anfragen je Stunde und Anschluss (gespeichert wird nur ein Prüfwert der IP-Adresse, für einen Tag).
- In der **Datenschutzerklärung** deiner Website musst du das Formular, die Speicherung und die Löschfrist erwähnen.
  Das Programm löscht Anfragen ohne Auftrag nach 6 Monaten automatisch.
- Impressum, Datenschutzerklärung und ggf. Widerrufsbelehrung erstellst du selbst – sie hängen von deinem Betrieb ab.
