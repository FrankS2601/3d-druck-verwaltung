# Drucker einbinden

Die 3D-Druck-Verwaltung zeigt bis zu **4 Drucker** in der Statusanzeige, in der Web-App und im Windows-Programm –
auch von verschiedenen Herstellern gemischt. Das Programm **liest nur mit**: Es startet, pausiert oder stoppt keinen
Druck und ändert keine Einstellungen. Einzige Ausnahme ist der Knopf „Licht an/aus“ bei Bambu Lab und Elegoo.

- [Übersicht](#übersicht)
- [Einrichten im Programm](#einrichten-im-programm)
- [Bambu Lab](#bambu-lab)
- [Klipper / Moonraker](#klipper--moonraker)
- [Prusa – PrusaLink](#prusa--prusalink)
- [OctoPrint](#octoprint)
- [Elegoo SDCP](#elegoo-sdcp)
- [Druckdatei dem Auftrag zuordnen](#druckdatei-dem-auftrag-zuordnen)
- [Kalkulation aus der Slicer-Datei](#kalkulation-aus-der-slicer-datei)
- [Fehlersuche](#fehlersuche)
- [Eigenen Treiber schreiben](#eigenen-treiber-schreiben)

---

## Übersicht

| Anschluss (`typ`) | Protokoll / Port | Anmeldung | Status | Restzeit | Schicht | Vorschau | Kamera | Licht | AMS |
|---|---|---|:-:|:-:|:-:|:-:|:-:|:-:|:-:|
| Bambu Lab (`bambu`) | MQTT über TLS, 8883 · Kamera 6000 · FTPS 990 | Seriennummer + LAN-Zugangscode | ✓ | ✓ | ✓ | ✓ | ✓¹ | ✓ | ✓ |
| Klipper / Moonraker (`moonraker`) | HTTP, 7125 | optional API-Schlüssel | ✓ | ✓ | ✓² | ✓ | ✓³ | – | – |
| Prusa PrusaLink (`prusalink`) | HTTP, 80 | Digest (Benutzer `maker`) oder API-Schlüssel | ✓ | ✓ | – | ✓ | – | – | – |
| OctoPrint (`octoprint`) | HTTP, 80 | API-Schlüssel | ✓ | ✓ | – | ✓⁴ | ✓³ | – | – |
| Elegoo SDCP (`sdcp`) | WebSocket 3030 · UDP 3000 · Video 3031 | keine | ✓ | ✓ | ✓ | – | ✓ | ✓ | – |

¹ P1/A1-Serie über den Kamera-Port 6000; X1 nutzt RTSP und wird (noch) nicht als Livebild gezeigt.
² wenn der Slicer `SET_PRINT_STATS_INFO` in den G-Code schreibt (OrcaSlicer, PrusaSlicer/SuperSlicer mit passendem Start-G-Code).
³ MJPEG-Strom oder Einzelbilder (z. B. crowsnest/ustreamer, mjpg-streamer). WebRTC- und HLS-Kameras werden übersprungen.
⁴ wenn ein Thumbnail-Plugin (z. B. „Slicer Thumbnails“) die Vorschaubilder bereitstellt.

Alle Treiber kommen ohne Zusatzpakete aus (nur Python-Standardbibliothek).

---

## Einrichten im Programm

**Web-App:** Einstellungen → *Drucker für die Statusanzeige*
**Windows-Programm:** Einstellungen → *Drucker für die Statusanzeige …*

1. **Name** – erscheint in der Anzeige und in der Warteschlange (z. B. „P1S“, „MK4 links“).
2. **Hersteller / Anschluss** – danach werden nur die passenden Felder angezeigt.
3. **IP-Adresse** – ohne `http://`. Ein anderer Port wird mit Doppelpunkt angehängt: `192.168.178.70:7126`.
4. Je nach Anschluss **Seriennummer**, **Benutzer** und **Code / Schlüssel**.
5. **Speichern.** Nach ein paar Sekunden steht „verbunden“ und der aktuelle Zustand daneben.

Ein leeres Code-Feld beim erneuten Speichern behält den gespeicherten Code.

**Wo werden die Zugangsdaten gespeichert?** Nur in `drucker.json` im Datenordner (Dateirechte 600). Diese Datei ist
nicht in der Datenbank und wird **nicht** mit gesichert – nach einer Wiederherstellung die Codes einmal neu eintragen.
Aufbau (Beispiel):

```json
[
 {"name": "P1S",   "typ": "bambu",     "ip": "192.168.178.60", "seriennr": "01P00A000000000", "code": "12345678"},
 {"name": "MK4",   "typ": "prusalink", "ip": "192.168.178.80", "seriennr": "", "code": "Passwort", "benutzer": "maker"},
 {"name": "Voron", "typ": "moonraker", "ip": "192.168.178.70", "seriennr": "", "code": ""},
 {"name": "CC",    "typ": "sdcp",      "ip": "192.168.178.95", "seriennr": "", "code": ""}
]
```

Einträge ohne `typ` (aus älteren Versionen) gelten als Bambu Lab.

**Feste IP-Adresse:** Gib jedem Drucker im Router immer dieselbe Adresse (FRITZ!Box: Heimnetz → Netzwerk → Gerät
bearbeiten → „Diesem Netzwerkgerät immer die gleiche IPv4-Adresse zuweisen“). Sonst ist der Drucker nach einem
Neustart des Routers eventuell unter einer anderen Adresse.

---

## Bambu Lab

**Modelle:** P1S, P1P, A1, A1 mini, X1 Carbon, X1E (P2S/H2D: wie P1/X1, ungetestet).

**Eintragen:**
| Feld | Wo am Drucker |
|---|---|
| IP-Adresse | Einstellungen → Netzwerk/WLAN |
| Seriennummer | Einstellungen → Geräteinfo (auch in Bambu Studio/Handy) |
| LAN-Zugangscode | Einstellungen → Netzwerk/WLAN → „Access Code“ (8 Zeichen) |

**Was angezeigt wird:** Status, Druckphase (z. B. „Bett wird vermessen“), Fortschritt, Restzeit, Schicht, Temperaturen,
Lüfter, Geschwindigkeitsstufe, Licht, AMS-Fächer mit Farbe/Material/Restmenge und Feuchte, Fehlercodes mit Klartext,
Vorschaubild und Gewicht der laufenden Druckdatei (per FTPS vom Drucker gelesen), Kamera.

**Gut zu wissen**
- Cloud-Betrieb, Bambu Studio und Bambu Handy funktionieren parallel weiter.
- Die Fehler-Klartexte lädt das Programm einmal im Monat von bambulab.com (nur, wenn ein Bambu-Drucker eingetragen ist).
- Neuere Firmware-Versionen schränken den Zugriff von Fremdprogrammen teilweise ein. Klappt die Verbindung nach
  einem Update nicht mehr, am Drucker den **LAN-Modus** bzw. – falls vorhanden – den **Entwicklermodus** prüfen.
- Material lässt sich im Programm unter *Material* direkt aus dem AMS übernehmen.

---

## Klipper / Moonraker

**Modelle (Beispiele):** Voron, RatRig, Sovol SV06 (Klipper-Umbau)/SV07/SV08, Qidi Q1 Pro/X-Plus 3/X-Max 3,
Elegoo Neptune 4/4 Pro/4 Max, Creality K1/K2 mit freigeschaltetem Moonraker, Anycubic mit Kobra-Klipper-Mod und
alle Eigenbauten mit Mainsail oder Fluidd.

**Eintragen:**
| Feld | Inhalt |
|---|---|
| IP-Adresse | IP des Druckers bzw. des Klipper-Rechners. Port **7125** wird automatisch ergänzt |
| API-Schlüssel | meist **leer**. Nur nötig, wenn Moonraker „trusted_clients“ nicht für dein Netz freigibt |

**Verbindung prüfen:** Im Browser `http://IP:7125/printer/info` öffnen – es muss Text mit `"state": "ready"` erscheinen.

**API-Schlüssel finden** (falls nötig): `http://IP:7125/access/api_key` von einem freigegebenen Rechner aus, oder in
Mainsail/Fluidd unter Einstellungen. Alternativ in `moonraker.conf` dein Heimnetz freigeben:

```ini
[authorization]
trusted_clients:
    192.168.178.0/24
```

**Was angezeigt wird:** Status (standby, printing, paused, complete, cancelled, error), Fortschritt, Restzeit (aus der
geschätzten Druckzeit der Datei, sonst hochgerechnet), Schicht x/y, Düse/Bett, Bauteillüfter, Vorschaubild und
Filamentgewicht aus den Metadaten der Datei, Kamera aus `/server/webcams/list`. Meldet Klipper „shutdown“ oder
„error“, zeigt die Anzeige die Meldung.

**Creality K1/K2 mit Originalfirmware:** Die Originalfirmware bringt kein frei erreichbares Moonraker mit. Erst mit
Root-Zugang und installiertem Moonraker (z. B. über das „Creality Helper Script“) geht der Anschluss.

---

## Prusa – PrusaLink

**Modelle:** Original Prusa MK4/MK4S, MK3.9/MK3.9S, XL, MINI/MINI+, CORE One. MK3/MK3S/MK2.5 über einen
Raspberry Pi mit PrusaLink.

**Eintragen:**
| Feld | Wo |
|---|---|
| IP-Adresse | am Drucker: Einstellungen → Netzwerk |
| Benutzer | meist **`maker`** (am Drucker: Einstellungen → Netzwerk → PrusaLink) |
| Passwort | ebendort („Passwort“ / „Password“) |

Ältere PrusaLink-Versionen (z. B. MK3 mit Raspberry Pi) arbeiten mit einem **API-Schlüssel** statt Benutzer/Passwort:
dann das Feld *Benutzer* leeren und den Schlüssel als Passwort eintragen.

**Verbindung prüfen:** `http://IP/api/v1/status` im Browser öffnen – nach Eingabe von Benutzer und Passwort erscheint Text.

**Was angezeigt wird:** Status (bereit, druckt, pausiert, fertig, abgebrochen, „braucht Aufmerksamkeit“),
Fortschritt, Restzeit, Düse/Bett, Dateiname, Vorschaubild. PrusaLink stellt keine Kamera bereit (die Prusa-Kamera
läuft nur über Prusa Connect).

**Hinweis zu .bgcode:** Der Drucker zeigt binären G-Code problemlos an. Nur für die **Kalkulation aus der Datei**
braucht das Programm normalen Text-G-Code (siehe unten).

---

## OctoPrint

**Modelle:** jeder Drucker, der per USB an einem OctoPrint-Rechner hängt (z. B. Ender 3 mit OctoPi).

**Eintragen:**
| Feld | Wo |
|---|---|
| IP-Adresse | IP des OctoPrint-Rechners oder `octopi.local`; anderer Port: `192.168.178.90:5000` |
| API-Schlüssel | OctoPrint → Einstellungen (Schraubenschlüssel) → **Anwendungsschlüssel** → Schlüssel erzeugen |

Den globalen API-Schlüssel (Einstellungen → API) bitte **nicht** verwenden – ein eigener Anwendungsschlüssel lässt
sich jederzeit wieder entziehen.

**Verbindung prüfen:** `http://IP/api/version?apikey=SCHLÜSSEL` – es muss die Versionsnummer erscheinen.

**Was angezeigt wird:** Status, Fortschritt, Restzeit, Düse/Bett (und Kammer, wenn vorhanden), Dateiname,
Filamentmenge (aus dem Volumen, als Näherung für PLA umgerechnet), Kamera (Stream- oder Snapshot-Adresse aus den
OctoPrint-Einstellungen), Vorschaubild mit einem Thumbnail-Plugin.
Ist OctoPrint erreichbar, der Drucker aber nicht per USB verbunden, steht dort „OctoPrint läuft – Drucker nicht verbunden“.

---

## Elegoo SDCP

**Modelle:** Elegoo Centauri Carbon (FDM) sowie SDCP-fähige Harzdrucker (Saturn 3 Ultra, Saturn 4 Ultra, Mars 5 Ultra u. a.).

**Eintragen:** nur die **IP-Adresse** (am Drucker: Einstellungen → Netzwerk). Die Mainboard-ID fragt das Programm
beim Verbinden selbst ab (UDP-Port 3000). Falls das in deinem Netz nicht klappt, kannst du sie im Feld
*Mainboard-ID* eintragen (steht z. B. in ElegooSlicer bzw. Chitubox in den Geräteinfos).

**Was angezeigt wird:** Status, Fortschritt, Restzeit, Schicht x/y, Düse/Bett/Kammer, Lüfter, Licht (schaltbar),
Kamera (das Programm schaltet den Videostrom des Druckers bei Bedarf ein).

**Gut zu wissen:** Der Drucker lässt nur wenige gleichzeitige Verbindungen zu. Wenn zusätzlich ElegooSlicer, die
Elegoo-App und die Weboberfläche verbunden sind, kann eine davon abgewiesen werden.

---

## Druckdatei dem Auftrag zuordnen

Liegt eine Druckdatei mit demselben Namen (ohne Endung) unter *Fotos & Druckdateien* an einer Rechnung oder einem
Angebot, zeigt die Statusanzeige zum laufenden Druck „Rechnung 2027-012“ bzw. „Angebot A2027-004“ an – ohne
Kundennamen, weil die Anzeige für jeden sichtbar ist. Erkannt werden `.gcode.3mf`, `.3mf`, `.gcode`, `.bgcode`,
`.gco`, `.g`, `.ctb`, `.goo`.

---

## Kalkulation aus der Slicer-Datei

In der Rechnungs-/Angebotsposition übernimmt **„Aus Slicer-Datei (.3mf / .gcode) …“** Druckzeit, Gewicht und Material:

| Slicer | Datei | Was gelesen wird |
|---|---|---|
| Bambu Studio, OrcaSlicer | `.gcode.3mf` (Datei → Exportieren → geslicte Platte) | je Platte Zeit, Gewicht, Filamente mit Farbe |
| PrusaSlicer, SuperSlicer | `.gcode` | `estimated printing time`, `filament used [g]`, `filament_type`, `filament_colour` |
| Cura | `.gcode` | `;TIME:`, `;Filament used:` (Meter → Gramm als Näherung für 1,75 mm PLA) |

Binärer G-Code (`.bgcode`) lässt sich nicht lesen: in PrusaSlicer unter *Druckereinstellungen → Allgemein* „Binärer
G-Code“ ausschalten oder die Werte von Hand eintragen.

---

## Fehlersuche

| Meldung | Bedeutung / Lösung |
|---|---|
| **nicht erreichbar (aus?)** | IP falsch, Drucker aus, anderer Netzbereich (Gäste-WLAN, Repeater mit eigenem Netz) oder Firewall. IP im Browser testen (siehe Abschnitte oben). |
| **Anmeldung abgelehnt – Zugangscode/API-Schlüssel prüfen** | Code, Passwort oder API-Schlüssel falsch bzw. widerrufen. Neu eintragen und speichern. |
| **verbunden – warte auf Meldung** | Verbindung steht, der Drucker hat noch keinen Stand geschickt (Bambu: bis zu 1 Minute). |
| **Keine Meldungen mehr vom Drucker** | Verbindung abgerissen; das Programm verbindet sich selbst neu (alle 5–60 Sekunden). |
| **Klipper: shutdown** | Klipper selbst meldet einen Fehler – in Mainsail/Fluidd nachsehen und „Firmware Restart“. |
| **OctoPrint läuft – Drucker nicht verbunden** | In OctoPrint auf „Verbinden“ klicken (USB-Verbindung zum Drucker). |
| Kamera bleibt schwarz | Moonraker/OctoPrint: Kamera-Adresse in Mainsail/Fluidd bzw. OctoPrint prüfen; WebRTC-Kameras werden nicht unterstützt. Elegoo: andere Programme mit Livebild schließen. |

**Protokoll ansehen:** Mit Raspberry Pi `journalctl -u druckverwaltung -n 100` (Zeilen „Drucker …“). Ohne Pi:
`%LOCALAPPDATA%\3D-Druck-Verwaltung\Daten\server.log`.

**Nur PC:** Die Drucker werden nur überwacht, solange der PC läuft und der Datenteil gestartet ist.

---

## Eigenen Treiber schreiben

Weitere Hersteller lassen sich mit wenig Code ergänzen. Alle Treiber liefern über `zustand()` dasselbe Format; die
Oberflächen wissen nichts über den Hersteller.

### 1. Treiberklasse in `drucker_andere.py`

Für Drucker, die man **abfragen** kann (HTTP o. ä.), von `AbfrageDrucker` ableiten und `abfragen()` schreiben.
Die Grundklasse kümmert sich um Takt (alle 5 s), Neuverbindung, Fehlertexte, Druckstunden, „fertig seit“, das
Nachladen der Vorschau und das Zusammenbauen von `zustand()`.

```python
class BeispielDrucker(AbfrageDrucker):
    TYP = "beispiel"
    STANDARD_PORT = 8080

    def kopf(self):                                  # HTTP-Kopfzeilen, z. B. API-Schlüssel
        return {"Accept": "application/json", "X-Api-Key": self.cfg.get("code", "")}

    def abfragen(self):
        d = self.http("/api/status")                 # wirft bei Fehlern -> „nicht erreichbar“ / „Anmeldung abgelehnt“
        s = self._leerer_stand()
        s["status"] = {"idle": "IDLE", "printing": "RUNNING", "paused": "PAUSE",
                       "done": "FINISH", "error": "FAILED"}.get(d["state"], "IDLE")
        s["datei"] = _stamm(d.get("file"))          # Name ohne Ordner und Endung
        s["datei_voll"] = d.get("file")             # optional: voller Pfad für dateiinfo()
        s["prozent"] = d.get("progress")            # 0–100
        s["rest_min"] = d.get("remaining_s", 0) // 60
        s["duese"], s["duese_ziel"] = d["nozzle"], d["nozzle_target"]
        s["bett"], s["bett_ziel"] = d["bed"], d["bed_target"]
        return s

    def dateiinfo(self, name):                       # optional: Vorschaubild (PNG/JPEG-Bytes) und Gramm
        return {"bild": self.http("/thumb/" + name, roh=True), "gramm": 12.3}
```

Felder von `_leerer_stand()`:

| Feld | Inhalt |
|---|---|
| `status` | `IDLE`, `PREPARE`, `RUNNING`, `PAUSE`, `FINISH`, `FAILED` |
| `status_text` | optional eigener Text statt „druckt“, „pausiert“ … |
| `datei`, `datei_voll` | Anzeigename ohne Endung; voller Name für `dateiinfo()` |
| `prozent`, `rest_min` | Fortschritt 0–100, Restzeit in Minuten |
| `schicht`, `schichten` | aktuelle / gesamte Schicht |
| `duese`, `duese_ziel`, `bett`, `bett_ziel`, `kammer` | °C |
| `phase` | kurzer Text zur Druckphase („Bett wird vermessen“) |
| `licht` | `True`/`False` oder `None` (= kein Licht-Knopf) |
| `luefter` | `{"bauteil": %, "hilfs": %, "gehaeuse": %}` |
| `fehler_texte` | `[{"code": "...", "text": "..."}]` |

Drucker, die ihren Zustand **selbst schicken** (WebSocket, MQTT), überschreiben stattdessen `_lauf()` und rufen für jede
Meldung `self._uebernehmen(stand)` auf – Vorbild ist `SdcpDrucker`.

**Kamera:** `self.live = _dr.KameraLive(self.cfg, self.log, oeffnen=...)` mit einer Funktion, die
`(verbindung, naechstes_bild)` liefert. Fertig vorhanden: `mjpeg_oeffnen(url)` und `schnappschuss_oeffnen(url)`.

**Licht:** `licht(self, an)` überschreiben; sonst meldet die Anzeige „lässt sich nicht schalten“.

### 2. Anmelden

- `drucker_andere.py`: am Ende in `TREIBER` eintragen: `"beispiel": BeispielDrucker`
- `drucker.py`: in `TYPEN` Anzeigename, ob Seriennummer/Code Pflicht sind, und die Bezeichnung des Codes
- `druckserver/web/index.html` bzw. `setup/server/web/index.html`: in `DR_TYPEN` Name, Platzhalter, Feldnamen und Hilfetext
- `…/setup/programm/druckverwaltung.pyw`: in `DruckerFenster.TYPEN` und `HILFE`

### 3. Testen

`tests/test_drucker_andere.py` startet für jeden Anschluss einen kleinen nachgebauten Drucker im eigenen Rechner und
prüft Status, Vorschau, Kamera, Licht und Fehlermeldungen:

```bash
python3 tests/test_drucker_andere.py Raspberry-Pi/druckserver     # Paket „nur PC“: setup/server
```

Für einen neuen Treiber dort einen weiteren Nachbau ergänzen. Bitte im Pull Request angeben, mit welchem echten
Drucker und welcher Firmware getestet wurde.

### Grundsätze

- **Nur lesen.** Keine Druckbefehle, keine Einstellungen am Drucker ändern.
- **Nur Standardbibliothek**, damit die Installation auf dem Pi und am PC einfach bleibt.
- Zugangsdaten nur über `self.cfg` (kommt aus `drucker.json`), niemals ins Protokoll schreiben.
- Höchstens alle paar Sekunden abfragen – der Drucker soll sich aufs Drucken konzentrieren.
