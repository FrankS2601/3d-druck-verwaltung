# -*- coding: utf-8 -*-
"""3D-Druck-Verwaltung – Kunden, Material, Rechnungen, PDF und Outlook-Versand."""
import datetime as dt
import sys
import traceback
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import kern
import fernzugriff
import altdaten
from kern import euro, zahl, zahl_de, datum_de, datum_iso, stunden

VERSION = "3.16"

# Bildschirm-Skalierung: Windows meldet bei 150 % / 200 % (z. B. Surface) mehr Pixel pro Zoll. Schriften wachsen
# dann von selbst mit, feste Pixelmaße (Fenstergröße, Spaltenbreiten, Zeilenhöhe, Umbruchbreiten) nicht – deshalb
# laufen alle Pixelangaben über px(). FAKTOR wird beim Start des Hauptfensters gesetzt.
FAKTOR = 1.0


def px(n):
    return int(round(n * FAKTOR))


def passende_groesse(fenster, b, h):
    """Fenstergröße b×h (bei 100 %) – skaliert, aber nie größer als der Bildschirm."""
    sw, sh = fenster.winfo_screenwidth(), fenster.winfo_screenheight()
    return f"{min(px(b), sw - 40)}x{min(px(h), sh - 100)}"
TEAL = "#1F4E5F"
# Farben der Startseite (wie in der Web-App)
ST = dict(bg="#F3F6F7", karte="#FFFFFF", linie="#D3DEE2", fg="#14262D", muted="#5B6F77", hover="#E9EFF1",
          rot="#B3261E", rot_soft="#FBE1DE", ok="#1C7A43", ok_soft="#DDF1E4", warn="#9A5B00", warn_soft="#FBEBD0",
          acc=TEAL, acc_soft="#DCEAEE", fil="#E8833A", fil_soft="#FBE6D6", grau_soft="#E9EFF1")
MONATE_LANG = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September", "Oktober", "November", "Dezember"]
WOCHENTAGE = ["Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag", "Sonntag"]


# ==========================================================================
# Hilfen
# ==========================================================================
def fehler(parent, ex):
    messagebox.showerror("Hinweis", str(ex), parent=parent)


def baum(parent, spalten, hoehe=18):
    """Treeview mit Scrollbar. spalten: Liste (id, Titel, Breite, Ausrichtung)"""
    rahmen = ttk.Frame(parent)
    tv = ttk.Treeview(rahmen, columns=[s[0] for s in spalten], show="headings", height=hoehe, selectmode="browse")
    for sid, titel, breite, ausr in spalten:
        tv.heading(sid, text=titel, command=lambda c=sid: sortiere(tv, c, False))
        tv.column(sid, width=px(breite), anchor=ausr, stretch=(ausr == "w"))
    sb = ttk.Scrollbar(rahmen, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    tv.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    tv.tag_configure("rot", foreground="#B00020")
    tv.tag_configure("gruen", foreground="#1B7F3B")
    tv.tag_configure("grau", foreground="#8A8A8A")
    return rahmen, tv


def sortiere(tv, spalte, absteigend):
    def schluessel(wert):
        s = str(wert).replace(" €", "").replace(".", "").replace(",", ".")
        try:
            return (0, float(s))
        except ValueError:
            try:
                return (0, dt.datetime.strptime(str(wert), "%d.%m.%Y").timestamp())
            except ValueError:
                return (1, str(wert).lower())
    werte = [(schluessel(tv.set(k, spalte)), k) for k in tv.get_children("")]
    werte.sort(reverse=absteigend)
    for i, (_, k) in enumerate(werte):
        tv.move(k, "", i)
    tv.heading(spalte, command=lambda: sortiere(tv, spalte, not absteigend))


def auswahl(tv):
    sel = tv.selection()
    return int(sel[0]) if sel else None


class Dialog(tk.Toplevel):
    """Modaler Dialog mit Formularfeldern."""

    def __init__(self, parent, titel):
        super().__init__(parent)
        self.title(titel)
        self.transient(parent.winfo_toplevel())
        self.resizable(True, False)
        self.ergebnis = None
        self.inhalt = ttk.Frame(self, padding=14)
        self.inhalt.pack(fill="both", expand=True)
        self.inhalt.columnconfigure(1, weight=1)
        self.felder = {}
        self.zeile = 0
        self.bind("<Escape>", lambda e: self.destroy())

    def feld(self, key, label, wert="", breite=40, werte=None, nur_lesen=False, hinweis=None):
        ttk.Label(self.inhalt, text=label).grid(row=self.zeile, column=0, sticky="w", pady=3, padx=(0, 10))
        var = tk.StringVar(value="" if wert is None else str(wert))
        if werte is not None:
            w = ttk.Combobox(self.inhalt, textvariable=var, values=werte, width=breite)
        else:
            w = ttk.Entry(self.inhalt, textvariable=var, width=breite)
        if nur_lesen:
            w.configure(state="readonly")
        w.grid(row=self.zeile, column=1, sticky="we", pady=3)
        if hinweis:
            ttk.Label(self.inhalt, text=hinweis, foreground="#6B7B83").grid(row=self.zeile, column=2, sticky="w", padx=(8, 0))
        self.felder[key] = var
        self.zeile += 1
        return w

    def knoepfe(self, ok_text="Speichern"):
        f = ttk.Frame(self.inhalt)
        f.grid(row=self.zeile + 1, column=0, columnspan=3, sticky="e", pady=(12, 0))
        ttk.Button(f, text="Abbrechen", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(f, text=ok_text, command=self._ok, style="Akzent.TButton").pack(side="right")
        self.bind("<Return>", lambda e: self._ok())

    def werte(self):
        return {k: v.get().strip() for k, v in self.felder.items()}

    def _ok(self):
        try:
            self.ergebnis = self.pruefe()
        except ValueError as ex:
            fehler(self, ex)
            return
        self.destroy()

    def pruefe(self):
        return self.werte()

    def zeigen(self):
        self.update_idletasks()
        p = self.master.winfo_toplevel()
        x = p.winfo_rootx() + max(0, (p.winfo_width() - self.winfo_width()) // 2)
        y = p.winfo_rooty() + max(0, (p.winfo_height() - self.winfo_height()) // 3)
        self.geometry(f"+{x}+{y}")
        self.grab_set()
        self.focus_set()
        self.wait_window()
        eltern = self.master.winfo_toplevel()
        if isinstance(eltern, tk.Toplevel) and eltern.winfo_exists():
            eltern.grab_set()  # Rechnungsfenster wieder modal machen
        return self.ergebnis


# ==========================================================================
# Dialoge: Kunde, Material, Position
# ==========================================================================
class KundenDialog(Dialog):
    def __init__(self, parent, db, kunde=None):
        super().__init__(parent, "Kunde bearbeiten" if kunde else "Neuer Kunde")
        k = dict(kunde) if kunde else {}
        self.feld("kdnr", "Kunden-Nr.", k.get("kdnr") or db.naechste_nr("kunden", "kdnr", "K"), 12)
        self.feld("name", "Firma / Name *", k.get("name"))
        self.feld("ansprechpartner", "Ansprechpartner", k.get("ansprechpartner"))
        self.feld("strasse", "Straße und Nr.", k.get("strasse"))
        self.feld("plz", "PLZ", k.get("plz"), 10)
        self.feld("ort", "Ort", k.get("ort"))
        self.feld("email", "E-Mail", k.get("email"))
        self.feld("telefon", "Telefon", k.get("telefon"))
        self.feld("notiz", "Notiz", k.get("notiz"))
        self.erechnung = tk.BooleanVar(value=bool(k.get("erechnung")))
        ttk.Checkbutton(self.inhalt, text="E-Rechnung (XRechnung) zusätzlich zum PDF mitschicken – für Firmen/Behörden, die das verlangen",
                        variable=self.erechnung).grid(row=self.zeile, column=0, columnspan=3, sticky="w", pady=(6, 0))
        self.zeile += 1
        self.knoepfe()

    def pruefe(self):
        w = self.werte()
        if w["email"] and ("@" not in w["email"] or "." not in w["email"].split("@")[-1]):
            raise ValueError("Die E-Mail-Adresse sieht nicht gültig aus.")
        w["erechnung"] = self.erechnung.get()
        return w


class MaterialDialog(Dialog):
    TYPEN = ["PLA", "PLA+", "PETG", "ABS", "ASA", "TPU", "PA", "PC", "PVA", "Resin", "Sonstiges"]

    def __init__(self, parent, db, mat=None):
        super().__init__(parent, "Material bearbeiten" if mat else "Neues Material")
        m = dict(mat) if mat else {}
        self.db = db
        if not mat and isinstance(db, fernzugriff.RemoteDB):
            kopf = ttk.Frame(self.inhalt)
            kopf.grid(row=self.zeile, column=0, columnspan=3, sticky="we", pady=(0, 8))
            ttk.Button(kopf, text="Aus AMS übernehmen …", command=self._aus_ams).pack(side="left")
            self.info_ams = ttk.Label(kopf, text="Spule ins AMS legen, dann hier übernehmen.", foreground="#6B7B83",
                                      wraplength=px(380), justify="left")
            self.info_ams.pack(side="left", padx=(10, 0))
            self.zeile += 1
        self.feld("matnr", "Material-Nr.", m.get("matnr") or db.naechste_nr("material", "matnr", "M"), 12)
        self.feld("bezeichnung", "Bezeichnung *", m.get("bezeichnung"), hinweis="z. B. PLA Basic")
        self.feld("typ", "Typ", m.get("typ") or "PLA", 12, werte=self.TYPEN)
        self.feld("hersteller", "Hersteller", m.get("hersteller"))
        self.feld("farbe", "Farbe", m.get("farbe"))
        self.feld("spulengewicht", "Spulengewicht", zahl_de(m.get("spulengewicht", 1000), 0), 12, hinweis="Gramm")
        self.feld("spulenpreis", "Preis je Spule", zahl_de(m.get("spulenpreis", 0)), 12, hinweis="€")
        self.feld("spulen_gekauft", "Gekaufte Spulen", zahl_de(m.get("spulen_gekauft", 0), 0), 12,
                  hinweis="insgesamt (für den Bestand)")
        self.feld("mindestbestand", "Mindestbestand", zahl_de(m.get("mindestbestand", 300), 0), 12,
                  hinweis="Gramm – darunter Warnung")
        self.knoepfe()

    def _aus_ams(self):
        try:
            liste = self.db.drucker_status()
        except Exception as ex:
            return fehler(self, ex)
        spulen = {}
        for d in liste:
            if not d.get("verbunden"):
                continue
            for f in d.get("faecher") or []:
                if f.get("leer") or not f.get("material"):
                    continue
                ort = "extern" if f.get("extern") else f"Fach {f['nr'] % 4 + 1}"
                spulen[f"{d['name']} · {ort}: {f.get('sorte') or f['material']} {kern.farbname(f.get('farbe'))}"] = f
        if not spulen:
            return messagebox.showinfo("AMS", "In keinem verbundenen Drucker steckt gerade eine Spule im AMS." if liste
                                       else "Es sind noch keine Drucker eingerichtet.", parent=self)
        f = SpulenWahl(self, spulen).zeigen()
        if not f:
            return
        farbe = kern.farbname(f.get("farbe"))
        werte = {"bezeichnung": f.get("sorte") or f["material"], "typ": f["material"], "farbe": farbe,
                 "hersteller": f.get("hersteller") or "", "spulengewicht": zahl_de(f["gewicht"], 0) if f.get("gewicht") else ""}
        for k, v in werte.items():
            if v:
                self.felder[k].set(v)
        doppelt = next((m for m in self.db.materialien() if (m["typ"] or "").lower() == f["material"].lower()
                        and (m["farbe"] or "").lower() == farbe.lower()), None)
        self.info_ams.configure(text=f"Übernommen: {werte['bezeichnung']} {farbe}. Preis je Spule bitte noch eintragen."
                                + (f"\nAchtung: {doppelt['matnr']} · {doppelt['bezeichnung']} {doppelt['farbe'] or ''} gibt es schon – "
                                   "dann besser dort „Spulen gekauft“ buchen." if doppelt else ""),
                                foreground="#9A5B00" if doppelt else TEAL)

    def pruefe(self):
        w = self.werte()
        for k in ("spulengewicht", "spulenpreis", "spulen_gekauft", "mindestbestand"):
            w[k] = zahl(w[k])
        if w["spulengewicht"] <= 0:
            raise ValueError("Das Spulengewicht muss größer als 0 sein.")
        return w


class PositionsDialog(Dialog):
    KEIN = "– kein Material (Dienstleistung, Versand …) –"

    def __init__(self, parent, db, pos=None):
        super().__init__(parent, "Position bearbeiten" if pos else "Neue Position")
        self.db = db
        p = dict(pos) if pos else {}
        self.mats = {f"{m['matnr']} – {m['bezeichnung']} {m['farbe'] or ''}".strip(): m["id"] for m in db.materialien()}
        aktuell = next((n for n, i in self.mats.items() if i == p.get("material_id")), self.KEIN)
        kopf = ttk.Frame(self.inhalt)
        kopf.grid(row=self.zeile, column=0, columnspan=3, sticky="we", pady=(0, 8))
        ttk.Button(kopf, text="Aus Bambu Studio (.3mf) …", command=self._aus_3mf).pack(side="left")
        self.info_3mf = ttk.Label(kopf, text="Geslicte Datei (.gcode.3mf) wählen – in Bambu Studio: Platte slicen, dann Datei → Exportieren → geslicte Platte exportieren. Gewicht, Druckzeit und Material werden eingetragen.",
                                  foreground="#6B7B83", wraplength=px(420), justify="left")
        self.info_3mf.pack(side="left", padx=(10, 0))
        self.zeile += 1
        self.feld("beschreibung", "Beschreibung *", p.get("beschreibung"), 50)
        cb = self.feld("material", "Material", aktuell, 48, werte=[self.KEIN] + list(self.mats))
        cb.configure(state="readonly")
        self.feld("gramm", "Gewicht pro Stück", zahl_de(p["gramm"], 1) if p.get("gramm") else "", 12,
                  hinweis="Gramm (aus dem Slicer)")
        self.feld("stunden", "Druckzeit pro Stück", self._zeit(p.get("stunden")), 12,
                  hinweis="z. B. 2h 30m · 2:30 · 2,5")
        self.feld("menge", "Menge", zahl_de(p.get("menge", 1), 0) if float(p.get("menge", 1)).is_integer()
                  else zahl_de(p["menge"]), 12)
        ttk.Separator(self.inhalt).grid(row=self.zeile, column=0, columnspan=3, sticky="we", pady=8)
        self.zeile += 1
        ttk.Label(self.inhalt, text="Kalkulierter Stückpreis").grid(row=self.zeile, column=0, sticky="w")
        self.kalk = ttk.Label(self.inhalt, text="", font=("Segoe UI", 10, "bold"), foreground=TEAL)
        self.kalk.grid(row=self.zeile, column=1, sticky="w")
        self.zeile += 1
        self.feld("preis_manuell", "Eigener Stückpreis",
                  zahl_de(p["preis_manuell"]) if p.get("preis_manuell") is not None else "", 12,
                  hinweis="€ – leer lassen = kalkulierter Preis")
        ttk.Separator(self.inhalt).grid(row=self.zeile, column=0, columnspan=3, sticky="we", pady=8)
        self.zeile += 1
        self.feld("lizenz", "Modell / Lizenz", p.get("lizenz") or "", 50, hinweis="nur intern")
        ttk.Label(self.inhalt, text="Woher das Modell stammt und unter welcher Lizenz du es verkaufen darfst,\n"
                                    "z. B. „Vase Spiral – MakerWorld, kommerzielle Lizenz gekauft 12.01.2027“.\n"
                                    "Steht nicht auf Rechnung, Angebot oder E-Rechnung.",
                  foreground="#6B7B83").grid(row=self.zeile, column=1, columnspan=2, sticky="w")
        self.zeile += 1
        for k in ("material", "gramm", "stunden"):
            self.felder[k].trace_add("write", lambda *a: self._neu_rechnen())
        self._neu_rechnen()
        self.knoepfe("Übernehmen")

    def _aus_3mf(self):
        pfad = filedialog.askopenfilename(parent=self, title="Bambu-Studio-Datei wählen",
                                          filetypes=[("Bambu Studio", "*.3mf"), ("Alle Dateien", "*.*")])
        if not pfad:
            return
        try:
            with open(pfad, "rb") as f:
                d = kern.bambu_3mf_lesen(f.read(), pfad.replace("\\", "/").split("/")[-1])
        except (OSError, ValueError) as ex:
            return fehler(self, ex)
        pl = d["platten"][0]
        if len(d["platten"]) > 1:
            pl = PlattenWahl(self, d["platten"]).zeigen()
            if not pl:
                return
        g, minuten, menge = pl["gramm"], pl["minuten"], None
        if pl["teile"] > 1 and messagebox.askyesno(
                "Mehrere Teile auf der Platte",
                f"Auf Platte {pl['nr']} liegen {pl['teile']} Teile.\n\nGewicht und Druckzeit pro Stück eintragen (÷ {pl['teile']}) "
                f"und Menge {pl['teile']}?", parent=self):
            g, minuten, menge = g / pl["teile"], minuten / pl["teile"], pl["teile"]
        if not self.felder["beschreibung"].get().strip():
            self.felder["beschreibung"].set((", ".join(pl["objekte"]) or d["name"])[:120])
        self.felder["gramm"].set(zahl_de(g, 1))
        self.felder["stunden"].set(kern.druckzeit_text(minuten))
        if menge and zahl(self.felder["menge"].get(), 1) == 1:
            self.felder["menge"].set(str(menge))
        f = pl["filamente"][0] if pl["filamente"] else {}
        mid = kern.material_vorschlag(self.db.materialien(), f.get("typ"), f.get("farbe"))
        if mid:
            self.felder["material"].set(next(n for n, i in self.mats.items() if i == mid))
        fil = " + ".join(f"{x['typ']} {x['farbname'] or x['farbe']} {zahl_de(x['gramm'], 1)} g" for x in pl["filamente"])
        self.info_3mf.configure(
            text=f"Platte {pl['nr']}: {zahl_de(pl['gramm'], 1)} g · {kern.druckzeit_text(pl['minuten'])} h" + (f" · {fil}" if fil else "")
            + ("" if mid else "\nKein passendes Material gefunden – bitte auswählen.")
            + ("\nMehrfarbig: Material = meistgenutztes Filament, Gewicht = alle zusammen." if len(pl["filamente"]) > 1 else ""),
            foreground=TEAL if mid else "#9A5B00")

    @staticmethod
    def _zeit(h):
        if not h:
            return ""
        minuten = round(h * 60)
        return f"{minuten // 60}h {minuten % 60}m"

    def _neu_rechnen(self):
        try:
            mid = self.mats.get(self.felder["material"].get())
            preis = self.db.kalkuliere(mid, zahl(self.felder["gramm"].get()), stunden(self.felder["stunden"].get()))
            self.kalk.configure(text=euro(preis))
        except ValueError:
            self.kalk.configure(text="–")

    def pruefe(self):
        w = self.werte()
        if not w["beschreibung"]:
            raise ValueError("Bitte eine Beschreibung eingeben.")
        menge = zahl(w["menge"], 1)
        if menge <= 0:
            raise ValueError("Die Menge muss größer als 0 sein.")
        mid = self.mats.get(w["material"])
        manuell = zahl(w["preis_manuell"]) if w["preis_manuell"] else None
        gramm, std = zahl(w["gramm"]), stunden(w["stunden"])
        if mid is None and manuell is None and std == 0:
            raise ValueError("Ohne Material und Druckzeit bitte einen eigenen Stückpreis eingeben.")
        return dict(beschreibung=w["beschreibung"], material_id=mid, gramm=gramm, stunden=std, menge=menge,
                    preis_manuell=manuell, lizenz=kern.lizenz_text(w["lizenz"]))


class VerbindungsDialog(Dialog):
    def __init__(self, parent, server="druckpi.local", benutzer="", einzelplatz=False):
        super().__init__(parent, "Anmelden" if einzelplatz else "Mit dem Raspberry Pi verbinden")
        text = ("Die Daten liegen auf diesem PC. Melde dich mit deinem Benutzernamen und Passwort an."
                if einzelplatz else "Deine Daten liegen auf dem Raspberry Pi. Gib seine Adresse sowie deinen\n"
                                    "Benutzernamen und dein Passwort ein.")
        ttk.Label(self.inhalt, text=text, foreground="#4A5A61").grid(
            row=self.zeile, column=0, columnspan=3, sticky="w", pady=(0, 10))
        self.zeile += 1
        self.feld("server", "Adresse", server, 34, hinweis="z. B. druckpi.local oder 192.168.10.50")
        self.feld("benutzer", "Benutzername", benutzer, 34)
        self.feld("passwort", "Passwort", "", 34).configure(show="•")
        self.knoepfe("Verbinden")

    def pruefe(self):
        w = self.werte()
        self.config(cursor="watch")
        self.update()
        try:
            server = w["server"]
            if not server.startswith("http://"):
                server = verschluesselung_einrichten(self, server) or server
            try:
                return fernzugriff.anmelden(server, w["benutzer"], self.felder["passwort"].get())
            except fernzugriff.ZertifikatFehler:
                # Pi neu eingerichtet → neues Zertifikat holen und Fingerabdruck bestätigen lassen
                self.config(cursor="")
                if not messagebox.askyesno(
                        "Neues Zertifikat",
                        "Der Raspberry Pi hat ein neues Zertifikat – das ist normal, wenn er neu eingerichtet "
                        "oder wiederhergestellt wurde.\n\nNeues Zertifikat jetzt holen und den Fingerabdruck "
                        "bestätigen?", parent=self):
                    raise ValueError("Abgebrochen – das alte Zertifikat bleibt gespeichert.")
                server = verschluesselung_einrichten(self, w["server"], neu_holen=True) or w["server"]
                return fernzugriff.anmelden(server, w["benutzer"], self.felder["passwort"].get())
        except (fernzugriff.Anmeldefehler, fernzugriff.Verbindungsfehler) as ex:
            raise ValueError(str(ex))
        finally:
            self.config(cursor="")


def verschluesselung_einrichten(parent, server, neu_holen=False):
    """Beim ersten Verbinden das Zertifikat des Pi holen und vom Benutzer bestätigen lassen.
    Gibt die https-Adresse zurück – oder None, wenn unverschlüsselt weitergearbeitet wird.
    neu_holen=True: gespeichertes Zertifikat verwerfen (Pi wurde neu eingerichtet)."""
    host = fernzugriff.host_von(server)
    if neu_holen:
        try:
            fernzugriff.ca_pfad().unlink()
        except FileNotFoundError:
            pass
    if fernzugriff.ca_pfad().exists():
        return f"https://{host}:{fernzugriff.HTTPS_PORT}"
    try:
        pem, fp = fernzugriff.zertifikat_holen(host)
    except fernzugriff.Verbindungsfehler as ex:
        messagebox.showwarning("Ohne Verschlüsselung", f"{ex}\n\nDie Verbindung wird vorerst unverschlüsselt aufgebaut.", parent=parent)
        return None
    if messagebox.askyesno("Zertifikat des Raspberry Pi bestätigen",
                           "Damit niemand im Netzwerk mitlesen kann, wird die Verbindung verschlüsselt.\n\n"
                           "Fingerabdruck des Zertifikats:\n\n" + fp[:47] + "\n" + fp[48:] + "\n\n"
                           "Stimmt er mit dem Fingerabdruck überein, den installieren.sh am Ende angezeigt hat?\n"
                           "(Auf dem Pi jederzeit abrufbar: sudo openssl x509 -in ~/druckverwaltung-daten/tls/ca.crt "
                           "-noout -fingerprint -sha256)\n\nJa = vertrauen und verschlüsselt verbinden\n"
                           "Nein = abbrechen", parent=parent, icon="warning"):
        fernzugriff.zertifikat_speichern(pem)
        return f"https://{host}:{fernzugriff.HTTPS_PORT}"
    raise fernzugriff.Verbindungsfehler("Verbindung abgebrochen – das Zertifikat wurde nicht bestätigt.")


class AusgabeDialog(Dialog):
    def __init__(self, parent, db, a=None):
        super().__init__(parent, "Ausgabe bearbeiten" if a else "Neue Ausgabe")
        self.db, self.a = db, dict(a) if a else None
        a = self.a or {}
        ku = db.einstellungen().get("ku") == "1"
        self.feld("datum", "Datum (bezahlt am) *", datum_de(a.get("datum")) if a else dt.date.today().strftime("%d.%m.%Y"), 14)
        self.feld("betrag", "Betrag brutto (€) *", zahl_de(a["betrag"]) if a else "", 14)
        self.feld("lieferant", "Gekauft bei *", a.get("lieferant", ""), 40, hinweis="z. B. Bambu Lab Store")
        self.feld("beschreibung", "Was", a.get("beschreibung", "") or "", 40, hinweis="z. B. 4 Spulen PLA")
        self.feld("kategorie", "Kategorie *", a.get("kategorie", "Material / Filament"), 38, werte=db.kategorien()).configure(state="readonly")
        self.feld("belegnr", "Beleg-/Rechnungsnummer", a.get("belegnr", "") or "", 20)
        self.feld("zahlungsart", "Zahlungsart", a.get("zahlungsart") or "Überweisung", 20, werte=kern.ZAHLUNGSARTEN).configure(state="readonly")
        if not ku:
            self.feld("vorsteuer", "darin enthaltene USt (€)", zahl_de(a.get("vorsteuer", 0)), 14, hinweis="laut Beleg")
        self.datei = tk.StringVar(value="")
        ttk.Label(self.inhalt, text="Beleg").grid(row=self.zeile, column=0, sticky="w", pady=3)
        zeile = ttk.Frame(self.inhalt)
        zeile.grid(row=self.zeile, column=1, columnspan=2, sticky="w")
        self.beleg_info = ttk.Label(zeile, text="hinterlegt" if a.get("beleg_datei") else "noch kein Beleg", foreground="#6B7B83")
        self.beleg_info.pack(side="left", padx=(0, 8))
        ttk.Button(zeile, text="Datei wählen …", command=self._datei).pack(side="left")
        self.zeile += 1
        if not db.kann("schreiben"):
            for v in self.inhalt.winfo_children():
                try:
                    v.configure(state="disabled")
                except tk.TclError:
                    pass
            f = ttk.Frame(self.inhalt)
            f.grid(row=self.zeile + 1, column=0, columnspan=3, sticky="e", pady=(12, 0))
            ttk.Button(f, text="Schließen", command=self.destroy).pack(side="right")
        else:
            self.knoepfe()

    def _datei(self):
        p = filedialog.askopenfilename(parent=self, title="Beleg wählen",
                                       filetypes=[("Belege und E-Rechnungen", "*.pdf *.jpg *.jpeg *.png *.heic *.xml"),
                                                  ("E-Rechnung (XML)", "*.xml"), ("Alle Dateien", "*.*")])
        if not p:
            return
        name = p.replace("\\", "/").split("/")[-1]
        if p.lower().endswith(".xml"):
            # E-Rechnung lesen und die Felder ausfüllen (bei einer bestehenden Ausgabe nur leere Felder)
            try:
                with open(p, "rb") as f:
                    x = kern.xrechnung_lesen(f.read())
            except (OSError, ValueError) as ex:
                return fehler(self, ex)
            def setze(k, w):
                if k in self.felder and w not in (None, "") and (not self.a or not self.felder[k].get().strip()):
                    self.felder[k].set(w)
            setze("datum", datum_de(x["datum"]) if x.get("datum") else "")
            setze("betrag", zahl_de(x["betrag"]))
            setze("lieferant", x["lieferant"])
            setze("beschreibung", kern.xrechnung_beschreibung(x))
            setze("belegnr", x["nr"])
            if x.get("steuer") is not None:
                setze("vorsteuer", zahl_de(x["steuer"]))
            messagebox.showinfo("E-Rechnung erkannt",
                                f"{x['lieferant']}\n{x['art']} {x['nr']} vom {datum_de(x['datum']) if x.get('datum') else '–'}\n"
                                f"Betrag: {euro(x['betrag'])}" + (f", fällig {datum_de(x['faellig'])}" if x.get("faellig") else "")
                                + "\n\nDie Felder sind ausgefüllt. Bitte prüfen und als Datum den Tag eintragen, an dem du bezahlt hast.",
                                parent=self)
        self.datei.set(p)
        self.beleg_info.configure(text="ausgewählt: " + name)

    def pruefe(self):
        w = self.werte()
        d = dict(datum=datum_iso(w["datum"]), betrag=zahl(w["betrag"]), lieferant=w["lieferant"], beschreibung=w["beschreibung"],
                 kategorie=w["kategorie"], belegnr=w["belegnr"], zahlungsart=w["zahlungsart"], vorsteuer=zahl(w.get("vorsteuer", "0"), 0))
        aid = self.db.speichere_ausgabe(d, self.a["id"] if self.a else None)
        if self.datei.get():
            try:
                self.db.beleg_hochladen(aid, self.datei.get())
            except ValueError as ex:
                raise ValueError(f"Die Ausgabe ist gespeichert, aber der Beleg nicht: {ex}")
        return aid


class ZahlungsDialog(Dialog):
    def __init__(self, parent, db, r, erstattung=False):
        super().__init__(parent, f"Erstattung zu {r['nr']}" if erstattung else f"Zahlung zu Rechnung {r['nr']}")
        self.db, self.r, self.erstattung = db, r, erstattung
        vorschlag = r["bezahlt"] if erstattung else max(0, r["offen_betrag"])
        self.feld("datum", "Erstattet am" if erstattung else "Eingegangen am", dt.date.today().strftime("%d.%m.%Y"), 14)
        self.feld("betrag", "Betrag (€)", zahl_de(vorschlag), 14,
                  hinweis=f"bisher bezahlt {euro(r['bezahlt'])}" if erstattung else
                  f"offen {euro(r['offen_betrag'])}" + (f" + Mahngebühren {euro(r['mahngebuehren'])}" if r.get("mahngebuehren") else ""))
        self.feld("art", "Zahlungsart", "Überweisung", 18, werte=kern.ZAHLUNGSARTEN).configure(state="readonly")
        self.feld("notiz", "Notiz", "", 40, hinweis="z. B. Teilzahlung")
        if not erstattung:
            ttk.Label(self.inhalt, text="Ist der offene Betrag erreicht, wird die Rechnung automatisch „Bezahlt“; sonst bleibt sie offen.\n"
                                        "Barzahlungen bitte als „Bar“ erfassen (Kassenbericht in der Übersicht).",
                      style="Info.TLabel").grid(row=self.zeile, column=0, columnspan=3, sticky="w", pady=(6, 0))
            self.zeile += 1
        self.knoepfe()

    def pruefe(self):
        w = self.werte()
        betrag = zahl(w["betrag"])
        if self.erstattung:
            betrag = -abs(betrag)
        return self.db.zahlung_erfassen(self.r["id"], dict(datum=datum_iso(w["datum"]), betrag=betrag, art=w["art"], notiz=w["notiz"]))


class MaterialkaufDialog(Dialog):
    def __init__(self, parent, db, m):
        super().__init__(parent, f"{m['bezeichnung']} {m['farbe'] or ''} gekauft".strip())
        self.db, self.m = db, m
        self.ku = db.einstellungen().get("ku") == "1"
        self.feld("anzahl", "Anzahl Spulen *", "1", 10)
        self.feld("betrag", "Bezahlt gesamt, brutto (€) *", "", 12)
        self.feld("datum", "Datum (bezahlt am)", dt.date.today().strftime("%d.%m.%Y"), 12)
        self.feld("zahlungsart", "Zahlungsart", "Überweisung", 18, werte=kern.ZAHLUNGSARTEN).configure(state="readonly")
        self.feld("lieferant", "Gekauft bei", m["hersteller"] or "", 34)
        self.feld("belegnr", "Beleg-/Rechnungsnummer", "", 20)
        if not self.ku:
            self.feld("vorsteuer", "darin enthaltene USt (€)", "0,00", 12)
        self.preis = tk.BooleanVar(value=True)
        ttk.Checkbutton(self.inhalt, text="Spulenpreis aktualisieren (Betrag ÷ Anzahl)", variable=self.preis).grid(
            row=self.zeile, column=0, columnspan=3, sticky="w", pady=(6, 0))
        self.zeile += 1
        self.datei = tk.StringVar(value="")
        ttk.Label(self.inhalt, text="Beleg").grid(row=self.zeile, column=0, sticky="w", pady=3)
        z = ttk.Frame(self.inhalt)
        z.grid(row=self.zeile, column=1, columnspan=2, sticky="w")
        self.info = ttk.Label(z, text="optional", foreground="#6B7B83")
        self.info.pack(side="left", padx=(0, 8))
        ttk.Button(z, text="Datei wählen …", command=self._datei).pack(side="left")
        self.zeile += 1
        ttk.Label(self.inhalt, text="Erhöht den Bestand und legt die Ausgabe (Kategorie Material / Filament) automatisch an.",
                  style="Info.TLabel").grid(row=self.zeile, column=0, columnspan=3, sticky="w", pady=(6, 0))
        self.zeile += 1
        self.knoepfe()

    def _datei(self):
        p = filedialog.askopenfilename(parent=self, title="Beleg wählen",
                                       filetypes=[("Belege", "*.pdf *.jpg *.jpeg *.png *.heic"), ("Alle Dateien", "*.*")])
        if p:
            self.datei.set(p)
            self.info.configure(text=p.replace("\\", "/").split("/")[-1])

    def pruefe(self):
        w = self.werte()
        aid = self.db.materialkauf(self.m["id"], dict(anzahl=zahl(w["anzahl"]), betrag=zahl(w["betrag"]), datum=datum_iso(w["datum"]),
                                                       zahlungsart=w["zahlungsart"], lieferant=w["lieferant"], belegnr=w["belegnr"],
                                                       vorsteuer=0 if self.ku else zahl(w.get("vorsteuer"), 0),
                                                       preis_uebernehmen=self.preis.get()))
        if self.datei.get():
            try:
                self.db.beleg_hochladen(aid, self.datei.get())
            except ValueError as ex:
                raise ValueError(f"Kauf und Ausgabe sind gespeichert, aber der Beleg nicht: {ex}")
        return aid


class VerbrauchDialog(Dialog):
    def __init__(self, parent, db, m):
        super().__init__(parent, f"Verbrauch buchen: {m['bezeichnung']} {m['farbe'] or ''}".strip())
        self.db, self.m = db, m
        self.feld("gramm", "Menge (g) *", "", 10, hinweis="Gewicht laut Bambu Studio")
        self.feld("grund", "Grund", kern.VERBRAUCH_GRUENDE[0], 22, werte=kern.VERBRAUCH_GRUENDE).configure(state="readonly")
        self.feld("datum", "Datum", dt.date.today().strftime("%d.%m.%Y"), 12)
        self.feld("notiz", "Notiz", "", 40, hinweis="z. B. Warping bei Teil X")
        self.knoepfe("Buchen")

    def pruefe(self):
        w = self.werte()
        return self.db.materialbuchung(self.m["id"], dict(gramm=zahl(w["gramm"]), grund=w["grund"], datum=datum_iso(w["datum"]),
                                                           notiz=w["notiz"])) or True


class BuchungenFenster(tk.Toplevel):
    def __init__(self, parent, db, m):
        super().__init__(parent)
        self.title(f"Buchungen: {m['matnr']} {m['bezeichnung']} {m['farbe'] or ''}")
        self.transient(parent)
        self.geometry(passende_groesse(self, 700, 380))
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        rahmen, tv = baum(f, [("datum", "Datum", 90, "center"), ("grund", "Grund", 170, "w"), ("g", "Gramm", 90, "e"),
                              ("notiz", "Notiz", 220, "w"), ("wer", "erfasst von", 110, "w")], 12)
        rahmen.pack(fill="both", expand=True)
        for b in db.materialbuchungen(m["id"]):
            tv.insert("", "end", iid=str(b["id"]), values=(datum_de(b["datum"]), b["grund"],
                                                           ("−" if b["gramm"] > 0 else "+") + zahl_de(abs(b["gramm"]), 0),
                                                           b["notiz"] or "", b["erfasst_von"] or ""))
        ttk.Label(f, text="Verbrauch aus Rechnungen wird automatisch gezählt und erscheint hier nicht.", style="Info.TLabel").pack(anchor="w", pady=(8, 0))
        ttk.Button(f, text="Schließen", command=self.destroy).pack(anchor="e", pady=(8, 0))
        self.bind("<Escape>", lambda e: self.destroy())


class NeuBeginnenDialog(Dialog):
    MAT = {"Materialbestand behalten (angezeigter Bestand wird Startbestand)": "behalten",
           "Materialbestand auf 0 setzen": "null"}

    def __init__(self, parent):
        super().__init__(parent, "Testphase beenden – neu beginnen")
        w = self.feld("material", "Material", next(iter(self.MAT)), 52, werte=list(self.MAT))
        w.configure(state="readonly")
        self.feld("wort", "Zur Sicherheit eintippen", "", 52, hinweis="NEU BEGINNEN")
        self.feld("passwort", "Dein Passwort", "", 52).configure(show="•")
        self.knoepfe("Endgültig neu beginnen")

    def pruefe(self):
        w = self.werte()
        if w["wort"].upper() != "NEU BEGINNEN":
            raise ValueError("Bitte genau NEU BEGINNEN eintippen.")
        if not self.felder["passwort"].get():
            raise ValueError("Bitte dein Passwort eingeben.")
        return {"bestaetigung": w["wort"], "passwort": self.felder["passwort"].get(), "material": self.MAT[w["material"]]}


class SpulenWahl(Dialog):
    def __init__(self, parent, spulen):
        super().__init__(parent, "Welche Spule?")
        self.spulen = spulen
        self.feld("spule", "Spule im AMS", next(iter(spulen)), 52, werte=list(spulen)).configure(state="readonly")
        self.knoepfe("Übernehmen")

    def pruefe(self):
        return self.spulen[self.felder["spule"].get()]


class PlattenWahl(Dialog):
    """Bambu-Studio-Datei mit mehreren Druckplatten: welche?"""

    def __init__(self, parent, platten):
        super().__init__(parent, "Welche Druckplatte?")
        self.namen = {f"Platte {p['nr']}: {(', '.join(p['objekte']) or '–')[:40]} · {zahl_de(p['gramm'], 1)} g · "
                      f"{kern.druckzeit_text(p['minuten'])} h": p for p in platten}
        self.feld("platte", "Druckplatte", next(iter(self.namen)), 60, werte=list(self.namen)).configure(state="readonly")
        self.knoepfe("Übernehmen")

    def pruefe(self):
        return self.namen[self.felder["platte"].get()]


class VersandDialog(Dialog):
    """Versand einer Rechnung mit DHL, Hermes oder DPD: Adresse Feld für Feld kopieren und beim Paketdienst einfügen,
    den gekauften Paketschein einlesen (kommt aufs A4-Versandblatt), Sendungsnummer merken."""

    def __init__(self, parent, db, rid, darf=True):
        d = db.versand_daten(rid)
        super().__init__(parent, f"Versand – Rechnung {d['rechnung']}")
        self.db, self.rid, self.d, self.darf = db, rid, d, darf
        grau = "#6B7B83"

        # Paketdienst
        ttk.Label(self.inhalt, text="Paketdienst").grid(row=self.zeile, column=0, sticky="w", pady=3, padx=(0, 10))
        f = ttk.Frame(self.inhalt)
        f.grid(row=self.zeile, column=1, columnspan=2, sticky="w")
        self.dienst = tk.StringVar(value=d["dienst"])
        for x in d["dienste"]:
            ttk.Radiobutton(f, text=x["name"], value=x["name"], variable=self.dienst, command=self._dienst_wechsel,
                            state="normal" if darf else "disabled").pack(side="left", padx=(0, 12))
        self.zeile += 1

        # 1. Paketschein kaufen
        self._ueberschrift("1. Paketschein kaufen")
        f = ttk.Frame(self.inhalt)
        f.grid(row=self.zeile, column=0, columnspan=3, sticky="w", pady=(0, 4))
        self.link_knopf = ttk.Button(f, command=self._frankieren)
        self.link_knopf.pack(side="left")
        ttk.Label(f, text="  Feld für Feld kopieren und beim Paketdienst einfügen.", foreground=grau).pack(side="left")
        self.zeile += 1
        for key, label in [("name", "Name / Firma"), ("zusatz", "Adresszusatz (z. Hd.)"), ("strasse", "Straße"),
                           ("hausnr", "Hausnummer"), ("plz", "PLZ"), ("ort", "Ort")]:
            self.feld(key, label, d.get(key) or "", 40, nur_lesen=True)
            ttk.Button(self.inhalt, text="Kopieren", command=lambda k=key: self._kopieren(k),
                       state="normal" if d.get(key) else "disabled").grid(row=self.zeile - 1, column=2, padx=(8, 0))
        hinweis = f"Gedrucktes Gewicht laut Rechnung: {zahl_de(d['gramm'], 0)} g – plus Verpackung." if d["gramm"] else ""
        if not d["hausnr"]:
            hinweis += ("\n" if hinweis else "") + "Hausnummer nicht erkannt – bitte die Straße beim Kunden prüfen."
        if hinweis:
            ttk.Label(self.inhalt, text=hinweis, foreground=grau).grid(row=self.zeile, column=0, columnspan=3, sticky="w", pady=(4, 0))
            self.zeile += 1

        # 2. Paketschein einlesen
        self._ueberschrift("2. Paketschein aufs Versandblatt (optional)")
        ttk.Label(self.inhalt, text="Den gekauften Paketschein (PDF) einlesen – er kommt auf die Etikett-Hälfte des A4-Blatts.\n"
                                    "Ohne Einlesen bleibt dort Platz zum Aufkleben.", foreground=grau,
                  justify="left").grid(row=self.zeile, column=0, columnspan=3, sticky="w")
        self.zeile += 1
        self.ausschnitte = {t: k for k, t in d["ausschnitte"]}
        self.ausschnitt = self.feld("ausschnitt", "Teil der Seite", dict(d["ausschnitte"]).get(d["ausschnitt"], ""), 40,
                                    werte=list(self.ausschnitte))
        self.ausschnitt.configure(state="readonly" if darf else "disabled")
        f = ttk.Frame(self.inhalt)
        f.grid(row=self.zeile, column=1, columnspan=2, sticky="w", pady=(2, 0))
        self.status = tk.StringVar()
        ttk.Label(f, textvariable=self.status).pack(side="left")
        self.k_wahl = ttk.Button(f, text="Paketschein (PDF) wählen …", command=self._einlesen)
        self.k_weg = ttk.Button(f, text="Entfernen", command=self._entfernen)
        self.zeile += 1

        # 3. Sendungsnummer
        self._ueberschrift("3. Sendungsnummer")
        self.feld("nr", "Sendungsnummer", d["sendungsnummer"], 40, nur_lesen=not darf)
        f = ttk.Frame(self.inhalt)
        f.grid(row=self.zeile - 1, column=2, sticky="w", padx=(8, 0))
        if darf:
            ttk.Button(f, text="Speichern", command=self._nr_speichern).pack(side="left")
        self.k_verfolgen = ttk.Button(self.inhalt, text="Sendung verfolgen", command=self._verfolgen)
        self.k_verfolgen.grid(row=self.zeile, column=1, sticky="w", pady=(2, 0))
        self.zeile += 1

        k = ttk.Frame(self.inhalt)
        k.grid(row=self.zeile + 1, column=0, columnspan=3, sticky="e", pady=(12, 0))
        ttk.Button(k, text="Fertig", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(k, text="Versandblatt (A4) öffnen", style="Akzent.TButton", command=self._etikett).pack(side="right")
        self._anzeigen()

    def _ueberschrift(self, text):
        ttk.Label(self.inhalt, text=text, font=("Segoe UI", 10, "bold")).grid(row=self.zeile, column=0, columnspan=3, sticky="w",
                                                                              pady=(10, 2))
        self.zeile += 1

    def _x(self):
        return next((x for x in self.d["dienste"] if x["name"] == self.d["dienst"]), self.d["dienste"][0])

    def _anzeigen(self):
        self.dienst.set(self.d["dienst"])
        self.link_knopf.configure(text=self._x()["frankieren_text"] + " ↗")
        self.felder["nr"].set(self.d["sendungsnummer"])
        self.k_wahl.pack_forget()
        self.k_weg.pack_forget()
        if self.d["etikett"]:
            self.status.set(f"✓ {self.d['dienst']}-Paketschein ist eingelesen.  ")
            if self.darf:
                self.k_wahl.configure(text="Anderen Schein einlesen …")
                self.k_wahl.pack(side="left")
                self.k_weg.pack(side="left", padx=(6, 0))
        else:
            self.status.set("" if self.darf else "Kein Paketschein eingelesen.")
            if self.darf:
                self.k_wahl.configure(text="Paketschein (PDF) wählen …")
                self.k_wahl.pack(side="left")
        if self.d["verfolgen"]:
            self.k_verfolgen.grid()
        else:
            self.k_verfolgen.grid_remove()

    def _neu(self):
        self.d.update(self.db.versand_daten(self.rid))
        self._anzeigen()

    def _dienst_wechsel(self):
        if self.dienst.get() == self.d["dienst"]:
            return
        if (self.d["etikett"] or self.d["sendungsnummer"]) and not messagebox.askyesno(
                f"Zu {self.dienst.get()} wechseln", f"Paketschein und Sendungsnummer von {self.d['dienst']} werden dabei entfernt. "
                                                    "Wechseln?", parent=self):
            self.dienst.set(self.d["dienst"])
            return
        try:
            self.db.versand_speichern(self.rid, self.dienst.get(), "")
            self._neu()
        except Exception as ex:
            self.dienst.set(self.d["dienst"])
            fehler(self, str(ex))

    def _frankieren(self):
        import webbrowser
        webbrowser.open(self._x()["frankieren"])

    def _verfolgen(self):
        import webbrowser
        if self.d["verfolgen"]:
            webbrowser.open(self.d["verfolgen"])

    def _kopieren(self, key):
        self.clipboard_clear()
        self.clipboard_append(self.felder[key].get())
        self.title(f"Kopiert: {self.felder[key].get()}")

    def _einlesen(self):
        from pathlib import Path
        start = Path.home() / "Downloads"
        pfad = filedialog.askopenfilename(parent=self, title=f"{self.d['dienst']}-Paketschein wählen",
                                          initialdir=str(start) if start.is_dir() else None,
                                          filetypes=[("Paketschein", "*.pdf *.png *.jpg *.jpeg"), ("Alle Dateien", "*.*")])
        if not pfad:
            return
        aus = self.ausschnitte.get(self.felder["ausschnitt"].get(), "auto")
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            self.db.versand_etikett_hochladen(self.rid, pfad, self.d["dienst"], aus)
            self._neu()
            if messagebox.askyesno("Paketschein eingelesen", "Der Paketschein ist eingelesen.\n\nVersandblatt (A4) jetzt öffnen und prüfen?",
                                   parent=self):
                self._etikett()
        except Exception as ex:
            fehler(self, f"Der Paketschein konnte nicht eingelesen werden:\n{ex}")
        finally:
            self.config(cursor="")

    def _entfernen(self):
        if not messagebox.askyesno("Paketschein entfernen", "Paketschein entfernen? Das Versandblatt hat danach wieder Platz "
                                                            "zum Aufkleben.", parent=self):
            return
        try:
            self.db.versand_etikett_entfernen(self.rid)
            self._neu()
        except Exception as ex:
            fehler(self, str(ex))

    def _nr_speichern(self):
        try:
            self.db.versand_speichern(self.rid, self.d["dienst"], self.felder["nr"].get())
            self._neu()
            self.title(f"Gespeichert: Sendungsnummer {self.d['sendungsnummer'] or '(leer)'}")
        except Exception as ex:
            fehler(self, str(ex))

    def _etikett(self):
        try:
            kern.oeffne_datei(self.db.dokument("versand", self.rid))
        except Exception as ex:
            fehler(self, f"Versandblatt konnte nicht erstellt werden:\n{ex}")


class UpdateFortschritt(Dialog):
    """Zeigt, wie weit der Pi mit dem hochgeladenen Update ist (fragt alle 3 Sekunden nach)."""

    def __init__(self, parent, db, version):
        super().__init__(parent, f"Update auf Version {version}")
        self.db, self.version = db, version
        import time
        self.start, self.fertig = time.time(), False
        self.text = tk.StringVar(value="Paket hochgeladen. Der Pi installiert es jetzt …")
        ttk.Label(self.inhalt, textvariable=self.text, wraplength=px(430), justify="left").grid(row=0, column=0, sticky="w")
        self.balken = ttk.Progressbar(self.inhalt, mode="indeterminate", length=430)
        self.balken.grid(row=1, column=0, sticky="we", pady=10)
        self.balken.start(12)
        self.knopf = ttk.Button(self.inhalt, text="Im Hintergrund weiterlaufen lassen", command=self.destroy)
        self.knopf.grid(row=2, column=0, sticky="e")
        self.after(3000, self._abfragen)

    def _abfragen(self):
        import time
        if not self.winfo_exists():
            return
        try:
            st = self.db.update_status()
        except Exception:
            st = {}
            self.text.set("Der Server startet gerade neu …")
        z = st.get("zustand")
        if st.get("meldung") and z in ("wartet", "laeuft"):
            self.text.set(st["meldung"])
        if z in ("ok", "fehler") and st.get("seit", 0) >= self.start - 5:
            self.balken.stop()
            self.balken.grid_remove()
            self.text.set(("✓ " if z == "ok" else "✗ ") + st.get("meldung", ""))
            self.knopf.configure(text="Schließen")
            return
        if z == "wartet" and time.time() - self.start > 90:
            self.text.set("Der Pi hat das Update noch nicht übernommen. Ist der Update-Dienst eingerichtet? Er kommt mit dem "
                          "ersten Update über Update.bat (ab Version 3.13) auf den Pi.")
        if time.time() - self.start > 20 * 60:
            self.balken.stop()
            self.text.set("Das Update dauert ungewöhnlich lange. Bitte später unter Einstellungen erneut nachsehen.")
            return
        self.after(3000, self._abfragen)


class MaterialWahl(Dialog):
    """Für die Schnellstart-Knöpfe: erst das Material wählen."""

    def __init__(self, parent, db, titel):
        super().__init__(parent, titel)
        self.liste = list(db.materialien())
        self.namen = {f"{m['matnr']} – {m['bezeichnung']}": m for m in self.liste}
        w = self.feld("m", "Welches Material?", next(iter(self.namen), ""), 40, werte=list(self.namen))
        w.configure(state="readonly")
        self.knoepfe("Weiter")

    def pruefe(self):
        m = self.namen.get(self.felder["m"].get())
        if not m:
            raise ValueError("Bitte ein Material wählen.")
        return m


class DruckerFenster(tk.Toplevel):
    """Bis zu 4 Bambu-Lab-Drucker für die Statusanzeige am Pi eintragen (nur Inhaber)."""
    ANZAHL = 4

    def __init__(self, parent, db):
        super().__init__(parent)
        self.db = db
        self.title("Drucker für die Statusanzeige")
        self.transient(parent)
        self.resizable(False, False)
        f = ttk.Frame(self, padding=14)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Bis zu 4 Bambu-Lab-Drucker (z. B. P1S, A1). Der Pi liest im Heimnetz nur den Status mit – Bambu Cloud,\n"
                          "Bambu Studio und Handy funktionieren weiter wie gewohnt. Die Angaben stehen am Drucker unter\n"
                          "Einstellungen → Netzwerk/WLAN (IP, Zugangscode) bzw. Geräteinfo (Seriennummer).",
                  style="Info.TLabel", justify="left").grid(row=0, column=0, columnspan=6, sticky="w", pady=(0, 10))
        for sp, text in enumerate(["", "Name", "IP-Adresse", "Seriennummer", "LAN-Zugangscode", "Verbindung"]):
            ttk.Label(f, text=text, font=("Segoe UI", 9, "bold")).grid(row=1, column=sp, sticky="w", padx=(0, 8))
        self.felder, self.status = [], []
        for i in range(self.ANZAHL):
            ttk.Label(f, text=f"{i + 1}.").grid(row=2 + i, column=0, sticky="w", pady=3)
            v = {k: tk.StringVar() for k in ("name", "ip", "seriennr", "code")}
            ttk.Entry(f, textvariable=v["name"], width=14).grid(row=2 + i, column=1, padx=(0, 8))
            ttk.Entry(f, textvariable=v["ip"], width=16).grid(row=2 + i, column=2, padx=(0, 8))
            ttk.Entry(f, textvariable=v["seriennr"], width=18).grid(row=2 + i, column=3, padx=(0, 8))
            ttk.Entry(f, textvariable=v["code"], width=14, show="•").grid(row=2 + i, column=4, padx=(0, 8))
            lb = ttk.Label(f, text="", width=30)
            lb.grid(row=2 + i, column=5, sticky="w")
            self.felder.append(v)
            self.status.append(lb)
        ttk.Label(f, text="Zugangscode leer lassen = gespeicherten Code behalten. Den Druckern in der FRITZ!Box am besten eine feste IP geben.",
                  style="Info.TLabel").grid(row=2 + self.ANZAHL, column=0, columnspan=6, sticky="w", pady=(8, 0))
        k = ttk.Frame(f)
        k.grid(row=3 + self.ANZAHL, column=0, columnspan=6, sticky="e", pady=(12, 0))
        ttk.Button(k, text="Schließen", command=self.destroy).pack(side="right", padx=(6, 0))
        ttk.Button(k, text="Speichern", style="Akzent.TButton", command=self.speichern).pack(side="right")
        ttk.Button(k, text="Status aktualisieren", command=self.status_laden).pack(side="right", padx=6)
        self.bind("<Escape>", lambda e: self.destroy())
        self.laden()

    def laden(self):
        try:
            liste = self.db.drucker_liste()
        except Exception as ex:
            self.destroy()
            return fehler(self.master, ex)
        self.liste = liste
        for i, v in enumerate(self.felder):
            d = liste[i] if i < len(liste) else {}
            v["name"].set(d.get("name", ""))
            v["ip"].set(d.get("ip", ""))
            v["seriennr"].set(d.get("seriennr", ""))
            v["code"].set("")
        self.status_laden()

    def status_laden(self):
        try:
            st = {d["name"]: d for d in self.db.drucker_status()}
        except Exception:
            st = {}
        for i, v in enumerate(self.felder):
            name, ip = v["name"].get().strip(), v["ip"].get().strip()
            gespeichert = i < len(self.liste) and self.liste[i].get("code_gesetzt")
            if not ip:
                text, farbe = "", "#6B7B83"
            elif name not in st:
                text, farbe = "noch nicht gespeichert", "#6B7B83"
            elif st[name].get("verbunden"):
                text, farbe = f"verbunden – {st[name].get('status_text', '')}", "#1E7B4D"
            else:
                text, farbe = st[name].get("fehler") or "nicht verbunden", "#B00020"
            if gespeichert and not v["code"].get():
                text = (text + "  (Code gespeichert)").strip()
            self.status[i].configure(text=text, foreground=farbe)

    def speichern(self):
        neu = [{k: v[k].get().strip() for k in ("name", "ip", "seriennr", "code")} for v in self.felder]
        try:
            self.liste = self.db.drucker_speichern(neu)
        except Exception as ex:
            return fehler(self, ex)
        for v in self.felder:
            v["code"].set("")
        for lb in self.status:
            lb.configure(text="verbinde …", foreground="#6B7B83")
        self.after(6000, self.status_laden)   # der Pi braucht ein paar Sekunden für die Verbindung


class BenutzerFenster(tk.Toplevel):
    """Benutzer verwalten (nur Inhaber)."""

    def __init__(self, parent, db):
        super().__init__(parent)
        self.db = db
        self.title("Benutzer verwalten")
        self.transient(parent)
        self.geometry(passende_groesse(self, 720, 420))
        f = ttk.Frame(self, padding=12)
        f.pack(fill="both", expand=True)
        leiste = ttk.Frame(f)
        leiste.pack(fill="x", pady=(0, 8))
        ttk.Button(leiste, text="+ Benutzer anlegen", style="Akzent.TButton", command=lambda: self.bearbeiten(None)).pack(side="left")
        ttk.Button(leiste, text="Bearbeiten", command=lambda: self.bearbeiten(auswahl(self.tv))).pack(side="left", padx=6)
        rahmen, self.tv = baum(f, [("name", "Benutzername", 130, "w"), ("anz", "Anzeigename", 200, "w"),
                                   ("rolle", "Rolle", 120, "center"), ("status", "Status", 90, "center")], 10)
        rahmen.pack(fill="both", expand=True)
        self.tv.bind("<Double-1>", lambda e: self.bearbeiten(auswahl(self.tv)))
        ttk.Label(f, text="Inhaber: alles · Mitarbeiter: Rechnungen, Kunden, Material, Ausgaben – keine Einstellungen, Stornos oder "
                          "Benutzer · Nur ansehen: alles lesen inkl. Übersicht und Protokoll (z. B. Steuerberatung).",
                  style="Info.TLabel", wraplength=px(680), justify="left").pack(anchor="w", pady=(8, 0))
        self.laden()
        self.grab_set()

    def laden(self):
        self.liste = self.db.benutzer_liste()
        self.tv.delete(*self.tv.get_children())
        for u in self.liste:
            self.tv.insert("", "end", iid=str(u["id"]), tags=() if u["aktiv"] else ("grau",),
                           values=(u["name"], u["anzeigename"] or "", u["rolle"], "aktiv" if u["aktiv"] else "gesperrt"))

    def bearbeiten(self, bid):
        u = next((x for x in self.liste if x["id"] == bid), None) if bid else None
        if BenutzerDialog(self, self.db, u).zeigen():
            self.laden()


class BenutzerDialog(Dialog):
    ROLLEN = ["Inhaber", "Mitarbeiter", "Nur ansehen"]

    def __init__(self, parent, db, u=None):
        super().__init__(parent, "Benutzer bearbeiten" if u else "Neuer Benutzer")
        self.db, self.u = db, u
        u = u or {}
        self.feld("name", "Benutzername *", u.get("name", ""), 28, hinweis="zum Anmelden, ohne Umlaute")
        self.feld("anzeigename", "Anzeigename", u.get("anzeigename", "") or "", 28,
                  hinweis="erscheint im Protokoll und als „Ihr Kontakt“ auf Belegen")
        self.feld("telefon", "Telefon", u.get("telefon", "") or "", 28, hinweis="optional – für „Ihr Kontakt“")
        self.feld("email", "E-Mail", u.get("email", "") or "", 28, hinweis="optional – für „Ihr Kontakt“")
        self.feld("rolle", "Rolle *", u.get("rolle", "Mitarbeiter"), 26, werte=self.ROLLEN).configure(state="readonly")
        self.feld("passwort", "Passwort" + ("" if self.u else " *"), "", 28,
                  hinweis="leer = unverändert" if self.u else "mind. 8 Zeichen").configure(show="•")
        self.aktiv = tk.BooleanVar(value=bool(u.get("aktiv", 1)))
        if self.u:
            ttk.Checkbutton(self.inhalt, text="Konto aktiv (aus = sofort auf allen Geräten gesperrt)", variable=self.aktiv).grid(
                row=self.zeile, column=0, columnspan=3, sticky="w", pady=(6, 0))
            self.zeile += 1
        self.knoepfe()

    def pruefe(self):
        w = self.werte()
        d = dict(name=w["name"], anzeigename=w["anzeigename"], rolle=w["rolle"], passwort=self.felder["passwort"].get(),
                 aktiv=self.aktiv.get(), telefon=w["telefon"], email=w["email"])
        return self.db.benutzer_speichern(d, self.u["id"] if self.u else None)


# ==========================================================================
# Rechnungs-Editor
# ==========================================================================
class RechnungsDialog(tk.Toplevel):
    """Editor für Rechnungen (art="rechnung") und Angebote (art="angebot")."""

    def __init__(self, parent, db, rid=None, art="rechnung"):
        super().__init__(parent)
        self.app = parent
        self.db, self.rid, self.art, self.gespeichert = db, rid, art, False
        ang = art == "angebot"
        self.wort = "Angebot" if ang else "Rechnung"
        r = (db.angebot(rid) if ang else db.rechnung(rid)) if rid else None
        self.r = r
        self.nur_lesen = bool(r and r["status"] != "Entwurf") or not db.kann("schreiben")
        self.title(f"{self.wort} {r['nr']}" if r else f"{'Neues' if ang else 'Neue'} {self.wort}")
        self.transient(parent.winfo_toplevel())
        details = bool(r and not ang and r["status"] != "Entwurf")
        self.geometry(passende_groesse(self, 1000, 780) if details else passende_groesse(self, 980, 600))
        self.minsize(min(px(820), self.winfo_screenwidth() - 40), min(px(480), self.winfo_screenheight() - 80))

        oben = ttk.Frame(self, padding=(14, 12, 14, 4))
        oben.pack(fill="x")
        if r:
            nr = r["nr"]
        else:
            nr = db.naechste_angebotsnr() if ang else db.naechste_rechnungsnr()
        self.nr = tk.StringVar(value=nr)
        self.datum = tk.StringVar(value=datum_de(r["datum"]) if r else dt.date.today().strftime("%d.%m.%Y"))
        self.ldatum = tk.StringVar(value=datum_de(r["gueltig_bis" if ang else "leistungsdatum"]) if r else "")
        self.kunden = {f"{k['kdnr']} – {k['name']}": k["id"] for k in db.kunden() if not k.get("anonymisiert") or (r and k["id"] == r["kunde_id"])}
        akt = next((n for n, i in self.kunden.items() if r and i == r["kunde_id"]), "")
        self.kunde = tk.StringVar(value=akt)

        ttk.Label(oben, text=f"{self.wort}s-Nr.").grid(row=0, column=0, sticky="w")
        e_nr = ttk.Entry(oben, textvariable=self.nr, width=14)
        e_nr.grid(row=0, column=1, sticky="w", padx=(6, 20))
        if r:
            e_nr.configure(state="readonly")
        ttk.Label(oben, text="Datum").grid(row=0, column=2, sticky="w")
        self.e_datum = ttk.Entry(oben, textvariable=self.datum, width=12)
        self.e_datum.grid(row=0, column=3, sticky="w", padx=(6, 20))
        ttk.Label(oben, text="Gültig bis" if ang else "Leistungsdatum").grid(row=0, column=4, sticky="w")
        self.e_ldatum = ttk.Entry(oben, textvariable=self.ldatum, width=12)
        self.e_ldatum.grid(row=0, column=5, sticky="w", padx=(6, 4))
        hinweis = f"(leer = {db.einstellungen().get('angebot_gueltig', '30')} Tage)" if ang else "(leer = wie Datum)"
        ttk.Label(oben, text=hinweis, foreground="#6B7B83").grid(row=0, column=6, sticky="w")
        ttk.Label(oben, text="Kunde").grid(row=1, column=0, sticky="w", pady=(8, 0))
        kb = self.kb = ttk.Combobox(oben, textvariable=self.kunde, values=list(self.kunden), width=50, state="readonly")
        kb.grid(row=1, column=1, columnspan=4, sticky="w", padx=(6, 0), pady=(8, 0))
        self.btn_neukunde = ttk.Button(oben, text="+ Neuer Kunde", command=self.neuer_kunde)
        self.btn_neukunde.grid(row=1, column=5, columnspan=2, sticky="w", padx=(6, 0), pady=(8, 0))

        mitte = ttk.Frame(self, padding=(14, 8))
        mitte.pack(fill="both", expand=True)
        leiste = ttk.Frame(mitte)
        leiste.pack(fill="x", pady=(0, 6))
        self.knoepfe = []
        for text, cmd in [("+ Position", self.pos_neu), ("Bearbeiten", self.pos_bearbeiten), ("Löschen", self.pos_loeschen),
                          ("▲", lambda: self.pos_schieben(-1)), ("▼", lambda: self.pos_schieben(1))]:
            b = ttk.Button(leiste, text=text, command=cmd, width=None if len(text) > 1 else 3)
            b.pack(side="left", padx=(0, 4))
            self.knoepfe.append(b)
        rahmen, self.tv = baum(mitte, [("pos", "Pos.", 45, "center"), ("beschr", "Beschreibung", 300, "w"),
                                       ("mat", "Material", 90, "center"), ("g", "g/Stück", 70, "e"),
                                       ("h", "h/Stück", 65, "e"), ("menge", "Menge", 60, "e"),
                                       ("preis", "Einzelpreis", 95, "e"), ("gesamt", "Gesamt", 95, "e")], 8 if details else 12)
        rahmen.pack(fill="both", expand=True)
        self.tv.bind("<Double-1>", lambda e: self.pos_bearbeiten())
        self.summe = ttk.Label(mitte, text="", font=("Segoe UI", 11, "bold"), foreground=TEAL)
        self.summe.pack(anchor="e", pady=(6, 0))

        ttk.Label(mitte, text=f"Zusatztext auf {'dem Angebot' if ang else 'der Rechnung'} (optional):").pack(anchor="w", pady=(6, 2))
        self.notiz = tk.Text(mitte, height=2, font=("Segoe UI", 10), wrap="word")
        self.notiz.pack(fill="x")
        if r and r["notiz"]:
            self.notiz.insert("1.0", r["notiz"])

        if details:
            self._details_bauen()

        unten = ttk.Frame(self, padding=(14, 4, 14, 12))
        unten.pack(fill="x")
        if r and not ang:
            wer = " · ".join(x for x in [r["erstellt_von"] and f"Angelegt von {r['erstellt_von']}",
                                          r["versendet_von"] and f"versendet von {r['versendet_von']}"] if x)
            if wer:
                ttk.Label(unten, text=wer + "   ", foreground="#6B7B83").pack(side="left")
        if self.nur_lesen:
            if r and r["status"] != "Entwurf":
                text = f"Status „{r['status']}“ – nicht mehr änderbar."
                if ang and r.get("rechnung_nr"):
                    text += f"  Daraus wurde Rechnung {r['rechnung_nr']}."
            else:
                text = "Nur ansehen – keine Änderungen möglich."
            ttk.Label(unten, text=text, foreground="#B00020").pack(side="left")
        ttk.Button(unten, text="Schließen" if self.nur_lesen else "Abbrechen", command=self.destroy).pack(side="right", padx=(6, 0))
        if not self.nur_lesen:
            ttk.Button(unten, text="Speichern", style="Akzent.TButton", command=self.speichern).pack(side="right")
            ttk.Button(unten, text="Speichern + PDF ansehen", command=lambda: self.speichern(pdf=True)).pack(side="right", padx=(0, 6))

        self.pos = []
        if rid:
            for p in (db.angebot_positionen(rid) if ang else db.positionen(rid)):
                self.pos.append(dict(beschreibung=p["beschreibung"], material_id=p["material_id"], gramm=p["gramm"],
                                     stunden=p["stunden"], menge=p["menge"], preis_manuell=p["preis_manuell"],
                                     lizenz=p["lizenz"] if "lizenz" in p.keys() else None, _preis=p["preis"]))
        if self.nur_lesen:
            for b in self.knoepfe + [self.btn_neukunde]:
                b.state(["disabled"])
            kb.configure(state="disabled")
            self.notiz.configure(state="disabled")
            self.e_datum.configure(state="readonly")
            self.e_ldatum.configure(state="readonly")
        self.aktualisieren()
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()

    # ---------- Zahlungen, Mahnungen, Storno (nur verschickte Rechnungen) ----------
    def _details_bauen(self):
        r = self.r
        unten = ttk.Frame(self, padding=(14, 0, 14, 0))
        unten.pack(fill="both", expand=False)
        links = ttk.LabelFrame(unten, text=" Zahlungen ", padding=8)
        links.pack(side="left", fill="both", expand=True, padx=(0, 8))
        rechts = ttk.LabelFrame(unten, text=" Mahnungen " if r["status"] != "Storniert" else f" Stornorechnung {r['storno_nr']} ", padding=8)
        rechts.pack(side="left", fill="both", expand=True)
        sch = self.db.kann("schreiben")

        rahmen, self.z_tv = baum(links, [("datum", "Datum", 85, "center"), ("art", "Art", 95, "w"), ("betrag", "Betrag", 90, "e"),
                                         ("notiz", "Notiz", 160, "w")], 4)
        rahmen.pack(fill="both", expand=True)
        for z in self.db.zahlungen(r["id"]):
            self.z_tv.insert("", "end", iid=str(z["id"]), tags=("rot",) if z["betrag"] < 0 else (),
                             values=(datum_de(z["datum"]), z["art"] + (" (Erstattung)" if z["betrag"] < 0 else ""),
                                     euro(z["betrag"]), z["notiz"] or ""))
        if r["status"] == "Storniert":
            info = f"bezahlt {euro(r['bezahlt'])}" + (" – an den Kunden zu erstatten" if r["bezahlt"] > 0.004 else "")
        else:
            info = f"Rechnung {euro(r['brutto'])} · bezahlt {euro(r['bezahlt'])} · offen {euro(max(0, r['offen_betrag']))}" + \
                   (f" (+ Mahngebühren {euro(r['mahngebuehren'])})" if r.get("mahngebuehren") else "")
        ttk.Label(links, text=info, style="Info.TLabel").pack(anchor="w", pady=(6, 4))
        lz = ttk.Frame(links)
        lz.pack(fill="x")
        if sch and r["status"] != "Storniert" and r["offen_betrag"] > 0.004:
            ttk.Button(lz, text="+ Zahlung erfassen …", style="Akzent.TButton", command=lambda: self._zahlung(False)).pack(side="left")
        if sch and r["status"] == "Storniert" and r["bezahlt"] > 0.004:
            ttk.Button(lz, text="Erstattung erfassen …", command=lambda: self._zahlung(True)).pack(side="left")
        if self.db.kann("zahlung_loeschen"):
            ttk.Button(lz, text="Zahlung löschen", command=self._zahlung_loeschen).pack(side="left", padx=6)

        if r["status"] == "Storniert":
            ttk.Label(rechts, text=f"Storniert am {datum_de(r['storno_am'])}" + (f" von {r['storno_von']}" if r["storno_von"] else "")
                      + (f"\nGrund: {r['storno_grund']}" if r["storno_grund"] else ""), wraplength=px(420), justify="left").pack(anchor="w")
            lr = ttk.Frame(rechts)
            lr.pack(anchor="w", pady=(10, 0))
            ttk.Button(lr, text="Stornorechnung PDF", command=lambda: self._oeffnen("storno", r["id"])).pack(side="left")
            if sch:
                ttk.Button(lr, text="✉ Stornorechnung senden", style="Akzent.TButton",
                           command=lambda: self.app.beleg_senden("storno", r["id"], self)).pack(side="left", padx=6)
            return
        rahmen, self.m_tv = baum(rechts, [("stufe", "Stufe", 130, "w"), ("datum", "Datum", 85, "center"), ("frist", "Frist", 85, "center"),
                                          ("geb", "Gebühr", 65, "e"), ("vers", "Versendet", 85, "center")], 4)
        rahmen.pack(fill="both", expand=True)
        for m in self.db.mahnungen(r["id"]):
            self.m_tv.insert("", "end", iid=str(m["id"]), tags=() if m["versendet_am"] else ("rot",),
                             values=(kern.MAHNSTUFEN[m["stufe"]], datum_de(m["datum"]), datum_de(m["frist"]),
                                     euro(m["gebuehr"]) if m["gebuehr"] else "", datum_de(m["versendet_am"]) or "noch nicht"))
        lm = ttk.Frame(rechts)
        lm.pack(fill="x", pady=(6, 0))
        stufe = (r.get("mahnstufe") or 0) + 1
        if sch and r["status"] == "Versendet" and r["faellig"] < dt.date.today().isoformat() and stufe <= 3 and r["offen_betrag"] > 0.004:
            ttk.Button(lm, text=f"{kern.MAHNSTUFEN[stufe]} erstellen …", style="Akzent.TButton", command=self._mahnen).pack(side="left")
        ttk.Button(lm, text="PDF", command=lambda: self._mahnung_aktion(False)).pack(side="left", padx=6)
        if sch:
            ttk.Button(lm, text="✉ Senden", command=lambda: self._mahnung_aktion(True)).pack(side="left")
        if stufe > 3 and r["status"] == "Versendet":
            ttk.Label(rechts, text="Alle Mahnstufen ausgeschöpft – nächster Schritt: gerichtlicher Mahnbescheid (online-mahnantrag.de).",
                      style="Info.TLabel", wraplength=px(420)).pack(anchor="w", pady=(6, 0))

    def _neu_oeffnen(self):
        self.destroy()
        self.app.alles_laden()
        self.app.after(50, lambda: self.app.beleg_oeffnen("rechnung", self.r["id"]))

    def _zahlung(self, erstattung):
        try:
            if ZahlungsDialog(self, self.db, self.r, erstattung).zeigen():
                self._neu_oeffnen()
        except Exception as ex:
            fehler(self, ex)

    def _zahlung_loeschen(self):
        zid = auswahl(self.z_tv)
        if zid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst eine Zahlung anklicken.", parent=self)
        if messagebox.askyesno("Zahlung löschen", "Diese Zahlung löschen? Der offene Betrag wird neu berechnet (wird protokolliert).", parent=self):
            try:
                self.db.zahlung_loeschen(zid)
            except Exception as ex:
                return fehler(self, ex)
            self._neu_oeffnen()

    def _mahnen(self):
        r = self.r
        stufe = (r.get("mahnstufe") or 0) + 1
        geb = zahl(self.db.einstellungen().get("mahngebuehr", "0"), 0) if stufe >= 2 else 0
        if not messagebox.askyesno(kern.MAHNSTUFEN[stufe], f"{kern.MAHNSTUFEN[stufe]} für Rechnung {r['nr']} erstellen?\n\n"
                                   f"Offen: {euro(r['offen_betrag'])}" + (f"\nMahngebühr: {euro(geb)}" if geb else "") +
                                   "\n\nDanach kannst du sie gleich per Outlook senden.", parent=self):
            return
        try:
            mid = self.db.mahnung_erstellen(r["id"])
        except Exception as ex:
            return fehler(self, ex)
        self.app.beleg_senden("mahnung", mid, self)
        self._neu_oeffnen()

    def _mahnung_aktion(self, senden):
        mid = auswahl(self.m_tv)
        if mid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst eine Mahnung anklicken.", parent=self)
        if senden:
            self.app.beleg_senden("mahnung", mid, self)
            self._neu_oeffnen()
        else:
            self._oeffnen("mahnung", mid)

    def _oeffnen(self, art, bid):
        try:
            kern.oeffne_datei(self.db.dokument(art, bid))
        except Exception as ex:
            fehler(self, ex)

    # ---------- Positionen ----------
    def preis(self, p):
        if self.nur_lesen and "_preis" in p:
            return p["_preis"]
        if p.get("preis_manuell") is not None:
            return p["preis_manuell"]
        return self.db.kalkuliere(p.get("material_id"), p.get("gramm") or 0, p.get("stunden") or 0)

    def aktualisieren(self, markieren=None):
        self.tv.delete(*self.tv.get_children())
        netto = 0.0
        for i, p in enumerate(self.pos):
            m = self.db.material(p.get("material_id"))
            ep = self.preis(p)
            ges = round(ep * p["menge"], 2)
            netto += ges
            menge = zahl_de(p["menge"], 0) if float(p["menge"]).is_integer() else zahl_de(p["menge"])
            self.tv.insert("", "end", iid=str(i), values=(
                i + 1, p["beschreibung"] + ("  ©" if p.get("lizenz") else ""), m["matnr"] if m else "", zahl_de(p["gramm"], 1) if p.get("gramm") else "",
                zahl_de(p["stunden"]) if p.get("stunden") else "", menge,
                euro(ep) + (" ✎" if p.get("preis_manuell") is not None else ""), euro(ges)))
        if markieren is not None and 0 <= markieren < len(self.pos):
            self.tv.selection_set(str(markieren))
        e = self.db.einstellungen()
        if self.r and self.nur_lesen:
            ku, satz = self.r["ku"], self.r["ust_satz"]
        else:
            ku, satz = e["ku"] == "1", zahl(e["ust_satz"])
        if ku:
            self.summe.configure(text=f"Gesamtbetrag: {euro(netto)}   (Kleinunternehmer, ohne USt)")
        else:
            ust = round(netto * satz / 100, 2)
            self.summe.configure(text=f"Netto {euro(netto)}  +  USt {zahl_de(satz, 0)} % {euro(ust)}  =  {euro(netto + ust)}")

    def neuer_kunde(self):
        d = KundenDialog(self, self.db).zeigen()
        if d:
            try:
                kid = self.db.speichere_kunde(d)
            except ValueError as ex:
                return fehler(self, ex)
            self.kunden = {f"{k['kdnr']} – {k['name']}": k["id"] for k in self.db.kunden() if not k.get("anonymisiert")}
            name = next(n for n, i in self.kunden.items() if i == kid)
            self.kb.configure(values=list(self.kunden))
            self.kunde.set(name)

    def pos_neu(self):
        d = PositionsDialog(self, self.db).zeigen()
        if d:
            self.pos.append(d)
            self.aktualisieren(len(self.pos) - 1)

    def pos_bearbeiten(self):
        i = auswahl(self.tv)
        if i is None:
            return
        if self.nur_lesen:
            # Verschickte Rechnungen sind gesperrt – Modell / Lizenz trotzdem anzeigen
            liz = self.pos[i].get("lizenz")
            return messagebox.showinfo("Modell / Lizenz", liz or "Zu dieser Position ist kein Modell / keine Lizenz eingetragen.",
                                       parent=self)
        d = PositionsDialog(self, self.db, self.pos[i]).zeigen()
        if d:
            self.pos[i] = d
            self.aktualisieren(i)

    def pos_loeschen(self):
        i = auswahl(self.tv)
        if i is not None:
            del self.pos[i]
            self.aktualisieren(min(i, len(self.pos) - 1))

    def pos_schieben(self, richtung):
        i = auswahl(self.tv)
        if i is None:
            return
        j = i + richtung
        if 0 <= j < len(self.pos):
            self.pos[i], self.pos[j] = self.pos[j], self.pos[i]
            self.aktualisieren(j)

    def speichern(self, pdf=False):
        try:
            kopf = dict(nr=self.nr.get().strip(), datum=datum_iso(self.datum.get()),
                        kunde_id=self.kunden.get(self.kunde.get()), notiz=self.notiz.get("1.0", "end").strip())
            kopf["gueltig_bis" if self.art == "angebot" else "leistungsdatum"] = datum_iso(self.ldatum.get())
            if not kopf["datum"]:
                raise ValueError("Bitte ein Datum eingeben.")
            if not kopf["nr"]:
                raise ValueError("Bitte eine Nummer eingeben.")
            pos = [{k: v for k, v in p.items() if not k.startswith("_")} for p in self.pos]
            if self.art == "angebot":
                self.rid = self.db.speichere_angebot(kopf, pos, self.rid)
            else:
                self.rid = self.db.speichere_rechnung(kopf, pos, self.rid)
            self.gespeichert = True
            if pdf:
                kern.oeffne_datei(self.db.dokument(self.art, self.rid))
        except Exception as ex:
            return fehler(self, ex)
        self.destroy()


# ==========================================================================
# Hauptfenster
# ==========================================================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        global FAKTOR
        try:
            FAKTOR = max(1.0, min(3.0, self.winfo_fpixels("1i") / 96.0))
        except Exception:
            FAKTOR = 1.0
        self.title(f"3D-Druck-Verwaltung {VERSION}")
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.minsize(min(px(960), sw - 40), min(px(560), sh - 80))
        if px(1180) > sw * 0.92 or px(700) > sh * 0.85:
            try:
                self.state("zoomed")       # kleiner Bildschirm / hohe Skalierung: maximiert starten
            except tk.TclError:
                self.geometry(f"{sw - 40}x{sh - 100}+10+10")
        else:
            self.geometry(f"{px(1180)}x{px(700)}")
        self._stil()
        self.db = self._verbinden()
        if self.db is None:
            self.destroy()
            return
        self._titel()
        try:
            from pathlib import Path
            self.iconbitmap(str(Path(__file__).with_name("app.ico")))
        except Exception:
            pass
        self.report_callback_exception = self._unerwartet

        kopf = tk.Frame(self, bg=TEAL, height=46)
        kopf.pack(fill="x")
        tk.Label(kopf, text="3D-Druck-Verwaltung", bg=TEAL, fg="white", font=("Segoe UI", 15, "bold")).pack(side="left", padx=14, pady=8)
        self.kopf_info = tk.Label(kopf, text="", bg=TEAL, fg="#D7E6EA", font=("Segoe UI", 10))
        self.kopf_info.pack(side="right", padx=14)

        self.warnung = tk.Label(self, text="", bg="#FDECEA", fg="#8A1C12", font=("Segoe UI", 10, "bold"), anchor="w", padx=14, pady=6,
                                justify="left")
        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=8)
        self.after(1500, self._systemstatus)
        self._tabs_bauen()
        self.nb.bind("<<NotebookTabChanged>>", lambda e: self.alles_laden())
        self.alles_laden()
        self.protocol("WM_DELETE_WINDOW", self.beenden)

        self.after(30000, self._auto_aktualisieren)
        if isinstance(self.db, fernzugriff.RemoteDB):
            self.after(2500, self._update_pruefen)
        if not self.db.einstellungen().get("firma") and self.kann("einstellungen"):
            self.nb.select(self.tab_einst)
            self.after(300, lambda: messagebox.showinfo(
                "Willkommen", "Willkommen!\n\nBitte trage zuerst unter „Einstellungen“ deine Firmendaten, "
                              "Steuernummer und Bankverbindung ein und klicke auf „Speichern“.", parent=self))

    # ---------- Stil ----------
    def _stil(self):
        s = ttk.Style(self)
        if "vista" in s.theme_names():
            s.theme_use("vista")
        elif "clam" in s.theme_names():
            s.theme_use("clam")
        s.configure("Treeview", rowheight=px(24), font=("Segoe UI", 10))
        s.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        s.configure("TNotebook.Tab", padding=(14, 6), font=("Segoe UI", 10))
        s.configure("Akzent.TButton", font=("Segoe UI", 10, "bold"))
        s.configure("Info.TLabel", foreground="#4A5A61", font=("Segoe UI", 10))

    # ---------- Verbindung zum Raspberry Pi ----------
    def _verbinden(self, zwingend_dialog=False):
        ez = fernzugriff.einzelplatz()
        if ez and not fernzugriff.einzelplatz_server_starten(ez):
            messagebox.showerror("Start nicht möglich",
                                 "Der Datenteil des Programms (Server) ließ sich auf diesem PC nicht starten.\n\n"
                                 f"Hinweise stehen in {ez.get('daten', '')}\\server.log. Setup.bat noch einmal ausführen hilft meist.",
                                 parent=self)
            return None
        v = None if zwingend_dialog else fernzugriff.lade_verbindung()
        while True:
            if v:
                db = fernzugriff.RemoteDB(v["server"], v["token"])
                try:
                    db.pruefen()
                    if db.server.startswith("http://") and not v.get("ohne_https") and not fernzugriff.ist_lokal(db.server):
                        db = self._auf_https_umstellen(db, v)
                    return db
                except fernzugriff.Anmeldefehler:
                    messagebox.showwarning("Anmeldung", "Die Anmeldung ist abgelaufen oder das Passwort wurde geändert.\n"
                                                        "Bitte neu anmelden.", parent=self)
                except fernzugriff.ZertifikatFehler:
                    messagebox.showinfo("Pi neu eingerichtet?", "Der Raspberry Pi hat ein neues Zertifikat (z. B. nach einer "
                                                               "Neuinstallation).\n\nBitte gleich neu anmelden – danach "
                                                               "fragt das Programm, ob es das neue Zertifikat holen soll.",
                                        parent=self)
                except fernzugriff.Verbindungsfehler as ex:
                    antwort = messagebox.askyesnocancel(
                        "Server nicht erreichbar", f"{ex}\n\nJa = erneut versuchen\nNein = andere Adresse eingeben\n"
                                                   "Abbrechen = Programm beenden", parent=self)
                    if antwort is None:
                        return None
                    if antwort:
                        continue
            vorgabe = f"http://127.0.0.1:{int(ez.get('port', 8080))}" if ez else "druckpi.local"
            d = VerbindungsDialog(self, (v or {}).get("server", vorgabe), (v or {}).get("benutzer", ""), einzelplatz=bool(ez)).zeigen()
            if not d:
                return None if not v else None
            fernzugriff.speichere_verbindung(*d)
            v = {"server": d[0], "token": d[1], "benutzer": d[2]}

    def _auf_https_umstellen(self, db, v):
        """Bestehende unverschlüsselte Verbindung (Version 2) auf HTTPS umstellen – Anmeldung bleibt gültig."""
        try:
            neu = verschluesselung_einrichten(self, db.server)
        except fernzugriff.Verbindungsfehler:
            neu = None
        if not neu:
            v["ohne_https"] = True     # nicht bei jedem Start erneut fragen
            fernzugriff.konfig_pfad().write_text(__import__("json").dumps(v, indent=1), encoding="utf-8")
            return db
        db2 = fernzugriff.RemoteDB(neu, db.token)
        try:
            db2.pruefen()
        except (fernzugriff.Verbindungsfehler, fernzugriff.Anmeldefehler) as ex:
            messagebox.showwarning("Verschlüsselung", f"Die verschlüsselte Verbindung klappt noch nicht:\n{ex}\n\n"
                                                      "Es wird vorerst unverschlüsselt weitergearbeitet.", parent=self)
            return db
        fernzugriff.speichere_verbindung(neu, db.token, v.get("benutzer", ""))
        return db2

    def _titel(self):
        i = self.db.ich()
        self.title(f"3D-Druck-Verwaltung {VERSION} – angemeldet: {i['anzeigename']} ({i['rolle']}) – {self.db.server.split('//', 1)[-1]}")

    def kann(self, was):
        return self.db.kann(was)

    def verbindung_aendern(self):
        db = self._verbinden(zwingend_dialog=True)
        if db:
            self.db = db
            self._titel()
            messagebox.showinfo("Neu anmelden", "Angemeldet als " + self.db.ich()["anzeigename"] +
                                ".\nDas Programm wird neu aufgebaut.", parent=self)
            for tab in self.nb.tabs():
                self.nb.forget(tab)
            self._tabs_bauen()
            self.alles_laden()

    def _systemstatus(self):
        """Warnung anzeigen, wenn die OneDrive-Sicherung fehlschlägt oder der Speicher knapp wird (nur Inhaber)."""
        try:
            w = self.db.systemstatus().get("warnungen", []) if self.kann("einstellungen") else []
        except Exception:
            w = []
        if w:
            self.warnung.configure(text="⚠  " + "\n⚠  ".join(w))
            if not self.warnung.winfo_ismapped():
                self.warnung.pack(fill="x", before=self.nb)
        elif self.warnung.winfo_ismapped():
            self.warnung.pack_forget()
        self.after(15 * 60 * 1000, self._systemstatus)

    def _auto_aktualisieren(self):
        # Änderungen vom iPad übernehmen – nur wenn gerade kein Fenster offen ist und sich auf dem Server etwas getan hat.
        # Dafür reicht EINE kleine Anfrage („stand“); alles neu geladen wird nur bei einer Änderung.
        try:
            if self.grab_current() is None and not any(isinstance(w, tk.Toplevel) for w in self.winfo_children()):
                try:
                    stand = self.db.stand()
                except (ValueError, AttributeError):
                    stand = None          # älterer Server ohne „stand“: wie bisher immer laden
                if stand is None or stand != getattr(self, "_stand", None):
                    self.alles_laden()
                    self._stand = stand
        except (fernzugriff.Verbindungsfehler, fernzugriff.Anmeldefehler):
            pass
        finally:
            self.after(30000, self._auto_aktualisieren)

    def _unerwartet(self, typ, wert, tb):
        if isinstance(wert, (fernzugriff.Verbindungsfehler, fernzugriff.Anmeldefehler)):
            messagebox.showerror("Verbindung", str(wert), parent=self)
            return
        text = "".join(traceback.format_exception(typ, wert, tb))
        try:
            (kern.daten_ordner() / "fehler.log").open("a", encoding="utf-8").write(f"\n--- {dt.datetime.now()}\n{text}")
        except Exception:
            pass
        messagebox.showerror("Unerwarteter Fehler", f"{wert}\n\nDetails stehen in fehler.log im Datenordner.", parent=self)

    def _tabs_bauen(self):
        self._tab_start()
        self._tab_rechnungen()
        self._tab_angebote()
        self._tab_kunden()
        self._tab_material()
        self._tab_ausgaben()
        self._tab_uebersicht()
        if self.kann("protokoll"):
            self._tab_protokoll()
        self._tab_einstellungen()

    KNOPF_RECHTE = {"+ Neue Rechnung": "schreiben", "✉ Per Outlook senden": "schreiben", "Zahlung erfassen …": "schreiben",
                    "Mahnen …": "schreiben", "Stornieren …": "storno", "Löschen": "schreiben", "+ Neuer Kunde": "schreiben",
                    "+ Neues Material": "schreiben", "Spulen gekauft …": "schreiben", "Verbrauch buchen …": "schreiben",
                    "Inventur …": "schreiben", "+ Ausgabe erfassen": "schreiben", "Beleg hinzufügen …": "schreiben",
                    "+ Neues Angebot": "schreiben", "✉ Angebot senden": "schreiben", "→ In Rechnung übernehmen": "schreiben",
                    "Abgelehnt": "schreiben", "Angebot löschen": "schreiben", "Datenauskunft (PDF)": "auskunft",
                    "Kundendaten löschen …": "anonymisieren"}

    def leiste(self, parent, knoepfe):
        f = ttk.Frame(parent)
        f.pack(fill="x", pady=(4, 8))
        for text, cmd, *akzent in knoepfe:
            if text in self.KNOPF_RECHTE and not self.kann(self.KNOPF_RECHTE[text]):
                continue
            if text == "|":
                ttk.Separator(f, orient="vertical").pack(side="left", fill="y", padx=6)
                continue
            ttk.Button(f, text=text, command=cmd, style="Akzent.TButton" if akzent else "TButton").pack(side="left", padx=(0, 4))
        return f

    # ---------- Startseite ----------
    def _tab_start(self):
        t = tk.Frame(self.nb, bg=ST["bg"], padx=14, pady=10)
        self.tab_start = t
        self.nb.add(t, text="  Start  ")
        self._s_geld = None          # Einnahmen (höchstens jede Minute neu)
        self._s_alle = False
        # Kopf: Begrüßung + Schnellstart
        kopf = tk.Frame(t, bg=ST["bg"])
        kopf.pack(fill="x", pady=(0, 10))
        links = tk.Frame(kopf, bg=ST["bg"])
        links.pack(side="left", fill="x", expand=True)
        self.s_gruss = tk.Label(links, text="", bg=ST["bg"], fg=ST["fg"], font=("Segoe UI Semibold", 20), anchor="w")
        self.s_gruss.pack(anchor="w")
        self.s_datum = tk.Label(links, text="", bg=ST["bg"], fg=ST["muted"], font=("Segoe UI", 10), anchor="w")
        self.s_datum.pack(anchor="w")
        if self.kann("schreiben"):
            sk = tk.Frame(kopf, bg=ST["bg"])
            sk.pack(side="right", anchor="s")
            for text, cmd, akzent in [("+ Rechnung", self.r_neu, True), ("+ Angebot", lambda: self.beleg_oeffnen("angebot"), False),
                                      ("+ Ausgabe", self.a_neu, False), ("Spulen gekauft", lambda: self._s_material("kauf"), False),
                                      ("Fehldruck buchen", lambda: self._s_material("verbrauch"), False)]:
                ttk.Button(sk, text=text, command=cmd, style="Akzent.TButton" if akzent else "TButton").pack(side="left", padx=(6, 0))
        # Kennzahlen
        kz = tk.Frame(t, bg=ST["bg"])
        kz.pack(fill="x", pady=(0, 12))
        self.s_k = {}
        for i, (key, titel) in enumerate([("offen", "OFFEN"), ("ueber", "ÜBERFÄLLIG"), ("monat", "EINNAHMEN"), ("jahr", "EINNAHMEN")]):
            kz.columnconfigure(i, weight=1, uniform="kz")
            k = tk.Frame(kz, bg=ST["karte"], highlightthickness=1, highlightbackground=ST["linie"], padx=14, pady=10)
            k.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            ti = tk.Label(k, text=titel, bg=ST["karte"], fg=ST["muted"], font=("Segoe UI Semibold", 9), anchor="w")
            ti.pack(anchor="w")
            wert = tk.Label(k, text="–", bg=ST["karte"], fg=ST["fg"], font=("Segoe UI Semibold", 18), anchor="w")
            wert.pack(anchor="w")
            unter = tk.Label(k, text="", bg=ST["karte"], fg=ST["muted"], font=("Segoe UI", 9), anchor="w", justify="left")
            unter.pack(anchor="w")
            self.s_k[key] = (k, ti, wert, unter)
            if key in ("offen", "ueber"):
                self._klickbar(k, lambda f="Versendet" if key == "offen" else "Überfällig": self._s_zu_rechnungen(f))
        self.s_balken = tk.Canvas(self.s_k["jahr"][0], height=px(28), bg=ST["karte"], highlightthickness=0)
        self.s_balken.pack(fill="x", pady=(4, 0))
        self.s_balken.bind("<Configure>", lambda e: self._s_balken_malen())
        # Zwei Spalten: Zu tun | Drucker
        sp = tk.Frame(t, bg=ST["bg"])
        sp.pack(fill="both", expand=True)
        sp.columnconfigure(0, weight=23, uniform="sp")
        sp.columnconfigure(1, weight=20, uniform="sp")
        sp.rowconfigure(1, weight=1)
        self.s_todo_titel = tk.Label(sp, text="Zu tun", bg=ST["bg"], fg=ST["fg"], font=("Segoe UI Semibold", 12), anchor="w")
        self.s_todo_titel.grid(row=0, column=0, sticky="w", pady=(0, 6))
        tk.Label(sp, text="Drucker", bg=ST["bg"], fg=ST["fg"], font=("Segoe UI Semibold", 12), anchor="w").grid(
            row=0, column=1, sticky="w", padx=(14, 0), pady=(0, 6))
        a1, self.s_todo = self._scrollbereich(sp)
        a1.grid(row=1, column=0, sticky="nsew")
        a2, self.s_drucker = self._scrollbereich(sp)
        a2.grid(row=1, column=1, sticky="nsew", padx=(14, 0))
        self.s_fuss = tk.Label(t, text="", bg=ST["bg"], fg=ST["muted"], font=("Segoe UI", 9), anchor="w")
        self.s_fuss.pack(fill="x", pady=(8, 0))
        self.after(15000, self._s_drucker_takt)

    def _scrollbereich(self, parent):
        """Rahmen mit senkrechter Bildlaufleiste – der Inhalt kommt in den zurückgegebenen Innen-Frame."""
        aussen = tk.Frame(parent, bg=ST["bg"])
        c = tk.Canvas(aussen, bg=ST["bg"], highlightthickness=0, borderwidth=0)
        sb = ttk.Scrollbar(aussen, orient="vertical", command=c.yview)
        innen = tk.Frame(c, bg=ST["bg"])
        fenster = c.create_window(0, 0, window=innen, anchor="nw")
        innen.bind("<Configure>", lambda e: (c.configure(scrollregion=c.bbox("all")), self._s_leiste(c, sb)))
        c.bind("<Configure>", lambda e: (c.itemconfigure(fenster, width=e.width), self._s_leiste(c, sb)))
        c.configure(yscrollcommand=sb.set)
        c.pack(side="left", fill="both", expand=True)
        # Mausrad nur, solange die Maus über dem Bereich ist
        rad = lambda e: c.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units") if self._s_braucht_leiste(c) else None
        aussen.bind("<Enter>", lambda e: c.bind_all("<MouseWheel>", rad))
        aussen.bind("<Leave>", lambda e: c.unbind_all("<MouseWheel>"))
        aussen._sb = sb
        return aussen, innen

    @staticmethod
    def _s_braucht_leiste(c):
        try:
            oben, unten = c.yview()
            return not (oben <= 0.0 and unten >= 1.0)
        except Exception:
            return False

    def _s_leiste(self, c, sb):
        if self._s_braucht_leiste(c):
            if not sb.winfo_ismapped():
                sb.pack(side="right", fill="y")
        elif sb.winfo_ismapped():
            sb.pack_forget()

    def _klickbar(self, widget, befehl, hover=True):
        """Ganze Karte/Zeile anklickbar machen (alle Kinder mit), mit Hover-Farbe."""
        alle = [widget] + list(widget.winfo_children())
        for w in list(alle):
            alle += [x for x in w.winfo_children() if x not in alle]
        farben = {}
        def rein(e):
            if hover:
                for w in alle:
                    try:
                        if w.cget("bg") in (ST["karte"],):
                            farben[w] = w.cget("bg")
                            w.configure(bg=ST["hover"])
                    except tk.TclError:
                        pass
        def raus(e):
            for w, f in farben.items():
                try:
                    w.configure(bg=f)
                except tk.TclError:
                    pass
            farben.clear()
        for w in alle:
            w.bind("<Button-1>", lambda e: befehl())
            w.bind("<Enter>", rein)
            w.bind("<Leave>", raus)
            try:
                w.configure(cursor="hand2")
            except tk.TclError:
                pass

    def _s_aufgaben(self, rechnungen, angebote, materialien, ausgaben):
        """Was ansteht – wie in der Web-App. Jede Aufgabe: (Zeichen, Farbe, Titel, Untertitel, Aktion, Befehl)."""
        heute = dt.date.today()
        hiso = heute.isoformat()
        tage = lambda iso: (heute - dt.date.fromisoformat(iso[:10])).days
        a = []
        ueber = sorted([r for r in rechnungen if r["status"] == "Versendet" and r["faellig"] < hiso], key=lambda r: r["faellig"])
        for r in ueber:
            n, stufe = tage(r["faellig"]), r.get("mahnstufe") or 0
            naechste = kern.MAHNSTUFEN.get(stufe + 1)
            a.append(("!", "rot", f"Rechnung {r['nr']} ist überfällig",
                      f"{r['kunde']} · {euro(r['offen_betrag'])} offen · seit {n} Tag{'' if n == 1 else 'en'}"
                      + (f" · {kern.MAHNSTUFEN[stufe]} verschickt" if stufe else ""),
                      (naechste or "Öffnen").replace("Zahlungserinnerung", "Erinnern"),
                      lambda rid=r["id"]: self._s_zeige(self.tab_rechnungen, self.r_tv, rid)))
        for r in rechnungen:
            if r["status"] == "Entwurf":
                a.append(("✎", "grau", f"Rechnung {r['nr']} noch nicht verschickt",
                          f"{r['kunde']} · {euro(r['brutto'])} · Entwurf vom {datum_de(r['datum'])}", "Öffnen",
                          lambda rid=r["id"]: self.beleg_oeffnen("rechnung", rid)))
        for g in angebote:
            if g["status"] == "Entwurf":
                a.append(("A", "acc", f"Angebot {g['nr']} noch nicht verschickt", f"{g['kunde']} · {euro(g['brutto'])}", "Öffnen",
                          lambda aid=g["id"]: self.beleg_oeffnen("angebot", aid)))
            elif g["status"] == "Versendet" and g["gueltig_bis"] and g["gueltig_bis"] >= hiso:
                rest, alt = -tage(g["gueltig_bis"]), tage(g["datum"])
                if rest <= 3 or alt >= 14:
                    wann = ("gilt nur noch heute" if rest == 0 else f"gilt noch {rest} Tag{'' if rest == 1 else 'e'}") if rest <= 3 \
                        else f"seit {alt} Tagen verschickt"
                    a.append(("A", "acc", f"Angebot {g['nr']} wartet auf Antwort", f"{g['kunde']} · {wann} – nachfragen?", "Öffnen",
                              lambda aid=g["id"]: self._s_zeige(self.tab_angebote, self.ag_tv, aid, ag=True)))
        for m in materialien:
            rest = m["spulen_gekauft"] * m["spulengewicht"] - m["verbrauch"]
            if rest < m["mindestbestand"]:
                a.append(("◎", "fil", f"{m['bezeichnung']} wird knapp",
                          f"noch {zahl_de(max(rest, 0), 0)} g · Mindestbestand {zahl_de(m['mindestbestand'], 0)} g", "Nachkaufen",
                          lambda m=m: self._s_kauf(m)))
        for x in ausgaben:
            if not x["beleg_datei"]:
                a.append(("€", "warn", f"Beleg fehlt: {x['lieferant']}", f"{datum_de(x['datum'])} · {euro(x['betrag'])} · {x['kategorie']}",
                          "Beleg anhängen", lambda aid=x["id"]: self._s_ausgabe(aid)))
        return a

    def s_laden(self):
        jetzt = dt.datetime.now()
        ich = self.db.ich() if hasattr(self.db, "ich") else {}
        name = (ich.get("anzeigename") or self.db.einstellungen().get("inhaber") or "").strip()
        gruss = "Guten Morgen" if jetzt.hour < 11 else "Hallo" if jetzt.hour < 18 else "Guten Abend"
        self.s_gruss.configure(text=f"{gruss}, {name.split()[0]}" if name else gruss)
        rechnungen = list(self.db.rechnungen("Alle", ""))
        angebote = list(self.db.angebote("Alle", ""))
        materialien = list(self.db.materialien())
        ausgaben = list(self.db.ausgaben(str(jetzt.year), ""))
        aufgaben = self._s_aufgaben(rechnungen, angebote, materialien, ausgaben)
        self.s_datum.configure(text=f"{WOCHENTAGE[jetzt.weekday()]}, {jetzt.day}. {MONATE_LANG[jetzt.month - 1]} {jetzt.year} · "
                                    + (f"{len(aufgaben)} Sache{'' if len(aufgaben) == 1 else 'n'} zu tun" if aufgaben else "alles erledigt"))
        # Kennzahlen
        hiso = jetzt.date().isoformat()
        offen = [r for r in rechnungen if r["status"] == "Versendet"]
        ueber = [r for r in offen if r["faellig"] < hiso]
        summe = lambda l: sum(r["offen_betrag"] or 0 for r in l)
        k, ti, w, u = self.s_k["offen"]
        w.configure(text=euro(summe(offen)))
        u.configure(text=f"{len(offen)} Rechnung{'' if len(offen) == 1 else 'en'} verschickt, nicht bezahlt")
        k, ti, w, u = self.s_k["ueber"]
        alarm = bool(ueber)
        for x in (k, ti, w, u):
            x.configure(bg=ST["rot_soft"] if alarm else ST["karte"])
        k.configure(highlightbackground=ST["rot"] if alarm else ST["linie"])
        ti.configure(fg=ST["rot"] if alarm else ST["muted"])
        w.configure(text=euro(summe(ueber)) if alarm else "–", fg=ST["rot"] if alarm else ST["fg"])
        u.configure(text=f"{len(ueber)} Rechnung{'' if len(ueber) == 1 else 'en'} – bitte mahnen" if alarm else "keine – prima",
                    fg=ST["rot"] if alarm else ST["muted"])
        jahr = str(jetzt.year)
        if not self._s_geld or self._s_geld[0] != jahr or (dt.datetime.now() - self._s_geld[2]).total_seconds() > 60:
            try:
                self._s_geld = (jahr, self.db.bericht_daten(jahr), dt.datetime.now())
            except Exception:
                self._s_geld = None
        d = self._s_geld[1] if self._s_geld else None
        mon = jetzt.month - 1
        k, ti, w, u = self.s_k["monat"]
        ti.configure(text=f"EINNAHMEN {MONATE_LANG[mon].upper()}")
        w.configure(text=euro(d["monate"][mon]["einnahmen"]) if d else "–")
        u.configure(text=f"{MONATE_LANG[mon - 1]}: {euro(d['monate'][mon - 1]['einnahmen'])}" if d and mon else "Zahlungseingänge")
        k, ti, w, u = self.s_k["jahr"]
        ti.configure(text=f"EINNAHMEN {jahr}")
        w.configure(text=euro(d["summe_einnahmen"]) if d else "–")
        u.configure(text="")
        u.pack_forget()
        self._s_balken_malen()
        # Zu tun
        for x in self.s_todo.winfo_children():
            x.destroy()
        self.s_todo_titel.configure(text=f"Zu tun  ({len(aufgaben)})" if aufgaben else "Zu tun")
        if not aufgaben:
            leer = tk.Frame(self.s_todo, bg=ST["karte"], highlightthickness=1, highlightbackground=ST["linie"], pady=22)
            leer.pack(fill="x")
            tk.Label(leer, text="Alles erledigt", bg=ST["karte"], fg=ST["ok"], font=("Segoe UI Semibold", 13)).pack()
            tk.Label(leer, text="Keine offenen Entwürfe, nichts überfällig, kein Material knapp.", bg=ST["karte"], fg=ST["muted"],
                     font=("Segoe UI", 10)).pack()
        zeigen = aufgaben if self._s_alle else aufgaben[:8]
        for zeichen, farbe, titel, unter, aktion, befehl in zeigen:
            z = tk.Frame(self.s_todo, bg=ST["karte"], highlightthickness=1, highlightbackground=ST["linie"], padx=10, pady=7)
            z.pack(fill="x", pady=(0, 4))
            soft = {"rot": ST["rot_soft"], "grau": ST["grau_soft"], "acc": ST["acc_soft"], "fil": ST["fil_soft"], "warn": ST["warn_soft"]}[farbe]
            hart = {"rot": ST["rot"], "grau": ST["muted"], "acc": ST["acc"], "fil": "#B5601F", "warn": ST["warn"]}[farbe]
            tk.Label(z, text=zeichen, bg=soft, fg=hart, font=("Segoe UI Semibold", 12), width=3, pady=4).pack(side="left", padx=(0, 10))
            tk.Label(z, text=aktion + "  ›", bg=ST["karte"], fg=ST["acc"], font=("Segoe UI Semibold", 9)).pack(side="right", padx=(8, 0))
            tx = tk.Frame(z, bg=ST["karte"])
            tx.pack(side="left", fill="x", expand=True)
            tk.Label(tx, text=titel, bg=ST["karte"], fg=ST["fg"], font=("Segoe UI Semibold", 10), anchor="w").pack(anchor="w")
            tk.Label(tx, text=unter, bg=ST["karte"], fg=ST["muted"], font=("Segoe UI", 9), anchor="w").pack(anchor="w")
            self._klickbar(z, befehl)
        if len(aufgaben) > len(zeigen):
            ttk.Button(self.s_todo, text=f"Alle {len(aufgaben)} anzeigen", command=self._s_alle_zeigen).pack(fill="x", pady=(2, 0))
        self._s_drucker_malen()
        self.s_fuss.configure(text=f"Angemeldet als {ich.get('anzeigename', '')} ({ich.get('rolle', '')}) · {self.db.einstellungen().get('firma', '')}")

    def _s_alle_zeigen(self):
        self._s_alle = True
        self.s_laden()

    def _s_balken_malen(self):
        c = self.s_balken
        c.delete("all")
        d = self._s_geld[1] if getattr(self, "_s_geld", None) else None
        if not d:
            return
        b, h = max(c.winfo_width(), px(120)), max(c.winfo_height(), px(28))
        werte = [m["einnahmen"] for m in d["monate"]]
        hoch = max([1] + werte)
        schritt = b / 12
        jetzt = dt.date.today().month - 1
        for i, v in enumerate(werte):
            hh = max(2, v / hoch * (h - 2))
            c.create_rectangle(i * schritt + 1, h - hh, (i + 1) * schritt - 2, h, width=0,
                               fill=ST["fil"] if i == jetzt else "#B9CCD3")

    def _s_drucker_malen(self, liste=None):
        if liste is None:
            try:
                liste = self.db.drucker_status()
            except Exception:
                liste = []
        for x in self.s_drucker.winfo_children():
            x.destroy()
        if not liste:
            leer = tk.Frame(self.s_drucker, bg=ST["karte"], highlightthickness=1, highlightbackground=ST["linie"], pady=22)
            leer.pack(fill="x")
            tk.Label(leer, text="Noch keine Drucker eingerichtet.", bg=ST["karte"], fg=ST["muted"], font=("Segoe UI", 10)).pack()
            if self.kann("einstellungen") and isinstance(self.db, fernzugriff.RemoteDB):
                ttk.Button(leer, text="Drucker einrichten …", command=lambda: DruckerFenster(self, self.db)).pack(pady=(8, 0))
            return
        for d in liste:
            laeuft = d.get("status") in ("RUNNING", "PREPARE", "PAUSE", "SLICING")
            fertig = d.get("status") == "FINISH"
            stoer = bool(d.get("fehlercodes")) or d.get("status") == "FAILED"
            rand = ST["ok"] if fertig and d.get("verbunden") else ST["rot"] if stoer and d.get("verbunden") else ST["linie"]
            k = tk.Frame(self.s_drucker, bg=ST["karte"], highlightthickness=1, highlightbackground=rand, padx=14, pady=10)
            k.pack(fill="x", pady=(0, 8))
            kopf = tk.Frame(k, bg=ST["karte"])
            kopf.pack(fill="x")
            tk.Label(kopf, text=d.get("name", ""), bg=ST["karte"], fg=ST["fg"], font=("Segoe UI Semibold", 12)).pack(side="left")
            if not d.get("verbunden"):
                text, bg, fg = d.get("status_text") or "nicht verbunden", ST["grau_soft"], ST["muted"]
            elif stoer:
                text, bg, fg = "abgebrochen" if d.get("status") == "FAILED" else "Störung", ST["rot_soft"], ST["rot"]
            elif fertig:
                text, bg, fg = "fertig – Platte abnehmen", ST["ok_soft"], ST["ok"]
            elif laeuft:
                text, bg, fg = d.get("status_text", ""), ST["warn_soft"], ST["warn"]
            else:
                text, bg, fg = d.get("status_text") or "bereit", ST["acc_soft"], ST["acc"]
            tk.Label(kopf, text=f" {text} ", bg=bg, fg=fg, font=("Segoe UI Semibold", 9), padx=6, pady=1).pack(side="right")
            if not d.get("verbunden"):
                tk.Label(k, text=d.get("fehler") or "Drucker aus oder nicht im WLAN.", bg=ST["karte"], fg=ST["muted"],
                         font=("Segoe UI", 9), anchor="w", wraplength=px(380), justify="left").pack(anchor="w", pady=(6, 0))
                continue
            if laeuft:
                pz = max(0.0, min(100.0, d.get("prozent") or 0))
                bar = tk.Canvas(k, height=px(10), bg=ST["karte"], highlightthickness=0)
                bar.pack(fill="x", pady=(8, 4))
                def malen(e, bar=bar, pz=pz):
                    bar.delete("all")
                    bar.create_rectangle(0, 0, e.width, px(10), width=0, fill=ST["grau_soft"])
                    bar.create_rectangle(0, 0, e.width * pz / 100, px(10), width=0, fill=ST["fil"])
                bar.bind("<Configure>", malen)
                rest = d.get("rest_min")
                rest_text = "" if rest is None else "gleich fertig" if rest < 1 else \
                    "noch " + (f"{rest // 60} h {rest % 60:02d} min" if rest >= 60 else f"{rest} min")
                teile = [f"{round(pz)} %", rest_text] + ([f"Schicht {d.get('schicht')}/{d.get('schichten')}"] if d.get("schichten") else [])
                tk.Label(k, text="   ·   ".join(x for x in teile if x), bg=ST["karte"], fg=ST["fg"], font=("Segoe UI", 9),
                         anchor="w").pack(anchor="w")
            if d.get("datei") and (laeuft or fertig):
                tk.Label(k, text=d["datei"][:60], bg=ST["karte"], fg=ST["fg"], font=("Segoe UI", 9), anchor="w").pack(anchor="w", pady=(4, 0))
            temp = lambda ist, ziel: "–" if ist is None else f"{round(ist)}°" + (f" / {round(ziel)}°" if ziel else "")
            info = f"Düse {temp(d.get('duese'), d.get('duese_ziel'))}     Bett {temp(d.get('bett'), d.get('bett_ziel'))}"
            if stoer and d.get("fehlercodes"):
                info += f"     Fehler {d['fehlercodes'][0]}"
            tk.Label(k, text=info, bg=ST["karte"], fg=ST["muted"], font=("Segoe UI", 9), anchor="w").pack(anchor="w", pady=(4, 0))
            if d.get("faecher"):
                ams = tk.Frame(k, bg=ST["karte"])
                ams.pack(anchor="w", pady=(6, 0))
                for f in d["faecher"]:
                    feld = tk.Frame(ams, bg=ST["karte"], highlightthickness=2 if f.get("aktiv") else 1,
                                    highlightbackground=ST["fil"] if f.get("aktiv") else ST["linie"], padx=4, pady=1)
                    feld.pack(side="left", padx=(0, 5))
                    if f.get("leer"):
                        tk.Label(feld, text=f"Fach {f['nr'] % 4 + 1} leer", bg=ST["karte"], fg=ST["muted"], font=("Segoe UI", 8)).pack()
                        continue
                    farbe = f.get("farbe") if isinstance(f.get("farbe"), str) and len(f["farbe"]) == 7 else "#888888"
                    try:
                        self.winfo_rgb(farbe)
                    except tk.TclError:
                        farbe = "#888888"
                    tk.Label(feld, text="  ", bg=farbe, font=("Segoe UI", 7), relief="solid", borderwidth=1).pack(side="left", padx=(0, 4))
                    tk.Label(feld, text=f.get("material", "") + (f" · {f['rest']} %" if f.get("rest") is not None else ""),
                             bg=ST["karte"], fg=ST["fg"], font=("Segoe UI", 8)).pack(side="left")

    def _s_drucker_takt(self):
        """Drucker alle 15 Sekunden neu – nur wenn die Startseite vorne ist und kein Fenster offen."""
        try:
            if self.nb.select() == str(self.tab_start) and self.grab_current() is None:
                self._s_drucker_malen()
        except (fernzugriff.Verbindungsfehler, fernzugriff.Anmeldefehler):
            pass
        except Exception:
            pass
        finally:
            self.after(15000, self._s_drucker_takt)

    def _s_zeige(self, tab, tv, iid, ag=False):
        """In den passenden Reiter wechseln und den Eintrag markieren."""
        if ag:
            self.ag_filter.set("Alle")
        else:
            self.r_filter.set("Alle")
            self.r_suche.set("")
        self.nb.select(tab)
        self.alles_laden()
        if tv.exists(str(iid)):
            tv.selection_set(str(iid))
            tv.see(str(iid))
            tv.focus(str(iid))

    def _s_zu_rechnungen(self, filt):
        self.r_filter.set(filt)
        self.r_suche.set("")
        self.nb.select(self.tab_rechnungen)
        self.alles_laden()

    def _s_kauf(self, m):
        if self.kann("schreiben"):
            if MaterialkaufDialog(self, self.db, m).zeigen():
                self.alles_laden()
        else:
            self._s_zeige_material(m["id"])

    def _s_zeige_material(self, mid):
        self.nb.select(self.tab_material)
        if self.m_tv.exists(str(mid)):
            self.m_tv.selection_set(str(mid))
            self.m_tv.see(str(mid))

    def _s_ausgabe(self, aid):
        self.a_jahr.set(str(dt.date.today().year))
        self.a_suche.set("")
        self.nb.select(self.tab_ausgaben)
        self.alles_laden()
        if self.a_tv.exists(str(aid)):
            self.a_tv.selection_set(str(aid))
            self.a_tv.see(str(aid))
            if self.kann("schreiben"):
                self.a_bearbeiten()

    def _s_material(self, art):
        if not self.db.materialien():
            messagebox.showinfo("Noch kein Material", "Bitte zuerst unter „Material“ ein Material anlegen.", parent=self)
            return self.nb.select(self.tab_material)
        m = MaterialWahl(self, self.db, "Spulen gekauft" if art == "kauf" else "Fehldruck buchen").zeigen()
        if not m:
            return
        m = next((x for x in self.db.materialien() if x["id"] == m["id"]), m)   # mit berechnetem Verbrauch
        dlg = MaterialkaufDialog(self, self.db, m) if art == "kauf" else VerbrauchDialog(self, self.db, m)
        if dlg.zeigen():
            self.alles_laden()

    # ---------- Rechnungen ----------
    def _tab_rechnungen(self):
        t = ttk.Frame(self.nb, padding=10)
        self.tab_rechnungen = t
        self.nb.add(t, text="  Rechnungen  ")
        f = self.leiste(t, [("+ Neue Rechnung", self.r_neu, True), ("Öffnen / Bearbeiten", self.r_bearbeiten), ("|", None),
                            ("PDF ansehen", self.r_pdf), ("Versand …", self.r_etikett),
                            ("✉ Per Outlook senden", self.r_senden, True), ("|", None),
                            ("Zahlung erfassen …", self.r_zahlung), ("Mahnen …", self.r_mahnen),
                            ("Stornieren …", self.r_stornieren), ("Löschen", self.r_loeschen)])
        self.r_suche = tk.StringVar()
        self.r_filter = tk.StringVar(value="Alle")
        ttk.Entry(f, textvariable=self.r_suche, width=16).pack(side="right")
        ttk.Label(f, text="Suche:").pack(side="right", padx=(10, 4))
        cb = ttk.Combobox(f, textvariable=self.r_filter, values=["Alle", "Überfällig"] + kern.STATUS, width=11, state="readonly")
        cb.pack(side="right")
        ttk.Label(f, text="Status:").pack(side="right", padx=(0, 4))
        self.r_suche.trace_add("write", lambda *a: self.r_laden())
        cb.bind("<<ComboboxSelected>>", lambda e: self.r_laden())
        rahmen, self.r_tv = baum(t, [("nr", "Rechnungs-Nr.", 105, "center"), ("datum", "Datum", 90, "center"),
                                     ("kunde", "Kunde", 240, "w"), ("brutto", "Betrag", 95, "e"), ("offen", "Offen", 90, "e"),
                                     ("faellig", "Fällig am", 90, "center"), ("status", "Status", 105, "center"),
                                     ("vers", "Versendet", 90, "center"), ("bez", "Bezahlt", 90, "center")])
        rahmen.pack(fill="both", expand=True)
        self.r_tv.bind("<Double-1>", lambda e: self.r_bearbeiten())
        self.r_info = ttk.Label(t, text="", style="Info.TLabel")
        self.r_info.pack(anchor="w", pady=(8, 0))

    @staticmethod
    def anzeige_status(r):
        if r["status"] != "Versendet":
            return r["status"]
        if r["faellig"] < dt.date.today().isoformat():
            return "Überfällig" + (f" ({kern.MAHNSTUFEN[r['mahnstufe']]})" if r.get("mahnstufe") else "")
        return "Teilbezahlt" if r.get("bezahlt", 0) > 0.004 else "Versendet"

    def r_laden(self):
        sel = self.r_tv.selection()
        self.r_tv.delete(*self.r_tv.get_children())
        for r in self.db.rechnungen(self.r_filter.get(), self.r_suche.get().strip()):
            status = self.anzeige_status(r)
            tag = ("rot",) if status.startswith("Überfällig") else ("gruen",) if r["status"] == "Bezahlt" else \
                ("grau",) if r["status"] == "Storniert" else ()
            offen = euro(r["offen_betrag"]) if r["status"] == "Versendet" else ""
            self.r_tv.insert("", "end", iid=str(r["id"]), tags=tag, values=(
                r["nr"], datum_de(r["datum"]), r["kunde"], euro(r["brutto"]), offen, datum_de(r["faellig"]), status,
                datum_de(r["versendet_am"]), datum_de(r["bezahlt_am"])))
        for s in sel:
            if self.r_tv.exists(s):
                self.r_tv.selection_set(s)
        st = self.db.statistik()
        self.r_info.configure(text=f"Offene Forderungen: {euro(st['offen'])}   ·   davon überfällig: {st['ueberfaellig']} Rechnung(en)"
                                   f"   ·   Rechnungsumsatz {st['jahr']}: {euro(st['umsatz_jahr'])}"
                                   f"   ·   Zahlungseingang {st['jahr']}: {euro(st['bezahlt_jahr'])}")
        self.kopf_info.configure(text=f"Offen: {euro(st['offen'])}   |   Umsatz {st['jahr']}: {euro(st['umsatz_jahr'])}"
                                      + (f"   |   {st['angebote_offen']} Angebot(e) offen" if st.get("angebote_offen") else ""))

    def _gewaehlt(self):
        rid = auswahl(self.r_tv)
        if rid is None:
            messagebox.showinfo("Hinweis", "Bitte zuerst eine Rechnung in der Liste anklicken.", parent=self)
        return rid

    def beleg_oeffnen(self, art, bid=None):
        """Rechnungs- oder Angebots-Editor öffnen (bid=None: neu). Gibt die ID nach dem Speichern zurück."""
        if bid is None and not self.db.kunden():
            if messagebox.askyesno("Noch keine Kunden", "Es gibt noch keine Kunden. Jetzt einen Kunden anlegen?", parent=self):
                self.k_neu()
            if not self.db.kunden():
                return None
        d = RechnungsDialog(self, self.db, bid, art)
        self.wait_window(d)
        self.alles_laden()
        tv = self.r_tv if art == "rechnung" else self.ag_tv
        if d.rid and tv.exists(str(d.rid)):
            tv.selection_set(str(d.rid))
            tv.see(str(d.rid))
        return d.rid

    def r_neu(self):
        self.beleg_oeffnen("rechnung")

    def r_bearbeiten(self):
        rid = self._gewaehlt()
        if rid:
            self.beleg_oeffnen("rechnung", rid)

    def r_pdf(self):
        rid = self._gewaehlt()
        if rid:
            try:
                r = self.db.rechnung(rid)
                kern.oeffne_datei(self.db.dokument("rechnung", rid))
                if r["status"] == "Storniert":
                    kern.oeffne_datei(self.db.dokument("storno", rid))
            except Exception as ex:
                fehler(self, f"PDF konnte nicht erstellt werden:\n{ex}")

    def r_etikett(self):
        """Versand mit DHL, Hermes oder DPD: Adresse kopieren, Paketschein einlesen, A4-Versandblatt."""
        rid = self._gewaehlt()
        if rid:
            try:
                if self.db.rechnung(rid)["status"] == "Storniert":
                    return fehler(self, "Eine stornierte Rechnung wird nicht verschickt.")
                VersandDialog(self, self.db, rid, darf=self.kann("schreiben")).zeigen()
            except Exception as ex:
                fehler(self, f"Versand konnte nicht geöffnet werden:\n{ex}")

    def k_dhl_export(self):
        """Alle Kunden als CSV für „Adressen importieren“ im DHL-Kundenkonto (nur Inhaber)."""
        try:
            ziel = self.db.dhl_adressbuch()
        except Exception as ex:
            return fehler(self, ex)
        messagebox.showinfo("DHL-Adressbuch",
                            f"Gespeichert:\n{ziel}\n\nIm DHL-Kundenkonto: Adressbuch → „Adressen importieren“ → diese Datei wählen.\n"
                            "(Der Knopf erscheint dort erst, wenn mindestens eine Adresse von Hand angelegt ist.)", parent=self)
        kern.oeffne_datei(ziel.parent)

    ART_NAME = {"rechnung": "Rechnung", "angebot": "Angebot", "storno": "Stornorechnung", "mahnung": "Mahnung"}

    def beleg_senden(self, art, bid, parent=None):
        """Rechnung, Angebot, Stornorechnung oder Mahnung per Outlook verschicken (bei E-Rechnungs-Kunden mit XML)."""
        parent = parent or self
        try:
            an, betreff, text = self.db.mail_texte_beleg(self.ART_NAME[art], bid)
            if not an:
                return fehler(parent, "Für diesen Kunden ist keine E-Mail-Adresse hinterlegt.\nBitte unter „Kunden“ ergänzen.")
            markieren = None
            if art in ("rechnung", "storno"):
                r = self.db.rechnung(bid)
                if art == "rechnung" and r["status"] == "Storniert":
                    return fehler(parent, "Die Rechnung ist storniert – bitte die Stornorechnung senden.")
                if art == "rechnung" and r["status"] == "Entwurf":
                    markieren = lambda: self.db.setze_status(bid, "Versendet")
            elif art == "angebot":
                if self.db.angebot(bid)["status"] == "Entwurf":
                    markieren = lambda: self.db.setze_angebot_status(bid, "Versendet")
            elif not self.db.mahnung(bid)["versendet_am"]:
                markieren = lambda: self.db.mahnung_versendet(bid)
            self.config(cursor="watch")
            self.update()
            anhaenge = [self.db.dokument(art, bid)]
            if art in ("rechnung", "storno") and r.get("kunde_erechnung"):
                anhaenge.append(self.db.erechnung(bid, storno=(art == "storno")))
        except Exception as ex:
            self.config(cursor="")
            return fehler(parent, f"Das Dokument konnte nicht erstellt werden:\n{ex}")
        ok, meldung = kern.sende_mit_outlook(an, betreff, text, anhaenge)
        self.config(cursor="")
        try:
            if ok:
                if markieren:
                    markieren()
                messagebox.showinfo("Outlook", f"Die E-Mail mit {'PDF und E-Rechnung' if len(anhaenge) > 1 else 'PDF-Anhang'} "
                                               "ist in Outlook geöffnet.\nBitte prüfen und dort auf „Senden“ klicken.", parent=parent)
            elif messagebox.askyesno("Outlook nicht erreichbar",
                                     f"Outlook konnte nicht geöffnet werden:\n{meldung}\n\n"
                                     "Hinweis: Das „neue Outlook“ und Outlook im Browser unterstützen das nicht – "
                                     "nur das klassische Outlook für Windows.\n\n"
                                     "Stattdessen dein Standard-Mailprogramm öffnen? Die Anhänge musst du dann selbst anhängen "
                                     "(der Ordner wird geöffnet).", parent=parent):
                kern.mailto_fallback(an, betreff, text, anhaenge)
                if markieren and messagebox.askyesno("Status", "Als „versendet“ markieren?", parent=parent):
                    markieren()
        except Exception as ex:
            fehler(parent, ex)
        self.alles_laden()

    def r_senden(self):
        rid = self._gewaehlt()
        if rid:
            self.beleg_senden("rechnung", rid)

    def r_zahlung(self):
        rid = self._gewaehlt()
        if not rid:
            return
        r = self.db.rechnung(rid)
        if r["status"] == "Entwurf":
            return fehler(self, "Die Rechnung ist noch ein Entwurf – bitte zuerst versenden.")
        if r["status"] == "Storniert":
            if r["bezahlt"] > 0.004 and messagebox.askyesno("Storniert", f"Die Rechnung ist storniert, der Kunde hat aber "
                                                            f"{euro(r['bezahlt'])} bezahlt. Jetzt die Erstattung erfassen?", parent=self):
                ZahlungsDialog(self, self.db, r, True).zeigen()
                self.alles_laden()
            return
        if r["offen_betrag"] <= 0.004:
            return messagebox.showinfo("Bezahlt", "Diese Rechnung ist vollständig bezahlt.\nZahlungen siehst du im Rechnungsfenster.", parent=self)
        if ZahlungsDialog(self, self.db, r).zeigen():
            self.alles_laden()

    def r_mahnen(self):
        rid = self._gewaehlt()
        if not rid:
            return
        r = self.db.rechnung(rid)
        if r["status"] != "Versendet" or r["faellig"] >= dt.date.today().isoformat():
            return fehler(self, "Mahnen kann man nur versendete Rechnungen, deren Fälligkeit überschritten ist.")
        self.beleg_oeffnen("rechnung", rid)

    def r_stornieren(self):
        rid = self._gewaehlt()
        if not rid:
            return
        r = self.db.rechnung(rid)
        if r["status"] == "Entwurf":
            return fehler(self, "Entwürfe werden nicht storniert, sondern gelöscht.")
        if r["status"] == "Storniert":
            return fehler(self, "Die Rechnung ist bereits storniert.")
        d = Dialog(self, f"Rechnung {r['nr']} stornieren")
        ttk.Label(d.inhalt, text=f"Die Rechnung wird mit einer Stornorechnung ST-{r['nr']} aufgehoben. Die Nummer bleibt belegt,\n"
                                 "der Betrag zählt nicht mehr zum Umsatz und das Material wird wieder gutgeschrieben."
                                 + (f"\n\nDer Kunde hat bereits {euro(r['bezahlt'])} bezahlt – danach die Erstattung erfassen."
                                    if r["bezahlt"] > 0.004 else ""), wraplength=px(560), justify="left").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 10))
        d.zeile = 1
        d.feld("grund", "Grund *", "", 50, hinweis="steht auf der Stornorechnung")

        def pruefe():
            g = d.felder["grund"].get().strip()
            if not g:
                raise ValueError("Bitte einen Grund angeben.")
            self.db.stornieren(rid, g)
            return True
        d.pruefe = pruefe
        d.knoepfe("Stornieren")
        if d.zeigen():
            self.alles_laden()
            if messagebox.askyesno("Stornorechnung", "Storniert. Die Stornorechnung jetzt per Outlook an den Kunden senden?", parent=self):
                self.beleg_senden("storno", rid)

    def r_loeschen(self):
        rid = self._gewaehlt()
        if not rid:
            return
        r = self.db.rechnung(rid)
        if r["status"] != "Entwurf":
            return fehler(self, "Nur Entwürfe können gelöscht werden.\nVersendete Rechnungen bitte stornieren.")
        if messagebox.askyesno("Löschen", f"Entwurf {r['nr']} endgültig löschen?", parent=self):
            self.db.loesche_rechnung(rid)
            self.alles_laden()

    # ---------- Angebote ----------
    def _tab_angebote(self):
        t = ttk.Frame(self.nb, padding=10)
        self.tab_angebote = t
        self.nb.add(t, text="  Angebote  ")
        f = self.leiste(t, [("+ Neues Angebot", lambda: self.beleg_oeffnen("angebot"), True), ("Öffnen / Bearbeiten", self.ag_bearbeiten),
                            ("|", None), ("PDF ansehen", self.ag_pdf), ("✉ Angebot senden", self.ag_senden, True), ("|", None),
                            ("→ In Rechnung übernehmen", self.ag_rechnung), ("Abgelehnt", lambda: self.ag_status("Abgelehnt")),
                            ("Angebot löschen", self.ag_loeschen)])
        self.ag_filter = tk.StringVar(value="Offen")
        cb = ttk.Combobox(f, textvariable=self.ag_filter, values=["Offen", "Alle"] + kern.ANGEBOT_STATUS, width=11, state="readonly")
        cb.pack(side="right")
        ttk.Label(f, text="Status:").pack(side="right", padx=(10, 4))
        cb.bind("<<ComboboxSelected>>", lambda e: self.ag_laden())
        rahmen, self.ag_tv = baum(t, [("nr", "Angebots-Nr.", 110, "center"), ("datum", "Datum", 90, "center"),
                                      ("kunde", "Kunde", 260, "w"), ("brutto", "Betrag", 100, "e"),
                                      ("gueltig", "Gültig bis", 90, "center"), ("status", "Status", 100, "center"),
                                      ("rechnung", "Rechnung", 100, "center")])
        rahmen.pack(fill="both", expand=True)
        self.ag_tv.bind("<Double-1>", lambda e: self.ag_bearbeiten())
        ttk.Label(t, text="Ein Angebot wird wie eine Rechnung kalkuliert. Nimmt der Kunde an, macht „In Rechnung übernehmen“ daraus "
                          "einen Rechnungs-Entwurf mit den angebotenen Preisen.", style="Info.TLabel").pack(anchor="w", pady=(8, 0))

    def ag_laden(self):
        self.ag_tv.delete(*self.ag_tv.get_children())
        heute = dt.date.today().isoformat()
        for a in self.db.angebote(self.ag_filter.get(), ""):
            st = "Abgelaufen" if a["status"] == "Versendet" and (a["gueltig_bis"] or "9999") < heute else a["status"]
            self.ag_tv.insert("", "end", iid=str(a["id"]), tags=("gruen",) if st == "Angenommen" else ("grau",) if st in ("Abgelehnt", "Abgelaufen") else (),
                              values=(a["nr"], datum_de(a["datum"]), a["kunde"], euro(a["brutto"]), datum_de(a["gueltig_bis"]), st,
                                      a.get("rechnung_nr") or ""))

    def _ag_gewaehlt(self):
        aid = auswahl(self.ag_tv)
        if aid is None:
            messagebox.showinfo("Hinweis", "Bitte zuerst ein Angebot in der Liste anklicken.", parent=self)
        return aid

    def ag_bearbeiten(self):
        aid = self._ag_gewaehlt()
        if aid:
            self.beleg_oeffnen("angebot", aid)

    def ag_pdf(self):
        aid = self._ag_gewaehlt()
        if aid:
            try:
                kern.oeffne_datei(self.db.dokument("angebot", aid))
            except Exception as ex:
                fehler(self, ex)

    def ag_senden(self):
        aid = self._ag_gewaehlt()
        if aid:
            self.beleg_senden("angebot", aid)

    def ag_rechnung(self):
        aid = self._ag_gewaehlt()
        if not aid:
            return
        a = self.db.angebot(aid)
        if a.get("rechnung_id"):
            self.nb.select(0)
            return self.beleg_oeffnen("rechnung", a["rechnung_id"])
        if not messagebox.askyesno("Rechnung erstellen", f"Aus Angebot {a['nr']} einen Rechnungs-Entwurf mit den angebotenen Preisen "
                                   "erstellen? Das Angebot gilt dann als angenommen.", parent=self):
            return
        try:
            rid = self.db.angebot_in_rechnung(aid)
        except Exception as ex:
            return fehler(self, ex)
        self.nb.select(0)
        self.beleg_oeffnen("rechnung", rid)

    def ag_status(self, status):
        aid = self._ag_gewaehlt()
        if aid:
            try:
                self.db.setze_angebot_status(aid, status)
            except Exception as ex:
                return fehler(self, ex)
            self.alles_laden()

    def ag_loeschen(self):
        aid = self._ag_gewaehlt()
        if not aid:
            return
        a = self.db.angebot(aid)
        if a["status"] != "Entwurf":
            return fehler(self, "Nur Entwürfe können gelöscht werden.")
        if messagebox.askyesno("Löschen", f"Angebot {a['nr']} endgültig löschen?", parent=self):
            self.db.loesche_angebot(aid)
            self.alles_laden()

    # ---------- Kunden ----------
    def _tab_kunden(self):
        t = ttk.Frame(self.nb, padding=10)
        self.nb.add(t, text="  Kunden  ")
        f = self.leiste(t, [("+ Neuer Kunde", self.k_neu, True), ("Bearbeiten", self.k_bearbeiten), ("Löschen", self.k_loeschen),
                            ("|", None), ("Rechnungen dieses Kunden", self.k_rechnungen), ("|", None),
                            ("Datenauskunft (PDF)", self.k_auskunft), ("Kundendaten löschen …", self.k_anonymisieren),
                            ("|", None), ("Für DHL-Adressbuch …", self.k_dhl_export)])
        self.k_suche = tk.StringVar()
        ttk.Entry(f, textvariable=self.k_suche, width=20).pack(side="right")
        ttk.Label(f, text="Suche:").pack(side="right", padx=(0, 4))
        self.k_suche.trace_add("write", lambda *a: self.k_laden())
        rahmen, self.k_tv = baum(t, [("kdnr", "Kd-Nr.", 70, "center"), ("name", "Firma / Name", 220, "w"),
                                     ("ap", "Ansprechpartner", 150, "w"), ("ort", "Ort", 150, "w"),
                                     ("email", "E-Mail", 220, "w"), ("tel", "Telefon", 120, "w"),
                                     ("umsatz", "Umsatz", 100, "e"), ("offen", "Offen", 90, "e")])
        rahmen.pack(fill="both", expand=True)
        self.k_tv.bind("<Double-1>", lambda e: self.k_bearbeiten())

    def k_laden(self):
        self.k_tv.delete(*self.k_tv.get_children())
        s = self.k_suche.get().strip().lower()
        for k in self.db.kunden():
            text = " ".join(str(k[x] or "") for x in ("kdnr", "name", "ansprechpartner", "ort", "email")).lower()
            if s and s not in text:
                continue
            tag = ("grau",) if k.get("anonymisiert") else ("rot",) if k["offen"] > 0 else ()
            self.k_tv.insert("", "end", iid=str(k["id"]), tags=tag, values=(
                k["kdnr"], k["name"] + ("  [E-Rechnung]" if k.get("erechnung") else ""), k["ansprechpartner"] or "", f"{k['plz'] or ''} {k['ort'] or ''}".strip(),
                k["email"] or "", k["telefon"] or "", euro(k["umsatz"]), euro(k["offen"]) if k["offen"] else ""))

    def k_neu(self):
        d = KundenDialog(self, self.db).zeigen()
        if d:
            try:
                self.db.speichere_kunde(d)
            except ValueError as ex:
                return fehler(self, ex)
            self.alles_laden()

    def k_bearbeiten(self):
        kid = auswahl(self.k_tv)
        if kid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden anklicken.", parent=self)
        d = KundenDialog(self, self.db, self.db.kunde(kid)).zeigen()
        if d:
            try:
                self.db.speichere_kunde(d, kid)
            except ValueError as ex:
                return fehler(self, ex)
            self.alles_laden()

    def k_loeschen(self):
        kid = auswahl(self.k_tv)
        if kid is None:
            return
        k = self.db.kunde(kid)
        if messagebox.askyesno("Löschen", f"Kunde „{k['name']}“ löschen?", parent=self):
            try:
                self.db.loesche_kunde(kid)
            except ValueError as ex:
                return fehler(self, ex)
            self.alles_laden()

    def k_auskunft(self):
        kid = auswahl(self.k_tv)
        if kid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden anklicken.", parent=self)
        try:
            kern.oeffne_datei(self.db.auskunft(kid))
        except Exception as ex:
            fehler(self, ex)

    def k_anonymisieren(self):
        kid = auswahl(self.k_tv)
        if kid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst einen Kunden anklicken.", parent=self)
        k = self.db.kunde(kid)
        try:
            ok, grund = self.db.kunde_loeschbar(kid)
            if not ok:
                return messagebox.showinfo("Noch nicht möglich", f"{grund}\n\nBis dahin müssen die Daten wegen der gesetzlichen "
                                                                 "Aufbewahrungspflicht bleiben.", parent=self)
            if messagebox.askyesno("Kundendaten löschen", f"Name, Adresse, E-Mail, Telefon und Notiz von „{k['name']}“ werden "
                                   "endgültig entfernt. Rechnungen bleiben mit der Kundennummer erhalten.\n\nFortfahren?",
                                   parent=self, icon="warning"):
                self.db.kunde_anonymisieren(kid)
                self.alles_laden()
        except Exception as ex:
            fehler(self, ex)

    def k_rechnungen(self):
        kid = auswahl(self.k_tv)
        if kid is None:
            return
        self.r_filter.set("Alle")
        self.r_suche.set(self.db.kunde(kid)["kdnr"])
        self.nb.select(0)

    # ---------- Material ----------
    def _tab_material(self):
        t = ttk.Frame(self.nb, padding=10)
        self.tab_material = t
        self.nb.add(t, text="  Material  ")
        self.leiste(t, [("+ Neues Material", self.m_neu, True), ("Bearbeiten", self.m_bearbeiten), ("Löschen", self.m_loeschen),
                        ("|", None), ("Spulen gekauft …", self.m_kauf), ("Verbrauch buchen …", self.m_verbrauch),
                        ("Inventur …", self.m_inventur), ("Buchungen ansehen", self.m_buchungen)])
        rahmen, self.m_tv = baum(t, [("nr", "Mat-Nr.", 70, "center"), ("bez", "Bezeichnung", 180, "w"),
                                     ("typ", "Typ", 70, "center"), ("herst", "Hersteller", 120, "w"),
                                     ("farbe", "Farbe", 100, "w"), ("preis", "Preis/Spule", 90, "e"),
                                     ("pkg", "Preis/kg", 85, "e"), ("verb", "Verbraucht g", 95, "e"),
                                     ("rest", "Rest g", 85, "e"), ("status", "Status", 110, "center")])
        rahmen.pack(fill="both", expand=True)
        self.m_tv.bind("<Double-1>", lambda e: self.m_bearbeiten())
        ttk.Label(t, text="Verbrauch = Rechnungspositionen (Gewicht × Menge, ohne Stornos) + gebuchte Fehldrucke, Testdrucke und "
                          "Eigenbedarf ± Inventur-Korrekturen.", style="Info.TLabel").pack(anchor="w", pady=(8, 0))

    def m_laden(self):
        self.m_tv.delete(*self.m_tv.get_children())
        for m in self.db.materialien():
            rest = m["spulen_gekauft"] * m["spulengewicht"] - m["verbrauch"]
            niedrig = rest < m["mindestbestand"]
            self.m_tv.insert("", "end", iid=str(m["id"]), tags=("rot",) if niedrig else (), values=(
                m["matnr"], m["bezeichnung"], m["typ"] or "", m["hersteller"] or "", m["farbe"] or "",
                euro(m["spulenpreis"]), euro(m["preis_g"] * 1000), zahl_de(m["verbrauch"], 0), zahl_de(rest, 0),
                "Nachbestellen" if niedrig else "OK"))

    def m_neu(self):
        d = MaterialDialog(self, self.db).zeigen()
        if d:
            try:
                self.db.speichere_material(d)
            except ValueError as ex:
                return fehler(self, ex)
            self.alles_laden()

    def m_bearbeiten(self):
        mid = auswahl(self.m_tv)
        if mid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst ein Material anklicken.", parent=self)
        d = MaterialDialog(self, self.db, self.db.material(mid)).zeigen()
        if d:
            try:
                self.db.speichere_material(d, mid)
            except ValueError as ex:
                return fehler(self, ex)
            self.alles_laden()

    def m_loeschen(self):
        mid = auswahl(self.m_tv)
        if mid is None:
            return
        m = self.db.material(mid)
        if messagebox.askyesno("Löschen", f"Material „{m['bezeichnung']}“ löschen?", parent=self):
            try:
                self.db.loesche_material(mid)
            except ValueError as ex:
                return fehler(self, ex)
            self.alles_laden()

    def _m_gewaehlt(self):
        mid = auswahl(self.m_tv)
        if mid is None:
            messagebox.showinfo("Hinweis", "Bitte zuerst ein Material anklicken.", parent=self)
            return None
        return next((m for m in self.db.materialien() if m["id"] == mid), None)   # mit berechnetem Verbrauch

    def m_kauf(self):
        m = self._m_gewaehlt()
        if m and MaterialkaufDialog(self, self.db, m).zeigen():
            self.alles_laden()

    def m_verbrauch(self):
        m = self._m_gewaehlt()
        if m and VerbrauchDialog(self, self.db, m).zeigen():
            self.alles_laden()

    def m_inventur(self):
        m = self._m_gewaehlt()
        if not m:
            return
        soll = m["spulen_gekauft"] * m["spulengewicht"] - m["verbrauch"]
        d = Dialog(self, f"Inventur: {m['bezeichnung']} {m['farbe'] or ''}".strip())
        ttk.Label(d.inhalt, text=f"Laut Programm noch {zahl_de(soll, 0)} g. Angebrochene Spulen wiegen (minus ca. 250 g Leerspule)\n"
                                 "und volle Spulen dazurechnen.", style="Info.TLabel").grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 8))
        d.zeile = 1
        d.feld("ist", "Tatsächlicher Bestand (g)", "", 12)
        d.pruefe = lambda: ("ok", self.db.bestand_korrigieren(m["id"], zahl(d.felder["ist"].get())))
        d.knoepfe("Übernehmen")
        erg = d.zeigen()
        if erg:
            diff = erg[1]
            messagebox.showinfo("Inventur", f"Bestand korrigiert um {zahl_de(-diff, 0)} g." if diff else "Bestand stimmt – nichts geändert.", parent=self)
            self.alles_laden()

    def m_buchungen(self):
        m = self._m_gewaehlt()
        if m:
            BuchungenFenster(self, self.db, m)

    # ---------- Einstellungen ----------
    def _tab_einstellungen(self):
        aussen = ttk.Frame(self.nb)
        self.tab_einst = aussen
        self.nb.add(aussen, text="  Einstellungen  ")
        canvas = tk.Canvas(aussen, highlightthickness=0)
        sb = ttk.Scrollbar(aussen, orient="vertical", command=canvas.yview)
        t = ttk.Frame(canvas, padding=16)
        t.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=t, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units")
                        if self.nb.select() == str(self.tab_einst) else None)

        self.e_vars = {}
        z = [0]

        def titel(text):
            ttk.Label(t, text=text, font=("Segoe UI", 11, "bold"), foreground=TEAL).grid(
                row=z[0], column=0, columnspan=3, sticky="w", pady=(14 if z[0] else 0, 4))
            z[0] += 1

        def feld(key, label, breite=46, hinweis=""):
            ttk.Label(t, text=label).grid(row=z[0], column=0, sticky="w", pady=2, padx=(0, 12))
            v = tk.StringVar()
            ttk.Entry(t, textvariable=v, width=breite).grid(row=z[0], column=1, sticky="w", pady=2)
            if hinweis:
                ttk.Label(t, text=hinweis, foreground="#6B7B83").grid(row=z[0], column=2, sticky="w", padx=8)
            self.e_vars[key] = v
            z[0] += 1

        titel("Firmendaten (erscheinen auf jeder Rechnung)")
        for k, l in [("firma", "Firmenname"), ("inhaber", "Inhaber/in"), ("strasse", "Straße und Nr."),
                     ("plz_ort", "PLZ und Ort"), ("telefon", "Telefon"), ("email", "E-Mail"), ("web", "Website")]:
            feld(k, l)
        feld("steuernr", "Steuernummer", hinweis="Pflichtangabe auf Rechnungen")
        feld("ust_idnr", "USt-IdNr. (falls vorhanden)", 20, "z. B. DE123456789 – auch für E-Rechnungen")
        titel("Logo auf Rechnungen und Angeboten")
        lz = ttk.Frame(t)
        lz.grid(row=z[0], column=0, columnspan=3, sticky="w")
        self.logo_var = tk.StringVar()
        ttk.Combobox(lz, textvariable=self.logo_var, values=list(self.LOGO_TEXTE.values()), width=34, state="readonly").pack(side="left")
        self._logo_bilder = []
        for n in (1, 2, 3):
            try:
                from pathlib import Path
                bild = tk.PhotoImage(file=str(Path(__file__).with_name("logos") / f"logo{n}.png"))
                faktor = max(1, bild.height() // 40)
                bild = bild.subsample(faktor, faktor)
                self._logo_bilder.append(bild)
                tk.Label(lz, image=bild, bg="white", bd=1, relief="solid").pack(side="left", padx=(10, 0))
                ttk.Label(lz, text=f" {n}").pack(side="left")
            except Exception:
                pass
        z[0] += 1
        ttk.Label(t, text="Das Logo wird beim Anlegen eines Belegs festgelegt und ändert sich danach nicht mehr.",
                  foreground="#6B7B83").grid(row=z[0], column=0, columnspan=3, sticky="w")
        z[0] += 1
        titel("Bankverbindung")
        feld("bank", "Bank")
        feld("iban", "IBAN")
        feld("bic", "BIC")
        feld("kontoinhaber", "Kontoinhaber", 46, "genau wie bei der Bank – leer = Inhaber")
        self.girocode = tk.BooleanVar(value=True)
        ttk.Checkbutton(t, text="GiroCode (QR-Code zum Bezahlen mit der Banking-App) auf Rechnungen und Mahnungen",
                        variable=self.girocode).grid(row=z[0], column=0, columnspan=3, sticky="w", pady=2)
        z[0] += 1
        ttk.Label(t, text="Versandetikett (A4)").grid(row=z[0], column=0, sticky="w", pady=2)
        self.etikett_var = tk.StringVar(value="obere Hälfte")
        ttk.Combobox(t, textvariable=self.etikett_var, values=["obere Hälfte", "untere Hälfte"], width=16,
                     state="readonly").grid(row=z[0], column=1, sticky="w", pady=2)
        ttk.Label(t, text="welche Hälfte des Bogens das Klebeetikett ist", foreground="#6B7B83").grid(row=z[0], column=2, sticky="w", padx=6)
        z[0] += 1
        ttk.Label(t, text="Paketdienst (Vorgabe)").grid(row=z[0], column=0, sticky="w", pady=2)
        self.dienst_var = tk.StringVar(value="DHL")
        ttk.Combobox(t, textvariable=self.dienst_var, values=["DHL", "Hermes", "DPD"], width=16,
                     state="readonly").grid(row=z[0], column=1, sticky="w", pady=2)
        ttk.Label(t, text="vorausgewählt im Versand-Fenster", foreground="#6B7B83").grid(row=z[0], column=2, sticky="w", padx=6)
        z[0] += 1
        titel("Steuer und Zahlung")
        self.ku = tk.BooleanVar()
        ttk.Checkbutton(t, text="Kleinunternehmer nach § 19 UStG (keine Umsatzsteuer, Hinweis wird gedruckt)",
                        variable=self.ku).grid(row=z[0], column=0, columnspan=3, sticky="w", pady=2)
        z[0] += 1
        feld("ust_satz", "USt-Satz in %", 8, "nur wenn kein Kleinunternehmer")
        feld("zahlungsziel", "Zahlungsziel in Tagen", 8)
        titel("Preiskalkulation")
        feld("maschinensatz", "Maschinensatz € pro Druckstunde", 10, "Strom + Verschleiß + Abschreibung")
        feld("aufschlag", "Aufschlag in %", 10, "auf Material- + Maschinenkosten")
        ttk.Label(t, text="Stückpreis = (Gewicht × Filamentpreis je g + Druckzeit × Maschinensatz) × (1 + Aufschlag)",
                  foreground="#6B7B83").grid(row=z[0], column=0, columnspan=3, sticky="w")
        z[0] += 1
        titel("Rechnungstexte")
        self.ap_zeigen = tk.BooleanVar(value=True)
        ttk.Checkbutton(t, text="„Ihr Kontakt: …“ auf Rechnungen, Angeboten und Mahnungen zeigen "
                                "(wer den Beleg anlegt – Name, Telefon, E-Mail aus Einstellungen → Benutzer)",
                        variable=self.ap_zeigen).grid(row=z[0], column=0, columnspan=3, sticky="w", pady=2)
        z[0] += 1
        feld("einleitung", "Einleitungssatz", 80)
        feld("schluss", "Schlusssatz", 80)
        self.e_texte = {}

        def textfeld(key, platzhalter, hoehe=7):
            ttk.Label(t, text="Text").grid(row=z[0], column=0, sticky="nw", pady=2)
            w = tk.Text(t, width=80, height=hoehe, font=("Segoe UI", 10), wrap="word")
            w.grid(row=z[0], column=1, columnspan=2, sticky="w", pady=2)
            self.e_texte[key] = w
            z[0] += 1
            ttk.Label(t, text="Platzhalter: " + platzhalter, foreground="#6B7B83").grid(row=z[0], column=1, columnspan=2, sticky="w")
            z[0] += 1

        titel("E-Mail Rechnung (Outlook)")
        feld("mail_betreff", "Betreff", 80)
        textfeld("mail_text", "{NAME} {NR} {BETRAG} {FAELLIG} {FIRMA} {INHABER} {ANSPRECHPARTNER}", 9)
        titel("Angebote")
        feld("angebot_gueltig", "Gültigkeit in Tagen", 8)
        feld("einleitung_angebot", "Einleitungssatz", 80)
        feld("schluss_angebot", "Schlusssatz", 80)
        feld("mail_betreff_angebot", "E-Mail-Betreff", 80)
        textfeld("mail_text_angebot", "{NAME} {NR} {BETRAG} {GUELTIG} {FIRMA} {INHABER} {ANSPRECHPARTNER}")
        titel("Zahlungserinnerung und Mahnung")
        feld("mahnfrist", "Neue Zahlungsfrist in Tagen", 8)
        feld("mahngebuehr", "Mahngebühr ab 1. Mahnung (€)", 8, "Zahlungserinnerung ist immer kostenlos – üblich 0 bis 5 €")
        feld("mail_betreff_mahnung", "E-Mail-Betreff", 80)
        textfeld("mail_text_mahnung", "{STUFE} {NAME} {RECHNUNG} {BETRAG} {FRIST} {FIRMA} {INHABER} {ANSPRECHPARTNER}")
        titel("Stornorechnung")
        feld("mail_betreff_storno", "E-Mail-Betreff", 80)
        textfeld("mail_text_storno", "{NAME} {NR} {RECHNUNG} {BETRAG} {FIRMA} {INHABER} {ANSPRECHPARTNER}")
        titel("Verfahrensdokumentation")
        ttk.Label(t, text="Diese Angaben kennt das Programm nicht selbst. Was leer bleibt, steht im PDF rot als „bitte ergänzen“.",
                  foreground="#6B7B83").grid(row=z[0], column=0, columnspan=3, sticky="w")
        z[0] += 1
        feld("vd_taetigkeit", "Tätigkeit", 80)
        feld("vd_steuerberatung", "Steuerberatung", 80)
        feld("vd_standort", "Standort des Raspberry Pi", 80)
        feld("vd_bar", "Quittungen bei Barzahlung", 80)
        feld("vd_papier", "Papierbelege", 80)
        feld("vd_wiederherstellung", "Wiederherstellung erprobt am", 16, "z. B. 15.12.2026 – Anleitung Kapitel 11")
        titel("Speicherorte")
        ordner = ttk.Frame(t)
        ordner.grid(row=z[0], column=0, columnspan=3, sticky="w")
        ttk.Label(ordner, text="PDF-Ordner").pack(side="left", padx=(0, 12))
        self.e_vars["pdf_ordner"] = tk.StringVar()
        ttk.Entry(ordner, textvariable=self.e_vars["pdf_ordner"], width=60).pack(side="left")
        ttk.Button(ordner, text="Wählen …", command=self._pdf_ordner_waehlen).pack(side="left", padx=6)
        z[0] += 1
        ttk.Label(t, text=f"Leer = {kern.daten_ordner() / 'Rechnungen'}", foreground="#6B7B83").grid(
            row=z[0], column=0, columnspan=3, sticky="w")
        z[0] += 1
        ttk.Label(t, text=f"Daten liegen auf dem Raspberry Pi: {self.db.server}  (iPad: diese Adresse in Safari öffnen)", foreground="#6B7B83").grid(row=z[0], column=0, columnspan=3, sticky="w")
        z[0] += 1

        knoepfe = ttk.Frame(t)
        knoepfe.grid(row=z[0], column=0, columnspan=3, sticky="w", pady=(16, 0))
        if self.kann("einstellungen"):
            ttk.Button(knoepfe, text="Speichern", style="Akzent.TButton", command=self.e_speichern).pack(side="left")
            ttk.Button(knoepfe, text="Sicherung herunterladen …", command=self.e_sicherung).pack(side="left", padx=6)
        else:
            ttk.Label(knoepfe, text="Diese Einstellungen kann nur der Inhaber ändern.", style="Info.TLabel").pack(side="left", padx=(0, 10))
        ttk.Button(knoepfe, text="PDF-Ordner öffnen", command=lambda: kern.oeffne_datei(kern.pdf_ordner(self.db.einstellungen()))).pack(side="left")
        ttk.Button(knoepfe, text="Abmelden / anderer Benutzer …", command=self.verbindung_aendern).pack(side="left", padx=6)
        doku = ttk.Frame(t)
        doku.grid(row=z[0] + 2, column=0, columnspan=3, sticky="w", pady=(18, 0))
        if self.kann("doku"):
            ttk.Button(doku, text="Verfahrensdokumentation (PDF) …", command=self.e_verfahrensdoku).pack(side="left")
        if self.kann("import"):
            ttk.Button(doku, text="Altdaten übernehmen (Excel-Mappe / Version 1) …", command=self.e_import).pack(side="left", padx=6)
        if self.kann("einstellungen") and isinstance(self.db, fernzugriff.RemoteDB):
            ttk.Button(doku, text="Drucker für die Statusanzeige …", command=lambda: DruckerFenster(self, self.db)).pack(side="left", padx=6)
            ttk.Button(doku, text="Testphase beenden – neu beginnen …", command=self.e_neu_beginnen).pack(side="left", padx=6)
            if fernzugriff.einzelplatz():
                ttk.Button(doku, text="Sicherung zurückholen …", command=self.e_sicherung_zurueck).pack(side="left", padx=6)
            else:
                ttk.Button(doku, text="Update einspielen …", command=self.e_update_einspielen).pack(side="left", padx=6)
        verschl = "verschlüsselt (HTTPS)" if self.db.server.startswith("https") else "UNVERSCHLÜSSELT – siehe Anleitung „Verschlüsselung“"
        ttk.Label(t, text=f"Verbindung zum Pi: {verschl}", foreground="#6B7B83").grid(row=z[0] + 3, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Label(t, text=f"3D-Druck-Verwaltung {VERSION} · Open Source (MIT-Lizenz)", foreground="#6B7B83").grid(
            row=z[0] + 4, column=0, columnspan=3, sticky="w", pady=(4, 0))
        konto = ttk.Frame(t)
        konto.grid(row=z[0] + 1, column=0, columnspan=3, sticky="w", pady=(18, 0))
        i = self.db.ich()
        ttk.Label(konto, text=f"Angemeldet als {i['anzeigename']} ({i['name']}) · Rolle: {i['rolle']}",
                  font=("Segoe UI", 10, "bold"), foreground=TEAL).pack(side="left", padx=(0, 12))
        ttk.Button(konto, text="Mein Passwort ändern …", command=self.passwort_aendern).pack(side="left")
        if self.kann("benutzer"):
            ttk.Button(konto, text="Benutzer verwalten …", command=lambda: BenutzerFenster(self, self.db)).pack(side="left", padx=6)
        self.e_laden()

    LOGO_TEXTE = {"kein": "Kein Logo", "1": "Logo 1 (Druckkopf)", "2": "Logo 2 (Sechseck)", "3": "Logo 3 (Würfel)",
                  "zufall_rechnung": "Zufällig – je Beleg neu", "zufall_kunde": "Zufällig – je Kunde fest"}

    def e_verfahrensdoku(self):
        try:
            kern.oeffne_datei(self.db.verfahrensdoku())
        except Exception as ex:
            fehler(self, ex)

    def e_neu_beginnen(self):
        r, a, k = len(self.db.rechnungen("Alle", "")), len(self.db.angebote("Alle", "")), len(self.db.kunden())
        if not messagebox.askyesno(
                "Testphase beenden",
                f"Damit werden {r} Rechnungen, {a} Angebote, {k} Kunden sowie alle Zahlungen, Mahnungen und Ausgaben gelöscht.\n\n"
                "Es bleiben: Firmendaten und Einstellungen, Benutzer, Material, Drucker und das Änderungsprotokoll. "
                "Die Nummern beginnen danach wieder bei 001.\n\nVorher wird alles auf dem Pi im Ordner „Testphase_…“ gesichert.\n\n"
                "Nur einmal vor dem echten Start benutzen. Weiter?", icon="warning", parent=self):
            return
        e = NeuBeginnenDialog(self).zeigen()
        if not e:
            return
        try:
            erg = self.db.neu_beginnen(e)
        except Exception as ex:
            return fehler(self, ex)
        self._s_geld = None
        self.alles_laden()
        self.nb.select(self.tab_start)
        self.alles_laden()
        messagebox.showinfo("Neu begonnen",
                            f"Gelöscht: {erg['rechnungen']} Rechnungen, {erg['angebote']} Angebote, {erg['kunden']} Kunden, "
                            f"{erg['ausgaben']} Ausgaben.\n\nDie Sicherung liegt auf dem Pi im Ordner „{erg['ordner']}“.", parent=self)

    def e_import(self):
        pfad = filedialog.askopenfilename(parent=self, title="Altdaten wählen",
                                          filetypes=[("Excel-Mappe oder Datenbank", "*.xlsx *.xlsm *.db"), ("Alle Dateien", "*.*")])
        if not pfad:
            return
        try:
            d = altdaten.lies(pfad)
        except ValueError as ex:
            return fehler(self, ex)
        firma_leer = not (self.db.einstellungen().get("firma") or "").strip()
        if not messagebox.askyesno("Altdaten übernehmen", f"Gefunden in {d['quelle']}:\n\n{altdaten.zusammenfassung(d)}\n\n"
                                   "Übernommen wird nur, was es hier noch nicht gibt (gleiche Kunden-, Material- und Rechnungs"
                                   "nummern werden übersprungen). Bezahlte Rechnungen bekommen einen Zahlungseingang am „Bezahlt am“-Datum."
                                   + ("\nDie Firmendaten werden übernommen, weil hier noch keine eingetragen sind." if firma_leer else "")
                                   + "\n\nJetzt übernehmen?", parent=self):
            return
        self.config(cursor="watch")
        self.update()
        try:
            erg = self.db.importieren(d)
        except Exception as ex:
            return fehler(self, ex)
        finally:
            self.config(cursor="")
        text = (f"Übernommen: {erg['kunden']} Kunden, {erg['material']} Materialien, {erg['rechnungen']} Rechnungen"
                f" ({erg['zahlungen']} Zahlungseingänge)" + (", Firmendaten" if erg["einstellungen"] else "") + ".")
        if erg["uebersprungen"]:
            text += f"\n\nÜbersprungen ({len(erg['uebersprungen'])}):\n" + "\n".join(erg["uebersprungen"][:15]) + \
                    ("\n…" if len(erg["uebersprungen"]) > 15 else "")
        messagebox.showinfo("Altdaten übernommen", text + "\n\nBitte stichprobenartig prüfen – besonders Beträge und Bestände.", parent=self)
        self.e_laden()
        self.alles_laden()

    def _pdf_ordner_waehlen(self):
        o = filedialog.askdirectory(parent=self, title="Ordner für Rechnungs-PDFs wählen")
        if o:
            self.e_vars["pdf_ordner"].set(o)

    def e_laden(self):
        e = self.db.einstellungen()
        for k, v in self.e_vars.items():
            v.set(e.get(k, ""))
        self.ku.set(e.get("ku") == "1")
        self.ap_zeigen.set(e.get("ansprechpartner_zeigen", "1") == "1")
        self.girocode.set(e.get("girocode", "1") == "1")
        self.etikett_var.set("untere Hälfte" if e.get("etikett_haelfte") == "unten" else "obere Hälfte")
        self.dienst_var.set(e.get("versand_dienst") or "DHL")
        for k, w in self.e_texte.items():
            w.delete("1.0", "end")
            w.insert("1.0", e.get(k, ""))
        self.logo_var.set(self.LOGO_TEXTE.get(e.get("logo_modus") or "kein", self.LOGO_TEXTE["kein"]))

    def e_speichern(self):
        w = {k: v.get().strip() for k, v in self.e_vars.items()}
        try:
            for k in ("ust_satz", "zahlungsziel", "maschinensatz", "aufschlag", "angebot_gueltig", "mahnfrist", "mahngebuehr"):
                zahl(w[k])
        except ValueError as ex:
            return fehler(self, ex)
        w["ku"] = "1" if self.ku.get() else "0"
        w["ansprechpartner_zeigen"] = "1" if self.ap_zeigen.get() else "0"
        w["girocode"] = "1" if self.girocode.get() else "0"
        w["etikett_haelfte"] = "unten" if self.etikett_var.get() == "untere Hälfte" else "oben"
        w["versand_dienst"] = self.dienst_var.get() or "DHL"
        for k, t in self.e_texte.items():
            w[k] = t.get("1.0", "end").rstrip()
        w["logo_modus"] = next((k for k, v in self.LOGO_TEXTE.items() if v == self.logo_var.get()), "kein")
        try:
            self.db.speichere_einstellungen(w)
        except ValueError as ex:
            return fehler(self, ex)
        messagebox.showinfo("Gespeichert", "Die Einstellungen wurden gespeichert.\n\n"
                                           "Hinweis: Bereits gespeicherte Rechnungen behalten ihre Preise und Steuer-Einstellung.",
                            parent=self)

    def e_sicherung(self):
        ziel = filedialog.askdirectory(parent=self, title="Wohin soll die Sicherung? (z. B. USB-Stick)")
        if not ziel:
            return
        try:
            p = self.db.sicherung(ziel, behalten=1000)
            messagebox.showinfo("Sicherung", f"Sicherung gespeichert:\n{p}\n\nDer Raspberry Pi sichert zusätzlich jede Nacht "
                                             f"automatisch in dein OneDrive. Wiederherstellen: siehe Anleitung.", parent=self)
        except Exception as ex:
            fehler(self, ex)

    # ---------- allgemein ----------
    def alles_laden(self):
        self.r_laden()
        self.ag_laden()
        self.k_laden()
        self.m_laden()
        self.a_laden()
        aktuell = self.nb.select()
        if aktuell == str(self.tab_start):
            self.s_laden()
        if aktuell == str(self.tab_uebersicht):
            self.u_laden()
        if getattr(self, "tab_protokoll", None) is not None and aktuell == str(self.tab_protokoll):
            self.p_laden(neu=True)

    # ---------- Ausgaben ----------
    def _tab_ausgaben(self):
        t = ttk.Frame(self.nb, padding=10)
        self.tab_ausgaben = t
        self.nb.add(t, text="  Ausgaben  ")
        f = self.leiste(t, [("+ Ausgabe erfassen", self.a_neu, True), ("Öffnen / Bearbeiten", self.a_bearbeiten),
                            ("Beleg ansehen", self.a_beleg), ("Löschen", self.a_loeschen)])
        self.a_suche = tk.StringVar()
        self.a_jahr = tk.StringVar(value=str(dt.date.today().year))
        ttk.Entry(f, textvariable=self.a_suche, width=18).pack(side="right")
        ttk.Label(f, text="Suche:").pack(side="right", padx=(10, 4))
        self.a_jahr_cb = ttk.Combobox(f, textvariable=self.a_jahr, width=7, state="readonly")
        self.a_jahr_cb.pack(side="right")
        ttk.Label(f, text="Jahr:").pack(side="right", padx=(0, 4))
        self.a_suche.trace_add("write", lambda *a: self.a_laden())
        self.a_jahr_cb.bind("<<ComboboxSelected>>", lambda e: self.a_laden())
        rahmen, self.a_tv = baum(t, [("datum", "Datum", 90, "center"), ("lief", "Gekauft bei", 200, "w"), ("was", "Was", 220, "w"),
                                     ("kat", "Kategorie", 200, "w"), ("beleg", "Beleg", 70, "center"), ("betrag", "Betrag", 100, "e")])
        rahmen.pack(fill="both", expand=True)
        self.a_tv.bind("<Double-1>", lambda e: self.a_bearbeiten())
        self.a_info = ttk.Label(t, text="", style="Info.TLabel")
        self.a_info.pack(anchor="w", pady=(8, 0))

    def a_laden(self):
        self.a_jahr_cb.configure(values=["Alle"] + self.db.jahre())
        self.a_tv.delete(*self.a_tv.get_children())
        liste = self.db.ausgaben(self.a_jahr.get(), self.a_suche.get().strip())
        for a in liste:
            self.a_tv.insert("", "end", iid=str(a["id"]), tags=() if a["beleg_datei"] else ("rot",), values=(
                datum_de(a["datum"]), a["lieferant"], a["beschreibung"] or "", a["kategorie"],
                "ja" if a["beleg_datei"] else "fehlt", euro(a["betrag"])))
        ohne = sum(1 for a in liste if not a["beleg_datei"])
        self.a_info.configure(text=f"{len(liste)} Ausgabe(n) · Summe {euro(sum(a['betrag'] for a in liste))}"
                                   + (f" · {ohne} ohne Beleg (rot)" if ohne else ""))

    def a_neu(self):
        if AusgabeDialog(self, self.db).zeigen():
            self.alles_laden()

    def a_bearbeiten(self):
        aid = auswahl(self.a_tv)
        if aid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst eine Ausgabe anklicken.", parent=self)
        if AusgabeDialog(self, self.db, self.db.ausgabe(aid)).zeigen():
            self.alles_laden()

    def a_beleg(self):
        aid = auswahl(self.a_tv)
        if aid is None:
            return messagebox.showinfo("Hinweis", "Bitte zuerst eine Ausgabe anklicken.", parent=self)
        if not self.db.ausgabe(aid)["beleg_datei"]:
            return messagebox.showinfo("Beleg", "Zu dieser Ausgabe ist noch kein Beleg hinterlegt.", parent=self)
        kern.oeffne_datei(self.db.beleg_holen(aid))

    def a_loeschen(self):
        aid = auswahl(self.a_tv)
        if aid is None:
            return
        a = self.db.ausgabe(aid)
        if messagebox.askyesno("Löschen", f"Ausgabe „{a['lieferant']}“ vom {datum_de(a['datum'])} über {euro(a['betrag'])} löschen?\n"
                                          "Ein hinterlegter Beleg bleibt auf dem Pi aufbewahrt.", parent=self):
            self.db.loesche_ausgabe(aid)
            self.alles_laden()

    # ---------- Übersicht ----------
    def _tab_uebersicht(self):
        t = ttk.Frame(self.nb, padding=10)
        self.tab_uebersicht = t
        self.nb.add(t, text="  Übersicht  ")
        f = ttk.Frame(t)
        f.pack(fill="x", pady=(4, 8))
        ttk.Label(f, text="Jahr:").pack(side="left", padx=(0, 4))
        self.u_jahr = tk.StringVar(value=str(dt.date.today().year))
        self.u_jahr_cb = ttk.Combobox(f, textvariable=self.u_jahr, width=7, state="readonly")
        self.u_jahr_cb.pack(side="left", padx=(0, 10))
        self.u_jahr_cb.bind("<<ComboboxSelected>>", lambda e: self.u_laden())
        ttk.Button(f, text="PDF zum Ausdrucken öffnen", style="Akzent.TButton",
                   command=lambda: kern.oeffne_datei(self.db.bericht_pdf(self.u_jahr.get()))).pack(side="left", padx=(0, 4))
        ttk.Button(f, text="CSV für Excel / Steuerberatung …", command=self.u_csv).pack(side="left")
        kacheln = ttk.Frame(t)
        kacheln.pack(fill="x", pady=(4, 10))
        self.u_k = {}
        for key, titel in [("ein", "Einnahmen (Zahlungseingänge)"), ("aus", "Ausgaben"), ("erg", "Ergebnis")]:
            k = tk.Frame(kacheln, bg="#EEF4F5", padx=14, pady=10)
            k.pack(side="left", fill="x", expand=True, padx=(0, 10))
            tk.Label(k, text=titel, bg="#EEF4F5", fg="#4A5A61", font=("Segoe UI", 10)).pack(anchor="w")
            self.u_k[key] = tk.Label(k, text="–", bg="#EEF4F5", fg=TEAL, font=("Segoe UI", 18, "bold"))
            self.u_k[key].pack(anchor="w")
        unten = ttk.Frame(t)
        unten.pack(fill="both", expand=True)
        r1, self.u_mon = baum(unten, [("monat", "Monat", 120, "w"), ("ein", "Einnahmen", 110, "e"),
                                      ("aus", "Ausgaben", 110, "e"), ("erg", "Ergebnis", 110, "e")], 13)
        r1.pack(side="left", fill="both", expand=True, padx=(0, 10))
        r2, self.u_kat = baum(unten, [("kat", "Ausgaben nach Kategorie", 260, "w"), ("n", "Anzahl", 70, "center"),
                                      ("sum", "Betrag", 110, "e")], 13)
        r2.pack(side="left", fill="both", expand=True)
        self.u_info = ttk.Label(t, text="", style="Info.TLabel", wraplength=px(1000), justify="left")
        self.u_info.pack(anchor="w", pady=(8, 0))

    def u_laden(self):
        self.u_jahr_cb.configure(values=self.db.jahre())
        d = self.db.bericht_daten(self.u_jahr.get())
        self.u_k["ein"].configure(text=euro(d["summe_einnahmen"]))
        self.u_k["aus"].configure(text=euro(d["summe_ausgaben"]))
        self.u_k["erg"].configure(text=euro(d["ergebnis"]), fg=TEAL if d["ergebnis"] >= 0 else "#B00020")
        self.u_mon.delete(*self.u_mon.get_children())
        for i, m in enumerate(d["monate"]):
            self.u_mon.insert("", "end", iid=str(i), values=(m["monat"], euro(m["einnahmen"]), euro(m["ausgaben"]), euro(m["ergebnis"])))
        self.u_mon.insert("", "end", iid="summe", values=("Summe", euro(d["summe_einnahmen"]), euro(d["summe_ausgaben"]), euro(d["ergebnis"])))
        self.u_kat.delete(*self.u_kat.get_children())
        for i, k in enumerate(d["kategorien"]):
            self.u_kat.insert("", "end", iid=str(i), values=(k["kategorie"], k["anzahl"], euro(k["summe"])))
        self.u_info.configure(text=f"Rechnungsausgang {d['jahr']} (nach Rechnungsdatum): {euro(d['rechnungsausgang'])} · offene Forderungen "
                                   f"zum 31.12.: {euro(d['offen_jahresende'])}" + (f" · {d['ohne_beleg']} Ausgabe(n) ohne Beleg" if d["ohne_beleg"] else "")
                                   + (f"\nBarzahlungen: eingenommen {euro(d['bar_ein'])} · ausgegeben {euro(d['bar_aus'])}"
                                      if d.get("bar_ein") or d.get("bar_aus") else "")
                                   + "\nDie Übersicht ist die Grundlage für die Anlage EÜR – die Steuererklärung selbst wird über ELSTER abgegeben.")

    def u_csv(self):
        ziel = filedialog.asksaveasfilename(parent=self, title="CSV speichern", defaultextension=".csv",
                                            initialfile=f"Einnahmen_Ausgaben_{self.u_jahr.get()}.csv", filetypes=[("CSV", "*.csv")])
        if ziel:
            self.db.bericht_csv(self.u_jahr.get(), ziel)
            messagebox.showinfo("Gespeichert", f"Gespeichert:\n{ziel}", parent=self)

    # ---------- Protokoll ----------
    def _tab_protokoll(self):
        t = ttk.Frame(self.nb, padding=10)
        self.tab_protokoll = t
        self.nb.add(t, text="  Protokoll  ")
        f = ttk.Frame(t)
        f.pack(fill="x", pady=(4, 8))
        ttk.Label(f, text="Suche:").pack(side="left", padx=(0, 4))
        self.p_suche = tk.StringVar()
        ttk.Entry(f, textvariable=self.p_suche, width=30).pack(side="left")
        ttk.Button(f, text="Suchen", command=lambda: self.p_laden(neu=True)).pack(side="left", padx=6)
        ttk.Button(f, text="Ältere Einträge laden", command=lambda: self.p_laden(neu=False)).pack(side="left")
        rahmen, self.p_tv = baum(t, [("zeit", "Zeit", 130, "center"), ("wer", "Wer", 150, "w"), ("aktion", "Aktion", 170, "w"),
                                     ("objekt", "Was", 200, "w"), ("details", "Details", 420, "w")])
        rahmen.pack(fill="both", expand=True)
        self.p_anzahl = 0

    def p_laden(self, neu=True):
        if neu:
            self.p_tv.delete(*self.p_tv.get_children())
            self.p_anzahl = 0
        for e in self.db.protokoll(self.p_suche.get().strip(), 200, self.p_anzahl):
            self.p_tv.insert("", "end", iid=str(e["id"]), values=(
                f"{datum_de(e['zeit'][:10])} {e['zeit'][11:16]}", e["benutzer"] or "", e["aktion"], e["objekt"] or "", e["details"] or ""))
            self.p_anzahl += 1

    # ---------- Konto ----------
    def passwort_aendern(self):
        d = Dialog(self, "Mein Passwort ändern")
        d.feld("alt", "Bisheriges Passwort", "", 28).configure(show="•")
        d.feld("neu", "Neues Passwort", "", 28, hinweis="mind. 8 Zeichen").configure(show="•")
        d.feld("neu2", "Wiederholen", "", 28).configure(show="•")

        def pruefe():
            w = {k: v.get() for k, v in d.felder.items()}
            if w["neu"] != w["neu2"]:
                raise ValueError("Die neuen Passwörter stimmen nicht überein.")
            self.db.passwort_aendern(w["alt"], w["neu"])
            return True
        d.pruefe = pruefe
        d.knoepfe("Ändern")
        if d.zeigen():
            messagebox.showinfo("Passwort", "Passwort geändert. Andere Geräte müssen sich neu anmelden.", parent=self)

    # ---------- Selbst-Update ----------
    def _update_pruefen(self):
        """Liegt auf dem Pi ein neueres Windows-Programm? Dann anbieten, es zu installieren."""
        try:
            wv = (self.db.server_status().get("windows_version") or "").strip()
        except Exception:
            return
        if not wv or kern.version_tupel(wv) <= kern.version_tupel(VERSION):
            return
        if not messagebox.askyesno("Update verfügbar",
                                   f"Auf dem Raspberry Pi liegt Version {wv} des Programms (hier läuft noch {VERSION}).\n\n"
                                   "Jetzt installieren? Das Programm schließt sich dafür, ein Installationsfenster läuft "
                                   "etwa eine Minute, danach startet das Programm von selbst neu.", parent=self):
            return
        import subprocess, tempfile
        from pathlib import Path
        try:
            ps = self.db.windows_update_laden(Path(tempfile.mkdtemp(prefix="dv-update-")))
            subprocess.Popen(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(ps), "-Automatisch"],
                             cwd=str(ps.parent), creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0))
        except Exception as ex:
            return fehler(self, f"Das Update konnte nicht gestartet werden:\n{ex}\n\n"
                                "Alternativ: Windows-Setup\\Setup.bat aus dem Update-Paket starten.")
        self.beenden()

    def e_sicherung_zurueck(self):
        """Einzelplatz: eine Sicherung (daten_JJJJ-MM-TT.db) zurückholen. Fehlende Rechnungs-PDFs und Belege kommen aus dem
        OneDrive-Ordner dazu. Der bisherige Stand wird vorher unter Sicherungen/vor_wiederherstellung_… abgelegt."""
        import os
        import shutil
        import sqlite3
        import time
        from pathlib import Path
        ez = fernzugriff.einzelplatz()
        stempel = time.strftime("%Y-%m-%d_%H-%M")
        if not ez:
            return
        daten = Path(ez["daten"])
        od = next((Path(os.environ[k]) for k in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial")
                   if os.environ.get(k) and Path(os.environ[k]).is_dir()), None)
        start = od / "3D-Druck-Verwaltung" / "Sicherungen" if od and (od / "3D-Druck-Verwaltung" / "Sicherungen").is_dir() \
            else daten / "Sicherungen"
        pfad = filedialog.askopenfilename(parent=self, title="Sicherung wählen (daten_JJJJ-MM-TT.db)", initialdir=str(start),
                                          filetypes=[("Sicherung", "*.db")])
        if not pfad:
            return
        try:
            c = sqlite3.connect(f"file:{pfad}?mode=ro", uri=True)
            ok = c.execute("PRAGMA integrity_check").fetchone()[0] == "ok" and \
                c.execute("SELECT count(*) FROM sqlite_master WHERE name='rechnungen'").fetchone()[0] == 1
            c.close()
        except sqlite3.Error:
            ok = False
        if not ok:
            return fehler(self, "Diese Datei ist keine gültige Sicherung der 3D-Druck-Verwaltung.")
        if not messagebox.askyesno("Sicherung zurückholen",
                                   f"Die aktuellen Daten werden durch die Sicherung\n{Path(pfad).name}\nersetzt.\n\n"
                                   "Der jetzige Stand wird vorher aufgehoben (Sicherungen/vor_wiederherstellung_…). "
                                   "Fehlende Rechnungs-PDFs und Belege werden aus dem OneDrive-Ordner ergänzt.\n\n"
                                   "Danach schließt sich das Programm; beim nächsten Start mit den Benutzern und Passwörtern "
                                   "der Sicherung anmelden. Fortfahren?", parent=self):
            return
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            try:
                self.db.server_beenden()
            except Exception:
                pass
            for _ in range(40):   # warten, bis der Server die Datenbank freigegeben hat
                time.sleep(0.25)
                try:
                    fernzugriff._anfrage(f"http://127.0.0.1:{int(ez.get('port', 8080))}/api/status", timeout=0.5)
                except Exception:
                    break
            time.sleep(1)
            db_datei = daten / "daten.db"
            (daten / "Sicherungen").mkdir(exist_ok=True)
            if db_datei.exists():
                q = sqlite3.connect(db_datei)
                z = sqlite3.connect(daten / "Sicherungen" / f"vor_wiederherstellung_{stempel}.db")
                with z:
                    q.backup(z)
                z.close()
                q.close()
            for endung in ("", "-wal", "-shm"):
                (daten / f"daten.db{endung}").unlink(missing_ok=True)
            shutil.copy2(pfad, db_datei)
            ergaenzt = 0
            if od:
                for von, nach in ((od / "3D-Druck-Verwaltung" / "Rechnungen", daten / "Rechnungsarchiv"),
                                  (od / "3D-Druck-Verwaltung" / "Belege", daten / "Belege")):
                    if von.is_dir():
                        for f in von.rglob("*"):
                            ziel = nach / f.relative_to(von)
                            if f.is_file() and not ziel.exists():
                                ziel.parent.mkdir(parents=True, exist_ok=True)
                                shutil.copy2(f, ziel)
                                ergaenzt += 1
            fernzugriff.einzelplatz_server_starten(ez)
        except Exception as ex:
            self.config(cursor="")
            return fehler(self, f"Zurückholen fehlgeschlagen:\n{ex}\n\nDer vorherige Stand liegt unter Sicherungen/vor_wiederherstellung_{stempel}.db.")
        self.config(cursor="")
        try:
            fernzugriff.konfig_pfad().unlink()   # Anmeldung gehört zur alten Datenbank
        except OSError:
            pass
        messagebox.showinfo("Zurückgeholt", f"Die Sicherung ist eingespielt ({ergaenzt} Dateien ergänzt).\n\n"
                                            "Das Programm schließt sich jetzt. Beim nächsten Start bitte neu anmelden.", parent=self)
        self.beenden()

    def e_update_einspielen(self):
        """Inhaber: Update-Paket (ZIP) auf den Pi laden – der Pi installiert es selbst, die PCs folgen beim nächsten Start."""
        pfad = filedialog.askopenfilename(parent=self, title="Update-Paket wählen (3D-Druck-Verwaltung-Paket.zip)",
                                          filetypes=[("ZIP-Datei", "*.zip")])
        if not pfad:
            return
        from tkinter import simpledialog
        pw = simpledialog.askstring("Update einspielen", "Zur Sicherheit bitte dein Passwort eingeben:", show="*", parent=self)
        if not pw:
            return
        self.config(cursor="watch")
        self.update_idletasks()
        try:
            r = self.db.update_hochladen(pfad, pw)
        except Exception as ex:
            return fehler(self, ex)
        finally:
            self.config(cursor="")
        UpdateFortschritt(self, self.db, r["version"]).zeigen()
        self._update_pruefen()

    def beenden(self):
        try:
            self.db.con.close()
        finally:
            self.destroy()


def main():
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # scharfe Schrift bei hoher Auflösung
        except Exception:
            pass
    app = App()
    if getattr(app, "db", None):
        app.mainloop()


if __name__ == "__main__":
    main()
