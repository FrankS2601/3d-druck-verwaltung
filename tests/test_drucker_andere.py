"""Fake-Drucker für Moonraker, PrusaLink (Digest), OctoPrint und Elegoo SDCP – prüft drucker_andere.py."""
import base64, hashlib, json, os, socket, struct, sys, tempfile, threading, time, re
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
sys.path.insert(0, sys.argv[1])
import drucker

PNG = b"\x89PNG\r\n\x1a\n" + b"0" * 50
JPG = b"\xff\xd8\xff\xe0" + b"1" * 100 + b"\xff\xd9"


def jpg(n):
    return b"\xff\xd8\xff\xe0" + bytes([n % 250]) * 200 + b"\xff\xd9"


class Basis(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def antwort(self, code, daten, typ="application/json"):
        b = json.dumps(daten).encode() if not isinstance(daten, bytes) else daten
        self.send_response(code); self.send_header("Content-Type", typ); self.send_header("Content-Length", str(len(b))); self.end_headers()
        self.wfile.write(b)


class Moon(Basis):
    def do_GET(self):
        p = self.path
        if p.startswith("/printer/objects/query"):
            return self.antwort(200, {"result": {"status": {
                "print_stats": {"state": "printing", "filename": "teile/halter_v2.gcode", "print_duration": 1200,
                                "info": {"current_layer": 42, "total_layer": 120}},
                "virtual_sdcard": {"progress": 0.35}, "display_status": {"progress": 0.36},
                "extruder": {"temperature": 214.6, "target": 215}, "heater_bed": {"temperature": 59.8, "target": 60},
                "fan": {"speed": 0.8}, "webhooks": {"state": "ready"}}}})
        if p.startswith("/server/files/metadata"):
            assert "teile%2Fhalter_v2.gcode" in p or "teile/halter_v2.gcode" in p, p
            return self.antwort(200, {"result": {"estimated_time": 3600, "filament_weight_total": 23.456, "filament_type": "PETG;PETG",
                                                 "thumbnails": [{"width": 32, "relative_path": ".thumbs/halter_v2-32x32.png"},
                                                                {"width": 300, "relative_path": ".thumbs/halter_v2-300x300.png"}]}})
        if p.startswith("/server/files/gcodes/teile/.thumbs/halter_v2-300x300.png"):
            return self.antwort(200, PNG, "image/png")
        if p.startswith("/server/webcams/list"):
            return self.antwort(200, {"result": {"webcams": [{"enabled": True, "stream_url": "", "snapshot_url": f"http://127.0.0.1:{KAM_PORT}/snap"}]}})
        self.antwort(404, {"error": p})


class Kam(Basis):
    n = 0
    def do_GET(self):
        if self.path == "/snap":
            Kam.n += 1
            return self.antwort(200, jpg(Kam.n), "image/jpeg")
        if self.path in ("/stream", "/video"):
            self.send_response(200); self.send_header("Content-Type", "multipart/x-mixed-replace; boundary=xx"); self.end_headers()
            try:
                for i in range(50):
                    b = jpg(i)
                    self.wfile.write(b"--xx\r\nContent-Type: image/jpeg\r\nContent-Length: %d\r\n\r\n" % len(b) + b + b"\r\n")
                    self.wfile.flush(); time.sleep(0.1)
            except OSError:
                pass
            return
        self.antwort(404, {})


REALM, NONCE = "Printer API", "abc123"


class Prusa(Basis):
    def pruefen(self):
        a = self.headers.get("Authorization", "")
        if not a.startswith("Digest "):
            return False
        f = dict(re.findall(r'(\w+)="?([^",]+)"?', a[7:]))
        ha1 = hashlib.md5(f"maker:{REALM}:geheim123".encode()).hexdigest()
        ha2 = hashlib.md5(f"GET:{f['uri']}".encode()).hexdigest()
        if "qop" in f:
            soll = hashlib.md5(f"{ha1}:{f['nonce']}:{f['nc']}:{f['cnonce']}:{f['qop']}:{ha2}".encode()).hexdigest()
        else:
            soll = hashlib.md5(f"{ha1}:{f['nonce']}:{ha2}".encode()).hexdigest()
        return soll == f.get("response")

    def do_GET(self):
        if not self.pruefen():
            self.send_response(401)
            self.send_header("WWW-Authenticate", f'Digest realm="{REALM}", nonce="{NONCE}", qop="auth"')
            self.send_header("Content-Length", "0"); self.end_headers(); return
        if self.path == "/api/v1/status":
            return self.antwort(200, {"printer": {"state": "PRINTING", "temp_nozzle": 230.1, "target_nozzle": 230, "temp_bed": 85.2, "target_bed": 85},
                                      "job": {"id": 7, "progress": 61.0, "time_remaining": 1980, "time_printing": 3000}})
        if self.path == "/api/v1/job":
            return self.antwort(200, {"id": 7, "file": {"name": "BOX~1.BGC", "display_name": "box_0.4n_PETG_1h.bgcode", "path": "/usb",
                                                        "refs": {"thumbnail": "/thumb/s/usb/BOX~1.BGC"}}})
        if self.path == "/thumb/s/usb/BOX~1.BGC":
            return self.antwort(200, PNG, "image/png")
        self.antwort(404, {})


class Octo(Basis):
    def do_GET(self):
        if self.headers.get("X-Api-Key") != "OKEY":
            return self.antwort(403, {"error": "Forbidden"})
        if self.path == "/api/job":
            return self.antwort(200, {"state": "Printing", "job": {"file": {"name": "vase.gcode", "path": "vase.gcode"}},
                                      "progress": {"completion": 12.5, "printTimeLeft": 5400}})
        if self.path.startswith("/api/printer"):
            return self.antwort(200, {"temperature": {"tool0": {"actual": 199.0, "target": 200}, "bed": {"actual": 55, "target": 55}}})
        if self.path == "/api/settings":
            return self.antwort(200, {"webcam": {"webcamEnabled": True, "streamUrl": f"http://127.0.0.1:{KAM_PORT}/stream", "snapshotUrl": ""}})
        if self.path == "/api/files/local/vase.gcode":
            return self.antwort(200, {"gcodeAnalysis": {"filament": {"tool0": {"volume": 10.0}}}})
        self.antwort(404, {})


def starte(handler):
    s = ThreadingHTTPServer(("127.0.0.1", 0), handler)
    threading.Thread(target=s.serve_forever, daemon=True).start()
    return s.server_address[1]


# ---- SDCP: UDP-Suche und WebSocket ----
SDCP_LICHT = []


def sdcp_udp(port_holder):
    u = socket.socket(socket.AF_INET, socket.SOCK_DGRAM); u.bind(("127.0.0.1", 0)); port_holder.append(u.getsockname()[1])
    while True:
        d, a = u.recvfrom(100)
        if d == b"M99999":
            u.sendto(json.dumps({"Id": "x", "Data": {"Name": "Centauri Carbon", "MainboardID": "MB0001", "MainboardIP": "127.0.0.1"}}).encode(), a)


def ws_senden(c, text):
    b = text.encode(); kopf = bytes([0x81])
    kopf += bytes([len(b)]) if len(b) < 126 else bytes([126]) + struct.pack("!H", len(b))
    c.sendall(kopf + b)


def ws_lesen(c):
    h = c.recv(2)
    if len(h) < 2:
        raise ConnectionError
    n = h[1] & 0x7F
    if n == 126:
        n = struct.unpack("!H", c.recv(2))[0]
    m = c.recv(4); d = b""
    while len(d) < n:
        d += c.recv(n - len(d))
    return bytes(b ^ m[i % 4] for i, b in enumerate(d)).decode()


def sdcp_ws(lsock, kam_port):
    while True:
        c, _ = lsock.accept()
        def bedienen(c):
            req = b""
            while b"\r\n\r\n" not in req:
                req += c.recv(4096)
            key = re.search(rb"Sec-WebSocket-Key: (\S+)", req).group(1)
            acc = base64.b64encode(hashlib.sha1(key + b"258EAFA5-E914-47DA-95CA-C5AB0DC85B11").digest())
            c.sendall(b"HTTP/1.1 101 Switching Protocols\r\nUpgrade: websocket\r\nConnection: Upgrade\r\nSec-WebSocket-Accept: " + acc + b"\r\n\r\n")
            try:
                while True:
                    m = json.loads(ws_lesen(c))
                    cmd = m["Data"]["Cmd"]
                    assert m["Data"]["MainboardID"] == "MB0001", m
                    if cmd == 0:
                        ws_senden(c, json.dumps({"Status": {"CurrentStatus": [1], "TempOfNozzle": 220.5, "TempTargetNozzle": 220,
                                                            "TempOfHotbed": 60.1, "TempTargetHotbed": 60, "TempOfBox": 31,
                                                            "LightStatus": {"SecondLight": 0},
                                                            "PrintInfo": {"Status": 13, "CurrentLayer": 10, "TotalLayer": 200, "CurrentTicks": 600,
                                                                          "TotalTicks": 4200, "Filename": "Würfel.gcode", "Progress": 14}},
                                                 "MainboardID": "MB0001", "Topic": "sdcp/status/MB0001"}))
                    elif cmd == 403:
                        SDCP_LICHT.append(m["Data"]["Data"])
                    elif cmd == 386:
                        ws_senden(c, json.dumps({"Data": {"Cmd": 386, "Data": {"Ack": 0, "VideoUrl": f"127.0.0.1:{kam_port}/video"}}}))
            except Exception:
                c.close()
        threading.Thread(target=bedienen, args=(c,), daemon=True).start()


KAM_PORT = starte(Kam)
mp, pp, op = starte(Moon), starte(Prusa), starte(Octo)
udp = []
threading.Thread(target=sdcp_udp, args=(udp,), daemon=True).start()
ls = socket.socket(); ls.bind(("127.0.0.1", 0)); ls.listen(5)
threading.Thread(target=sdcp_ws, args=(ls, KAM_PORT), daemon=True).start()
time.sleep(0.3)
import drucker_andere
_alt_suchen = drucker_andere.sdcp_suchen
def _suchen(ip, timeout=3):
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM); s.settimeout(timeout)
    s.sendto(b"M99999", (ip, udp[0])); d, _ = s.recvfrom(65536); s.close()
    d = json.loads(d); return {"id": d["Data"]["MainboardID"], "name": d["Data"]["Name"]}
drucker_andere.sdcp_suchen = _suchen

ordner = tempfile.mkdtemp()
liste = [
    {"name": "Voron", "typ": "moonraker", "ip": f"127.0.0.1:{mp}"},
    {"name": "MK4", "typ": "prusalink", "ip": f"127.0.0.1:{pp}", "benutzer": "maker", "code": "geheim123"},
    {"name": "Ender", "typ": "octoprint", "ip": f"127.0.0.1:{op}", "code": "OKEY"},
    {"name": "Centauri", "typ": "sdcp", "ip": f"127.0.0.1:{ls.getsockname()[1]}"},
]
gespeichert = drucker.speichere(ordner, liste)
print("gespeichert:", json.dumps(drucker.ohne_codes(gespeichert), ensure_ascii=False))
# Code leer lassen = alter bleibt
liste2 = [dict(d, code="") for d in liste]
g2 = drucker.speichere(ordner, liste2)
assert g2[1]["code"] == "geheim123" and g2[2]["code"] == "OKEY", g2
# Fehlermeldungen
for falsch, erwartet in (({"name": "X", "typ": "octoprint", "ip": "1.2.3.4"}, "API-Schlüssel"),
                         ({"name": "B", "ip": "1.2.3.4", "code": "12345678"}, "Seriennummer")):
    try:
        drucker.speichere(tempfile.mkdtemp(), [falsch]); print("FEHLT Fehler", falsch)
    except ValueError as e:
        assert erwartet in str(e), e; print("ok Fehler:", e)

park = drucker.Druckerpark(ordner, log=lambda t: print("LOG", t))
time.sleep(7)
for z in park.zustaende():
    kurz = {k: z.get(k) for k in ("name", "typ", "verbunden", "fehler", "status", "status_text", "datei", "prozent", "rest_min",
                                   "schicht", "schichten", "duese", "bett", "licht", "kamera", "vorschau", "druck_gramm", "kammer")}
    print(json.dumps(kurz, ensure_ascii=False))
z = {d["name"]: d for d in park.zustaende()}
assert all(d["verbunden"] for d in z.values()), z
assert z["Voron"]["prozent"] == 36 and z["Voron"]["rest_min"] == 40 and z["Voron"]["datei"] == "halter_v2", z["Voron"]
assert z["Voron"]["vorschau"] and z["Voron"]["druck_gramm"] == 23.5 and z["Voron"]["kamera"]
assert z["MK4"]["status"] == "RUNNING" and z["MK4"]["rest_min"] == 33 and z["MK4"]["vorschau"], z["MK4"]
assert z["Ender"]["prozent"] == 12 and z["Ender"]["kamera"] and z["Ender"]["druck_gramm"] == 12.4, z["Ender"]
assert z["Centauri"]["status"] == "RUNNING" and z["Centauri"]["rest_min"] == 60 and z["Centauri"]["datei"] == "Würfel", z["Centauri"]
assert park.vorschau(0) == PNG and park.vorschau(1) == PNG
# Kamera
for nr in (0, 2, 3):
    live = park.kamera_live(nr)
    n, b = live.warte(live.nummer, timeout=8)
    n2, b2 = live.warte(n, timeout=8)
    assert b.startswith(b"\xff\xd8") and b2.startswith(b"\xff\xd8") and n2 > n, (nr, n, n2)
    print("Kamera", nr, "ok", n, n2, len(b))
try:
    park.kamera_live(1); print("FEHLT: MK4 ohne Kamera")
except ValueError as e:
    print("ok MK4 ohne Kamera:", e)
# Licht
park.licht(3, True); time.sleep(0.5)
assert SDCP_LICHT and SDCP_LICHT[-1] == {"LightStatus": {"SecondLight": 1}}, SDCP_LICHT
try:
    park.licht(0, True); print("FEHLT: Licht Moonraker")
except ValueError as e:
    print("ok Licht Moonraker:", e)
# falscher Schlüssel → klare Meldung
drucker.speichere(ordner, [{"name": "Ender", "typ": "octoprint", "ip": f"127.0.0.1:{op}", "code": "FALSCH"}])
park.neu_laden(); time.sleep(2.5)
print("falscher Key:", park.zustaende()[0]["fehler"])
assert "Anmeldung abgelehnt" in park.zustaende()[0]["fehler"]
# alter Bambu-Eintrag ohne typ
drucker.konfig_datei(ordner).write_text(json.dumps([{"name": "P1S", "ip": "127.0.0.1:1", "seriennr": "01P00A1", "code": "12345678"}]))
park.neu_laden(); time.sleep(1)
print("bambu alt:", drucker.ohne_codes(drucker.lade(ordner)), park.zustaende()[0]["status"])
park.stunden_speichern()
print("ALLES OK")
