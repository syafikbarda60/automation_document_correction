"""Antarmuka web lokal untuk koreksi laprak. Jalankan: python app.py  (atau klik dua kali jalankan.bat)

Hanya bisa diakses dari laptop ini (127.0.0.1); file tidak dikirim ke mana pun.
config.json dibaca ulang tiap pengecekan, jadi ubah poin potongan tidak perlu restart.
"""
import base64
import io
import json
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from koreksi import Koreksi, revisi_dari_nama, save_commented, score

HERE = Path(__file__).parent
MAX_MB = 50


def cek(data, nama, q):
    cfg = json.loads((HERE / "config.json").read_text(encoding="utf-8"))
    revisi = int(q["revisi"][0]) if "revisi" in q else revisi_dari_nama(nama, int(q.get("default", ["0"])[0]))
    k = Koreksi(io.BytesIO(data), cfg)
    issues = k.run()
    counts, pot, rev_pot, nilai = score(issues, revisi, cfg)
    buf = io.BytesIO()
    save_commented(k, issues, buf)
    return {
        "nama": nama, "revisi": revisi, "nilai": nilai, "nilai_awal": cfg["nilai_awal"], "potongan_revisi": rev_pot,
        "aturan": [{"nama": a["nama"], "jumlah": counts[r], "potongan": pot.get(r, 0)} for r, a in cfg["aturan"].items()],
        "kesalahan": [{"aturan": cfg["aturan"][r]["nama"], "pesan": m, "revisi": cfg["aturan"][r].get("revisi", "")}
                      for r, m, _ in issues],
        "docx": base64.b64encode(buf.getvalue()).decode(),
    }


class Handler(BaseHTTPRequestHandler):
    def send(self, code, body, ctype):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        self.send(200, (HERE / "ui.html").read_bytes(), "text/html; charset=utf-8")

    def do_POST(self):
        u = urlparse(self.path)
        n = int(self.headers.get("Content-Length") or 0)
        if u.path != "/cek":
            return self.send(404, b"{}", "application/json")
        if n > MAX_MB * 1024 * 1024:
            return self.send(413, json.dumps({"error": f"File lebih dari {MAX_MB} MB"}).encode(), "application/json")
        q = parse_qs(u.query)
        try:
            res, code = cek(self.rfile.read(n), q.get("nama", ["laporan.docx"])[0], q), 200
        except Exception as e:  # docx rusak / bukan docx
            res, code = {"error": f"Gagal membaca file: {e}"}, 400
        self.send(code, json.dumps(res).encode(), "application/json")

    def log_message(self, *a):
        pass


if __name__ == "__main__":
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", 8765), Handler)
    except OSError:  # port dipakai -> ambil port bebas
        srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    url = f"http://127.0.0.1:{srv.server_address[1]}"
    print(f"Koreksi Laprak berjalan di {url}  (Ctrl+C untuk berhenti)")
    webbrowser.open(url)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
