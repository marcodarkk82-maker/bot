import os, base64
from urllib.parse import parse_qs
from http.server import BaseHTTPRequestHandler, HTTPServer

HIDDEN = "/vault-x7k2"
USER = "admin"
PASSWORD = "Kv9-pass-2026"          # o'zgartiring
FLAG = "FLAG{zxr_2026_v2}"  # o'zgartiring
B64 = base64.b64encode(HIDDEN.encode()).decode()

STYLE = ("<style>body{background:#0d1117;color:#e6edf3;font-family:sans-serif;"
         "display:flex;flex-direction:column;align-items:center;justify-content:center;"
         "height:100vh;margin:0;text-align:center;padding:0 16px}"
         "input,button{padding:10px;margin:6px;border-radius:6px;"
         "border:1px solid #30363d;background:#161b22;color:#e6edf3}"
         "code{color:#58a6ff;word-break:break-all}"
         ".flag{color:#3fb950;font-family:monospace;font-size:20px;"
         "border:1px solid #3fb950;padding:10px 18px;border-radius:8px}</style>")

def page(body):
    return ("<html><head><meta name='viewport' content='width=device-width,initial-scale=1'>"
            + STYLE + "</head><body>" + body + "</body></html>")

HOME = page("<h2>Xush kelibsiz</h2><p>Bu yerda hech narsa yo'q...</p>"
            "<!-- eslatma: robots.txt ni tekshirdingizmi? -->")
NOTES = page("<h2>Eski eslatmalar (2019)</h2>"
             f"<p>Panel manzili kodlangan: <code>{B64}</code></p>"
             f"<p>Login: <code>{USER}</code></p>"
             "<p>Parol zaxira sarlavhasida qoldirilgan.</p>")
LOGIN = page("<h2>Admin Panel</h2><form method='POST'>"
             "<input name='u' placeholder='login'><br>"
             "<input name='p' type='password' placeholder='parol'><br>"
             "<button>Kirish</button></form>")
FAIL = page("<h2>❌ Login yoki parol xato</h2><a href='" + HIDDEN + "'>Qayta urinish</a>")
DONE = page("<h2>🏁 Siz tugattingiz!</h2><div class='flag'>" + FLAG + "</div>")
NOT_FOUND = page("<h2>404</h2>")

class H(BaseHTTPRequestHandler):
    def send(self, code, body, ctype="text/html; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body.encode())

    def do_GET(self):
        p = self.path.split("?")[0].rstrip("/") or "/"
        if p == "/":
            self.send(200, HOME)
        elif p == "/robots.txt":
            self.send(200, "User-agent: *\nDisallow: /notes-2019\n", "text/plain")
        elif p == "/notes-2019":
            self.send(200, NOTES, extra={"X-Backup-Pass": PASSWORD})
        elif p == HIDDEN:
            self.send(200, LOGIN)
        else:
            self.send(404, NOT_FOUND)

    def do_POST(self):
        p = self.path.split("?")[0].rstrip("/")
        if p != HIDDEN:
            self.send(404, NOT_FOUND)
            return
        n = int(self.headers.get("Content-Length", 0))
        data = parse_qs(self.rfile.read(min(n, 1024)).decode(errors="ignore"))
        u = data.get("u", [""])[0]
        pw = data.get("p", [""])[0]
        if u == USER and pw == PASSWORD:
            self.send(200, DONE)
        else:
            self.send(401, FAIL)

    def log_message(self, *a):
        pass

HTTPServer(("0.0.0.0", int(os.environ.get("PORT", 8080))), H).serve_forever()
