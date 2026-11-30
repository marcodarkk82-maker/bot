import os
from http.server import BaseHTTPRequestHandler, HTTPServer

HIDDEN = "/adminpanel"
FLAG = "FLAG{zxr_2026_win}"

STYLE = ("<style>body{background:#0d1117;color:#e6edf3;font-family:sans-serif;"
         "display:flex;flex-direction:column;align-items:center;justify-content:center;"
         "height:100vh;margin:0;text-align:center}input,button{padding:10px;margin:6px;"
         "border-radius:6px;border:1px solid #30363d;background:#161b22;color:#e6edf3}"
         ".flag{color:#3fb950;font-family:monospace;font-size:20px;border:1px solid #3fb950;"
         "padding:10px 18px;border-radius:8px}</style>")

def page(body):
    return ("<html><head><meta name='viewport' content='width=device-width,initial-scale=1'>"
            + STYLE + "</head><body>" + body + "</body></html>")

HOME = page("<h2>Xush kelibsiz</h2><p>Bu yerda hech narsa yo'q...</p>")
LOGIN = page("<h2>Admin Panel</h2><form method='POST'>"
             "<input name='u' placeholder='login'><br>"
             "<input name='p' type='password' placeholder='parol'><br>"
             "<button>Kirish</button></form>")
DONE = page("<h2>🏁 Siz tugattingiz!</h2><div class='flag'>" + FLAG + "</div>")
NOT_FOUND = page("<h2>404</h2>")

class H(BaseHTTPRequestHandler):
    def send(self, code, body):
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(body.encode())

    def do_GET(self):
        p = self.path.split("?")[0].rstrip("/") or "/"
        if p == "/":
            self.send(200, HOME)
        elif p == HIDDEN:
            self.send(200, LOGIN)
        else:
            self.send(404, NOT_FOUND)

    def do_POST(self):
        p = self.path.split("?")[0].rstrip("/")
        self.send(200, DONE) if p == HIDDEN else self.send(404, NOT_FOUND)

    def log_message(self, *a):
        pass

HTTPServer(("0.0.0.0", int(os.environ.get("PORT", 10000))), H).serve_forever()
