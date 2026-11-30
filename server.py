import os, json, time, base64, hashlib, codecs
from urllib.parse import parse_qs
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

USER = "admin"
PASSWORD = "BaseHTTPrequest8080"                 # keng tarqalgan parol, o'zgartirmang
FLAG = "FLAG{yomayo_topdiz}"     # buni o'zgartiring

API = "/api/v1/status-k3"
API2 = "/api/v2/vault-m4"
PANEL = "/internal-7q2"
DASH = PANEL + "/dash"
JS = "/assets/main.js"

API_B64 = base64.b64encode(API.encode()).decode()
API2_ROT = codecs.encode(API2, "rot13")
PANEL_HEX = PANEL.encode().hex()
PWD_MD5 = hashlib.md5(PASSWORD.encode()).hexdigest()
CHALLENGE = hashlib.sha256((FLAG + "c").encode()).hexdigest()[:16]
TOKEN = hashlib.sha256((FLAG + "t").encode()).hexdigest()[:20]
SESSION = hashlib.sha256((FLAG + "s").encode()).hexdigest()[:24]
FLAG_ENC = base64.b64encode(FLAG[::-1].encode()).decode()

JS_CODE = ('// main.js\n'
           'const _e = "' + API_B64 + '";\n'
           'const API = atob(_e);\n'
           'fetch(API, {headers: {"X-Debug": "0"}}).then(r => r.json()).then(d => console.log(d));\n')

STYLE = ("<style>body{background:#0d1117;color:#e6edf3;font-family:sans-serif;"
         "display:flex;flex-direction:column;align-items:center;justify-content:center;"
         "height:100vh;margin:0;text-align:center;padding:0 16px}"
         "input,button{padding:10px;margin:6px;border-radius:6px;"
         "border:1px solid #30363d;background:#161b22;color:#e6edf3}"
         "code{color:#58a6ff;word-break:break-all}"
         ".flag{color:#3fb950;font-family:monospace;font-size:18px;word-break:break-all;"
         "border:1px solid #3fb950;padding:10px 18px;border-radius:8px}</style>")

def page(body, extra_head=""):
    return ("<html><head><meta name='viewport' content='width=device-width,initial-scale=1'>"
            + STYLE + extra_head + "</head><body>" + body + "</body></html>")

HOME = page("<h2>Xush kelibsiz</h2><p>Bu yerda hech narsa yo'q...</p>",
            "<script src='" + JS + "'></script>")
LOGIN = page("<h2>Admin Panel</h2><form method='POST'>"
             "<input name='u' placeholder='login'><br>"
             "<input name='p' type='password' placeholder='parol'><br>"
             "<button>Kirish</button></form>")
NO_TOKEN = page("<h2>⛔ 403</h2><p>Kirish tokeni yo'q yoki xato.</p>")
FAIL = page("<h2>❌ Login yoki parol xato</h2>")
LOGGED = page("<h2>Kirish muvaffaqiyatli</h2><p>Siz oddiy foydalanuvchisiz (role=user).</p>"
              "<p>Flag faqat adminlar uchun: <code>" + DASH + "</code></p>")
DENIED = page("<h2>⛔ Ruxsat yo'q</h2><p>Bu bo'lim faqat adminlar uchun.</p>")
DONE = page("<h2>🏁 Deyarli tugadingiz!</h2><p>Shifrlangan flag:</p>"
            "<div class='flag'>" + FLAG_ENC + "</div>")
NOT_FOUND = page("<h2>404</h2>")

class H(BaseHTTPRequestHandler):
    def send(self, code, body, ctype="text/html; charset=utf-8", headers=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        for k, v in (headers or []):
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body.encode())

    def cookies(self):
        c = SimpleCookie()
        try:
            c.load(self.headers.get("Cookie", ""))
        except Exception:
            pass
        return {k: v.value for k, v in c.items()}

    def token_ok(self):
        return self.headers.get("X-Token") == TOKEN

    def form(self):
        n = int(self.headers.get("Content-Length", 0) or 0)
        raw = self.rfile.read(min(n, 1024)).decode(errors="ignore")
        return parse_qs(raw)

    def do_GET(self):
        p = self.path.split("?")[0].rstrip("/") or "/"
        if p == "/":
            self.send(200, HOME)
        elif p == JS:
            self.send(200, JS_CODE, "application/javascript")
        elif p == API:
            data = {"status": "ok"}
            if self.headers.get("X-Debug") == "1":
                data["debug"] = {"next": API2_ROT}
            self.send(200, json.dumps(data), "application/json")
        elif p == API2:
            self.send(200, json.dumps({"challenge": CHALLENGE, "algo": "sha256",
                                       "difficulty": 5, "submit": "POST nonce"}),
                      "application/json")
        elif p == PANEL:
            self.send(200 if self.token_ok() else 403,
                      LOGIN if self.token_ok() else NO_TOKEN)
        elif p == DASH:
            if not self.token_ok():
                self.send(403, NO_TOKEN)
                return
            c = self.cookies()
            if c.get("session") == SESSION and c.get("role") == "admin":
                self.send(200, DONE)
            else:
                self.send(403, DENIED)
        else:
            self.send(404, NOT_FOUND)

    def do_POST(self):
        p = self.path.split("?")[0].rstrip("/")
        if p == API2:
            nonce = self.form().get("nonce", [""])[0][:40]
            h = hashlib.sha256((CHALLENGE + nonce).encode()).hexdigest()
            if h.startswith("00000"):
                self.send(200, json.dumps({"token": TOKEN, "panel_hex": PANEL_HEX,
                                           "user": USER, "pwd_md5": PWD_MD5}),
                          "application/json")
            else:
                self.send(400, json.dumps({"error": "invalid nonce"}), "application/json")
        elif p == PANEL:
            if not self.token_ok():
                self.send(403, NO_TOKEN)
                return
            f = self.form()
            u = f.get("u", [""])[0]
            pw = f.get("p", [""])[0]
            if u == USER and pw == PASSWORD:
                self.send(200, LOGGED, headers=[
                    ("Set-Cookie", "session=" + SESSION + "; Path=/"),
                    ("Set-Cookie", "role=user; Path=/")])
            else:
                time.sleep(0.5)
                self.send(401, FAIL)
        else:
            self.send(404, NOT_FOUND)

    def log_message(self, *a):
        pass

ThreadingHTTPServer(("0.0.0.0", int(os.environ.get("PORT", 8080))), H).serve_forever()
