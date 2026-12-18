import glob, json, os, re, sys, threading, time, uuid
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

N = 45
SLOW = float(sys.argv[2]) if len(sys.argv) > 2 else 0.0
IGNORE_TRACING = "ignore-tracing" in sys.argv[3:]  # tests the full-list fallback
CAPTCHA_EVERY = 0
SAMPLES_DIR = None
for arg in sys.argv[3:]:
    if arg.startswith("captcha-every="):
        CAPTCHA_EVERY = int(arg.split("=", 1)[1])
    elif arg.startswith("samples="):
        SAMPLES_DIR = arg.split("=", 1)[1]

PDF = b"%PDF-1.4\n" + b"x" * 300_000
fa = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")

# Known ground-truth labels for samples/*.jpeg (sorted) when testing OCR end-to-end
SAMPLE_GT = [
    "BHJRDVQ", "FP32179", "BGWXHR5", "HJVRYAW",
    "KDI4KS5", "9HXBEFU", "2RGBMCQ", "PQT69GV",
    "FC3NMHN", "QN54XYS", "T33RJNF", "6XJE4Q1",
    "RTPEUYG", "365EEUN", "GC49NI7", "LLU93ER",
    "D6NRILN", "USWWSMI", "C69NS1N", "AWJ9273",
    "22DB63A", "PCV49LD", "R4JGWIM", "QHD3WGH",
    "R72U8TP", "UH5QTP1", "IARQME7", "DGD6167",
    "TA26ITL", "JCIGSPV", "J9A3BJ1", "I5YXB3C",
    "8PY1YN6", "IPSC5HL", "5W82P8D", "G8JKLLR",
    "DB6R7GS", "V81QITA",
]
SAMPLE_ITEMS = []
if SAMPLES_DIR and os.path.isdir(SAMPLES_DIR):
    files = sorted(glob.glob(os.path.join(SAMPLES_DIR, "*.jpeg")))
    for f, gt in zip(files, SAMPLE_GT):
        SAMPLE_ITEMS.append((open(f, "rb").read(), gt))

LOCK = threading.Lock()
REQ_COUNT = 0
BLOCKED = False
TOKENS: dict[str, tuple[bytes, str]] = {}
METRICS = {"429s": 0, "begins": 0, "ends_ok": 0, "ends_400": 0, "connections": 0, "user_agents": set()}


def letter(i):
    t = 1000000 + i
    return {"TracingNo": t, "Symbol": "فولاد", "CompanyName": "فولاد مبارکه",
            "Title": f"گزارش فعالیت ماهانه دوره {i} ماهه منتهی به 1402/{i%12+1:02d}/30 (حسابرسی نشده)".translate(fa),
            "LetterCode": "ن-30", "SentDateTime": f"1402/01/{i%28+1:02d} 10:00:00".translate(fa),
            "PublishDateTime": f"1402/01/{i%28+1:02d} 10:05:00".translate(fa),
            "HasHtml": True, "Url": f"/Reports/Decision.aspx?LetterSerial=S{i}",
            "HasPdf": True, "PdfUrl": f"DownloadFile.aspx?hs=P{i}&ft=1005" if i != 7 else "DownloadFile.aspx?hs=MISSING",
            "HasExcel": i % 2 == 0, "ExcelUrl": f"http://127.0.0.1:{PORT}/excel/E{i}",
            "HasXbrl": False, "HasAttachment": i % 5 == 0,
            "AttachmentUrl": f"/Reports/Attachment.aspx?LetterSerial=S{i}"}


class H(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def setup(self):
        super().setup()
        with LOCK:
            METRICS["connections"] += 1

    def log_message(self, *a):
        pass

    def send(self, code, body, ctype, extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if body:
            self.wfile.write(body)

    def _check_blocked(self):
        global REQ_COUNT, BLOCKED
        if CAPTCHA_EVERY <= 0:
            return False
        with LOCK:
            REQ_COUNT += 1
            if not BLOCKED and REQ_COUNT % CAPTCHA_EVERY == 0:
                BLOCKED = True
            if BLOCKED:
                METRICS["429s"] += 1
                return True
        return False

    def do_POST(self):
        global BLOCKED
        u = urlparse(self.path)
        length = int(self.headers.get("Content-Length") or 0)
        raw = self.rfile.read(length) if length else b""
        with LOCK:
            METRICS["user_agents"].add(self.headers.get("User-Agent", ""))

        if u.path == "/api/ddos/v1/begin":
            token = uuid.uuid4().hex
            with LOCK:
                idx = METRICS["begins"] % len(SAMPLE_ITEMS) if SAMPLE_ITEMS else 0
                METRICS["begins"] += 1
                img_bytes, gt = SAMPLE_ITEMS[idx] if SAMPLE_ITEMS else (b"", "TEST123")
                TOKENS[token] = (img_bytes, gt)
            return self.send(200, json.dumps({"CaptchaToken": token}).encode(), "application/json; charset=utf-8")

        if u.path == "/api/ddos/v1/end":
            data = json.loads(raw.decode("utf-8") or "{}")
            token = data.get("CaptchaToken")
            text = data.get("Captchatext")
            with LOCK:
                entry = TOKENS.get(token)
                if entry and text == entry[1]:
                    BLOCKED = False
                    TOKENS.pop(token, None)
                    METRICS["ends_ok"] += 1
                    return self.send(200, b"", "text/plain")
                METRICS["ends_400"] += 1
            return self.send(400, b"", "text/plain")

        self.send(404, b"nf", "text/plain")

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        with LOCK:
            METRICS["user_agents"].add(self.headers.get("User-Agent", ""))

        if u.path == "/_metrics":
            with LOCK:
                out = dict(METRICS)
                out["user_agents"] = sorted(METRICS["user_agents"])
            return self.send(200, json.dumps(out).encode(), "application/json")

        if u.path.startswith("/api/ddos/v1/Captcha/"):
            token = u.path.rsplit("/", 1)[-1]
            with LOCK:
                entry = TOKENS.get(token)
            if not entry:
                return self.send(404, b"nf", "text/plain")
            return self.send(200, entry[0], "image/jpeg")

        if self._check_blocked():
            return self.send(429, b"The custom error module does not recognize this error.", "text/html")

        if u.path == "/api/search/v2/q":
            p = int(q["PageNumber"][0])
            items = [letter(i) for i in range(N, 0, -1)][(p - 1) * 20:p * 20]
            tr = q.get("TracingNo", ["-1"])[0]
            if tr != "-1" and not IGNORE_TRACING:
                items = [letter(i) for i in range(1, N + 1) if str(1000000 + i) == tr]
                return self.send(200, json.dumps({"Total": len(items), "Page": 1, "Letters": items}).encode(), "application/json")
            return self.send(200, json.dumps({"Total": N, "Page": 3, "Letters": items}).encode(), "application/json")
        if u.path == "/Reports/Decision.aspx":
            return self.send(200, "<html><body>اطلاعیه</body></html>".encode(), "text/html; charset=utf-8")
        if u.path == "/Reports/Attachment.aspx":
            body = ("<table><tr><td>پیوست صورت مالی.pdf</td><td onclick=\"window.open('DownloadFile.aspx?hs=A1&amp;ft=1')\">x</td></tr>"
                    "<tr><td>گزارش حسابرس</td><td><a href='DownloadFile.aspx?hs=A2&amp;ft=2'>d</a></td></tr></table>")
            return self.send(200, body.encode(), "text/html; charset=utf-8")
        if u.path == "/DownloadFile.aspx":
            if "MISSING" in u.query:
                return self.send(404, b"nf", "text/plain")
            rng = self.headers.get("Range")
            start = 0
            if rng:
                start = int(re.match(r"bytes=(\d+)-", rng).group(1))
            body = PDF[start:]
            self.send_response(206 if rng else 200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", "attachment; filename=\"file.pdf\"")
            self.send_header("Content-Length", str(len(body)))
            if rng:
                self.send_header("Content-Range", f"bytes {start}-{len(PDF)-1}/{len(PDF)}")
            self.end_headers()
            try:
                for k in range(0, len(body), 30000):
                    self.wfile.write(body[k:k + 30000])
                    self.wfile.flush()
                    time.sleep(SLOW)
            except (BrokenPipeError, ConnectionResetError):
                pass
            return
        if u.path.startswith("/excel/"):
            return self.send(200, b"xls-bytes", "application/vnd.ms-excel")
        self.send(404, b"nf", "text/plain")


PORT = int(sys.argv[1])
ThreadingHTTPServer(("127.0.0.1", PORT), H).serve_forever()
