import json, re, sys, time
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

N = 45
SLOW = float(sys.argv[2]) if len(sys.argv) > 2 else 0.0
IGNORE_TRACING = len(sys.argv) > 3 and sys.argv[3] == "ignore-tracing"  # tests the full-list fallback
PDF = b"%PDF-1.4\n" + b"x" * 300_000
fa = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")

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
    def log_message(self, *a): pass
    def send(self, code, body, ctype, extra=None):
        self.send_response(code); self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items(): self.send_header(k, v)
        self.end_headers(); self.wfile.write(body)
    def do_GET(self):
        u = urlparse(self.path); q = parse_qs(u.query)
        if u.path == "/api/search/v2/q":
            p = int(q["PageNumber"][0]); items = [letter(i) for i in range(N, 0, -1)][(p-1)*20:p*20]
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
            if "MISSING" in u.query: return self.send(404, b"nf", "text/plain")
            rng = self.headers.get("Range"); start = 0
            if rng: start = int(re.match(r"bytes=(\d+)-", rng).group(1))
            body = PDF[start:]
            self.send_response(206 if rng else 200); self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Disposition", "attachment; filename=\"file.pdf\"")
            self.send_header("Content-Length", str(len(body)))
            if rng: self.send_header("Content-Range", f"bytes {start}-{len(PDF)-1}/{len(PDF)}")
            self.end_headers()
            try:
                for k in range(0, len(body), 30000):
                    self.wfile.write(body[k:k+30000]); self.wfile.flush(); time.sleep(SLOW)
            except (BrokenPipeError, ConnectionResetError): pass
            return
        if u.path.startswith("/excel/"):
            return self.send(200, b"xls-bytes", "application/vnd.ms-excel")
        self.send(404, b"nf", "text/plain")

PORT = int(sys.argv[1])
ThreadingHTTPServer(("127.0.0.1", PORT), H).serve_forever()
