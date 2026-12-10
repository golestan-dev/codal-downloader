#!/usr/bin/env python3
"""
codal_downloader.py
-------------------
Download every Codal (codal.ir) announcement of one symbol, together with all of
its files (HTML page, PDF, Excel, XBRL and every attachment).

All settings (including the symbol) live in a TOML config file, so no Persian
text has to be typed in the terminal. See config.example.toml.

Layout on disk (the output folder defaults to the symbol name):

    <symbol>/
        1402-01-31 - <announcement title> [1234567]/
            letter.html
            pdf.pdf
            excel.xls
            attachment_01_<description>.pdf
            _info.json            <- written LAST; marks the announcement as complete
        index.csv                 <- overview of everything downloaded (opens in Excel)
        download.log

Resume / skip logic (no database, only what is on disk):
  * An announcement whose folder contains `_info.json` is complete and is skipped.
  * Each file is first written as `<name>.part`; it is renamed only when finished.
    A leftover `.part` is resumed (HTTP Range) on the next run.
  * Finished files inside an incomplete folder are not downloaded again.

Usage:
    pip install -r requirements.txt
    python codal_downloader.py                     # reads ./config.toml
    python codal_downloader.py -c my_config.toml

Press Ctrl+C at any time to pause; run the same command again to resume.
"""

from __future__ import annotations

import argparse
import concurrent.futures as cf
import csv
import glob
import html as html_lib
import json
import logging
import os
import random
import re
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urljoin, urlparse

try:
    import requests
    from bs4 import BeautifulSoup
except ImportError:  # pragma: no cover
    sys.stderr.write("Missing packages. Install them with:\n  pip install -r requirements.txt\n")
    sys.exit(2)

try:
    import tomllib  # Python 3.11+
except ModuleNotFoundError:  # pragma: no cover
    try:
        import tomli as tomllib  # Python 3.9 / 3.10
    except ModuleNotFoundError:
        tomllib = None

SEARCH_URL = "https://search.codal.ir/api/search/v2/q"
SITE_URL = "https://codal.ir/"

DEFAULT_CONFIG = "config.toml"
INFO_FILE = "_info.json"
SCAN_MARKER = "_full_scan_complete"
CHUNK_SIZE = 64 * 1024
TITLE_MAX_LEN = 110  # keeps paths short enough for Windows
DESC_MAX_LEN = 60

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)

PERSIAN_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
ARABIC_TO_PERSIAN = str.maketrans({"ي": "ی", "ك": "ک", "ى": "ی"})
INVALID_FS_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')

CONTENT_TYPE_EXT = {
    "application/pdf": ".pdf",
    "application/vnd.ms-excel": ".xls",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx",
    "application/msword": ".doc",
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
    "application/zip": ".zip",
    "application/x-zip-compressed": ".zip",
    "application/x-rar-compressed": ".rar",
    "application/vnd.rar": ".rar",
    "application/xml": ".xml",
    "text/xml": ".xml",
    "text/html": ".html",
    "text/plain": ".txt",
    "image/jpeg": ".jpg",
    "image/png": ".png",
    "image/tiff": ".tif",
}

log = logging.getLogger("codal")


# --------------------------------------------------------------------------- #
# Errors
# --------------------------------------------------------------------------- #
class Interrupted(Exception):
    """User pressed Ctrl+C; stop as fast as possible."""


class Unavailable(Exception):
    """The server says the file does not exist / cannot be served. Not retried next run."""


class TransientFailure(Exception):
    """Network problem or throttling that did not clear up. Retried on the next run."""


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def ascii_safe(text: object) -> str:
    """Make text safe for terminals that cannot show Persian."""
    s = str(text).translate(PERSIAN_DIGITS).replace("ن", "N")
    return s.encode("ascii", "replace").decode("ascii")


def sanitize(name: str, max_len: int) -> str:
    name = INVALID_FS_CHARS.sub(" ", name or "")
    name = re.sub(r"\s+", " ", name).strip().rstrip(". ")
    if len(name) > max_len:
        name = name[:max_len].rstrip(". ")
    return name or "untitled"


def letter_date(letter: dict) -> str:
    raw = (letter.get("PublishDateTime") or letter.get("SentDateTime") or "").translate(PERSIAN_DIGITS)
    day = raw.split(" ")[0].strip()
    return day.replace("/", "-") if day else "0000-00-00"


def folder_name(letter: dict) -> str:
    title = sanitize(letter.get("Title") or "", TITLE_MAX_LEN)
    return f"{letter_date(letter)} - {title} [{letter.get('TracingNo')}]"


def backoff(attempt: int, base: float = 2.0, cap: float = 120.0) -> float:
    return min(cap, base * (2 ** (attempt - 1))) * random.uniform(0.8, 1.2)


def short_url(url: str) -> str:
    p = urlparse(url)
    return f"{p.netloc}{p.path}"


def filename_from_disposition(cd: str) -> str | None:
    if not cd:
        return None
    m = re.search(r"filename\*\s*=\s*([^']*)'[^']*'([^;]+)", cd, re.I)
    if m:
        return unquote(m.group(2).strip().strip('"'), encoding=(m.group(1) or "utf-8"), errors="replace")
    m = re.search(r'filename\s*=\s*"?([^";]+)"?', cd, re.I)
    if m:
        name = m.group(1).strip()
        try:  # servers often send UTF-8 bytes that requests decodes as latin-1
            name = name.encode("latin-1").decode("utf-8")
        except (UnicodeEncodeError, UnicodeDecodeError):
            pass
        return unquote(name)
    return None


def guess_extension(resp: requests.Response) -> tuple[str, str | None]:
    original = filename_from_disposition(resp.headers.get("Content-Disposition", ""))
    if original:
        ext = os.path.splitext(original)[1].lower()
        if re.fullmatch(r"\.[a-z0-9]{1,6}", ext):
            return ext, original
    ctype = resp.headers.get("Content-Type", "").split(";")[0].strip().lower()
    if ctype in CONTENT_TYPE_EXT:
        return CONTENT_TYPE_EXT[ctype], original
    ext = os.path.splitext(urlparse(resp.url).path)[1].lower()
    if re.fullmatch(r"\.[a-z0-9]{1,6}", ext) and ext not in (".aspx", ".asp", ".php"):
        return ext, original
    return ".bin", original


def find_finished_file(folder: Path, key: str) -> Path | None:
    for p in folder.glob(glob.escape(key) + ".*"):
        if p.suffix != ".part" and p.name == key + p.suffix and p.is_file():
            return p
    return None


def candidate_urls(link: str, page_url: str | None = None) -> list[str]:
    """Codal mixes relative links; try the most likely absolute forms in order."""
    if not link:
        return []
    if link.startswith(("http://", "https://")):
        return [link]
    out = []
    if page_url:
        out.append(urljoin(page_url, link))
    out.append(urljoin(SITE_URL, link))
    out.append(urljoin(urljoin(SITE_URL, "Reports/"), link.lstrip("/")))
    return list(dict.fromkeys(out))


# --------------------------------------------------------------------------- #
# Throttle shared by all workers
# --------------------------------------------------------------------------- #
class Throttle:
    """A polite delay between requests, plus a global pause when the server pushes back."""

    def __init__(self, delay: float):
        self.delay = delay
        self.lock = threading.Lock()
        self.resume_at = 0.0

    def wait(self, stop: threading.Event) -> None:
        while True:
            with self.lock:
                remaining = self.resume_at - time.monotonic()
            if remaining <= 0:
                break
            if stop.wait(min(remaining, 1.0)):
                raise Interrupted()
        if self.delay > 0 and stop.wait(self.delay * random.uniform(0.5, 1.5)):
            raise Interrupted()

    def pause_all(self, seconds: float) -> None:
        with self.lock:
            self.resume_at = max(self.resume_at, time.monotonic() + seconds)


# --------------------------------------------------------------------------- #
# Downloader
# --------------------------------------------------------------------------- #
class Stats:
    def __init__(self):
        self.lock = threading.Lock()
        self.downloaded = self.skipped = self.failed = self.files = self.unavailable = 0
        self.processed = 0

    def add(self, **kw) -> int:
        with self.lock:
            for k, v in kw.items():
                setattr(self, k, getattr(self, k) + v)
            return self.processed


class CodalDownloader:
    def __init__(self, cfg: "Config"):
        self.symbol = cfg.symbol
        self.out_dir = cfg.output_dir
        self.workers = cfg.workers
        self.retries = cfg.retries
        self.timeout = (15, cfg.timeout)
        self.quick = cfg.quick
        self.max_pages = cfg.max_pages
        self.main_only = cfg.main_only
        self.skip_kinds = set(cfg.skip)
        self.search_url = cfg.search_url
        global SITE_URL
        SITE_URL = cfg.site_url

        self.stop = threading.Event()
        self.throttle = Throttle(cfg.delay)
        self.stats = Stats()
        self.total_letters = 0
        self._local = threading.local()
        self._map_lock = threading.Lock()
        self.existing: dict[str, Path] = {}
        self.executor: cf.ThreadPoolExecutor | None = None

    # ---------------- HTTP ---------------- #
    def _session(self) -> requests.Session:
        s = getattr(self._local, "session", None)
        if s is None:
            s = requests.Session()
            s.headers.update({"User-Agent": USER_AGENT, "Referer": SITE_URL, "Accept-Language": "fa,en;q=0.8"})
            adapter = requests.adapters.HTTPAdapter(pool_connections=4, pool_maxsize=4)
            s.mount("https://", adapter)
            s.mount("http://", adapter)
            self._local.session = s
        return s

    def _sleep(self, seconds: float) -> None:
        if self.stop.wait(seconds):
            raise Interrupted()

    def get(self, url, *, params=None, headers=None, stream=False, expect_json=False, what="request"):
        """GET with retries. Returns Response (or parsed JSON when expect_json=True)."""
        attempt = 0
        server_errors = 0
        while True:
            attempt += 1
            if self.stop.is_set():
                raise Interrupted()
            self.throttle.wait(self.stop)
            try:
                r = self._session().get(url, params=params, headers=headers, stream=stream, timeout=self.timeout)
            except requests.RequestException as e:
                if attempt >= self.retries:
                    raise TransientFailure(f"network error ({e.__class__.__name__}) after {attempt} attempts")
                wait = backoff(attempt)
                log.warning("Network error during %s (%s) - attempt %d/%d, retrying in %.0fs. "
                            "Check your internet connection.", what, e.__class__.__name__, attempt, self.retries, wait)
                self._sleep(wait)
                continue

            code = r.status_code
            blocked = code in (403, 429)
            data = None
            if code == 200 and expect_json:
                try:
                    data = r.json()
                except ValueError:
                    blocked = True  # HTML instead of JSON: usually the captcha / rate-limit page
            if blocked:
                r.close()
                if attempt >= self.retries:
                    raise TransientFailure("server keeps refusing requests (rate limit or captcha)")
                wait = backoff(attempt, base=20, cap=300)
                self.throttle.pause_all(wait)
                log.warning("Server is throttling us during %s (HTTP %s%s). All workers pause for %.0fs. "
                            "If this repeats, lower --workers or raise --delay.",
                            what, code, ", non-JSON reply" if code == 200 else "", wait)
                continue
            if code >= 500:
                r.close()
                server_errors += 1
                if server_errors >= 3:
                    raise Unavailable(f"HTTP {code} (server error, repeated)")
                wait = backoff(attempt)
                log.warning("Server error HTTP %s during %s, retrying in %.0fs.", code, what, wait)
                self._sleep(wait)
                continue
            if code == 416:
                return r
            if code >= 400:
                r.close()
                raise Unavailable(f"HTTP {code}")
            return data if expect_json else r

    def get_first(self, urls: list[str], **kw):
        last: Exception = Unavailable("no URL")
        for u in urls:
            try:
                return self.get(u, **kw)
            except Unavailable as e:
                last = e
        raise last

    # ---------------- Listing ---------------- #
    def fetch_page(self, page: int) -> dict:
        params = {
            "Audited": "true", "AuditorRef": "-1", "Category": "-1",
            "Childs": "false" if self.main_only else "true",
            "CompanyState": "-1", "CompanyType": "-1",
            "Consolidatable": "true", "IsNotAudited": "false", "Length": "-1",
            "LetterType": "-1", "Mains": "true", "NotAudited": "true",
            "NotConsolidatable": "true", "PageNumber": str(page), "Publisher": "false",
            "Symbol": self.symbol, "TracingNo": "-1", "search": "true",
        }
        headers = {"Accept": "application/json, text/plain, */*", "Origin": SITE_URL.rstrip("/")}
        return self.get(self.search_url, params=params, headers=headers,
                        expect_json=True, what=f"listing page {page}")

    # ---------------- Disk state ---------------- #
    def scan_existing(self) -> None:
        pat = re.compile(r"\[(\d+)\]$")
        for d in self.out_dir.iterdir():
            if d.is_dir():
                m = pat.search(d.name)
                if m:
                    self.existing[m.group(1)] = d

    def ensure_gitignore(self) -> None:
        """Keep downloaded data out of git, even when the output folder is inside a repository."""
        gi = self.out_dir / ".gitignore"
        if not gi.exists():
            try:
                gi.write_text("# Created by codal_downloader: keep downloaded data out of git.\n*\n",
                              encoding="utf-8")
            except OSError as e:
                log.warning("Could not create .gitignore in the output folder: %s", e)

    def is_complete(self, tracing: str) -> bool:
        with self._map_lock:
            d = self.existing.get(tracing)
        return bool(d and (d / INFO_FILE).exists())

    # ---------------- One announcement ---------------- #
    def build_items(self, letter: dict) -> list[dict]:
        items = []
        if letter.get("HasHtml") and letter.get("Url") and "html" not in self.skip_kinds:
            items.append({"kind": "html", "key": "letter", "urls": candidate_urls(letter["Url"])})
        if letter.get("HasPdf") and letter.get("PdfUrl") and "pdf" not in self.skip_kinds:
            items.append({"kind": "pdf", "key": "pdf", "urls": candidate_urls(letter["PdfUrl"])})
        if letter.get("HasExcel") and letter.get("ExcelUrl") and "excel" not in self.skip_kinds:
            items.append({"kind": "excel", "key": "excel", "urls": candidate_urls(letter["ExcelUrl"])})
        if letter.get("HasXbrl") and letter.get("XbrlUrl") and "xbrl" not in self.skip_kinds:
            items.append({"kind": "xbrl", "key": "xbrl", "urls": candidate_urls(letter["XbrlUrl"])})
        return items

    def attachment_items(self, letter: dict, tag: str) -> list[dict]:
        if not letter.get("HasAttachment") or "attachment" in self.skip_kinds:
            return []
        link = letter.get("AttachmentUrl")
        if not link:
            return []
        resp = self.get_first(candidate_urls(link), what=f"{tag} attachment list")
        page_url = resp.url
        resp.encoding = resp.encoding or "utf-8"
        soup = BeautifulSoup(resp.text, "html.parser")
        resp.close()

        found, seen = [], set()
        for el in soup.find_all(True):
            for attr in ("href", "onclick"):
                val = el.get(attr)
                if not val:
                    continue
                m = re.search(r"((?:https?://[^'\"\s]+/)?DownloadFile\.aspx\?[^'\"\s)]+)", val, re.I)
                if not m:
                    continue
                href = html_lib.unescape(m.group(1))
                if href in seen:
                    continue
                seen.add(href)
                row = el.find_parent("tr") or el
                desc = " ".join(row.get_text(" ", strip=True).split())
                found.append((href, desc))

        items = []
        for i, (href, desc) in enumerate(found, 1):
            clean = sanitize(desc, DESC_MAX_LEN).replace(".", "-")
            key = f"attachment_{i:02d}" + (f"_{clean}" if clean != "untitled" else "")
            items.append({"kind": "attachment", "key": key, "urls": candidate_urls(href, page_url),
                          "description": desc})
        if not items:
            log.warning("%s: marked as having attachments but none were found on the attachment page.", tag)
        return items

    def download_file(self, item: dict, folder: Path, tag: str) -> dict:
        key, kind = item["key"], item["kind"]
        result = {"kind": kind, "key": key, "url": item["urls"][0] if item["urls"] else None}
        if item.get("description"):
            result["description"] = item["description"]

        done = find_finished_file(folder, key)
        if done:
            result.update(status="ok", file=done.name, size=done.stat().st_size, note="already on disk")
            return result

        part = folder / f"{key}.part"
        for attempt in range(1, self.retries + 1):
            offset = part.stat().st_size if part.exists() else 0
            headers = {"Range": f"bytes={offset}-"} if offset else None
            r = self.get_first(item["urls"], headers=headers, stream=True, what=f"{tag} {kind}")
            result["url"] = r.url
            with r:
                if r.status_code == 416:
                    part.unlink(missing_ok=True)
                    continue
                if offset and r.status_code == 206:
                    mode = "ab"
                    log.info("%s: resuming %s from %.1f KB.", tag, kind, offset / 1024)
                else:
                    if offset:
                        log.info("%s: server does not support resume for %s; restarting it.", tag, kind)
                    mode, offset = "wb", 0
                expected = None
                if r.status_code == 206:
                    m = re.search(r"/(\d+)$", r.headers.get("Content-Range", ""))
                    expected = int(m.group(1)) if m else None
                elif r.headers.get("Content-Length", "").isdigit() and "gzip" not in r.headers.get("Content-Encoding", ""):
                    expected = int(r.headers["Content-Length"])

                ext, original = (".html", None) if kind == "html" else guess_extension(r)
                ctype = r.headers.get("Content-Type", "").lower()
                if kind == "pdf" and "text/html" in ctype:
                    raise Unavailable("server returned a web page instead of the PDF")

                try:
                    with open(part, mode) as f:
                        for chunk in r.iter_content(CHUNK_SIZE):
                            if self.stop.is_set():
                                raise Interrupted()
                            if chunk:
                                f.write(chunk)
                except requests.RequestException as e:
                    wait = backoff(attempt)
                    log.warning("%s: transfer of %s broke (%s); will resume in %.0fs.",
                                tag, kind, e.__class__.__name__, wait)
                    self._sleep(wait)
                    continue

            size = part.stat().st_size
            if expected is not None and size < expected:
                log.warning("%s: %s incomplete (%d of %d bytes); resuming.", tag, kind, size, expected)
                continue
            if size == 0:
                part.unlink(missing_ok=True)
                raise Unavailable("server returned an empty file")
            final = folder / f"{key}{ext}"
            os.replace(part, final)
            result.update(status="ok", file=final.name, size=size)
            if original:
                result["original_name"] = original
            return result
        raise TransientFailure(f"could not finish {kind} after {self.retries} attempts")

    def process_letter(self, letter: dict) -> str:
        tracing = str(letter.get("TracingNo"))
        tag = f"Letter {tracing} ({letter_date(letter)}, {ascii_safe(letter.get('LetterCode') or '-')})"
        with self._map_lock:
            folder = self.existing.get(tracing)
            if folder is None:
                folder = self.out_dir / folder_name(letter)
                self.existing[tracing] = folder
        if (folder / INFO_FILE).exists():
            self.stats.add(skipped=1, processed=1)
            return "skipped"

        folder.mkdir(parents=True, exist_ok=True)
        results, failed = [], []
        try:
            items = self.build_items(letter)
            try:
                items += self.attachment_items(letter, tag)
            except (Unavailable, TransientFailure) as e:
                failed.append(f"attachment list: {e}")

            for item in items:
                try:
                    res = self.download_file(item, folder, tag)
                    results.append(res)
                except Unavailable as e:
                    log.warning("%s: %s is not available on the server (%s); skipping it permanently.",
                                tag, item["key"], e)
                    results.append({"kind": item["kind"], "key": item["key"], "status": "unavailable",
                                    "url": item["urls"][0] if item["urls"] else None, "note": str(e)})
                    self.stats.add(unavailable=1)
                except TransientFailure as e:
                    failed.append(f"{item['key']}: {e}")
        except Interrupted:
            raise

        n = self.stats.add(processed=1)
        progress = f"[{n}/{self.total_letters}]" if self.total_letters else f"[{n}]"
        if failed:
            self.stats.add(failed=1)
            log.error("%s %s: INCOMPLETE - %s. It will be retried on the next run.", progress, tag, "; ".join(failed))
            return "failed"

        info = {
            "tracing_no": letter.get("TracingNo"),
            "title": letter.get("Title"),
            "symbol": letter.get("Symbol"),
            "company": letter.get("CompanyName"),
            "letter_code": letter.get("LetterCode"),
            "sent": letter.get("SentDateTime"),
            "published": letter.get("PublishDateTime"),
            "page_url": candidate_urls(letter.get("Url") or "")[:1] or None,
            "files": results,
            "downloaded_at": datetime.now().isoformat(timespec="seconds"),
            "raw": letter,
        }
        tmp = folder / (INFO_FILE + ".tmp")
        tmp.write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, folder / INFO_FILE)

        got = sum(1 for r in results if r.get("status") == "ok")
        self.stats.add(downloaded=1, files=got)
        log.info("%s %s: done, %d file(s) saved.", progress, tag, got)
        return "done"

    def _safe_process(self, letter: dict) -> str:
        try:
            return self.process_letter(letter)
        except Interrupted:
            return "interrupted"
        except Exception:  # never let one bad announcement kill the run
            log.exception("Unexpected error on letter %s; it will be retried next run.", letter.get("TracingNo"))
            self.stats.add(failed=1, processed=1)
            return "failed"

    # ---------------- Main loop ---------------- #
    def _drain(self, futures: set, limit: int) -> set:
        while len(futures) > limit:
            done, futures = cf.wait(futures, timeout=0.5, return_when=cf.FIRST_COMPLETED)
        return futures

    def run(self) -> int:
        self.out_dir.mkdir(parents=True, exist_ok=True)
        self.ensure_gitignore()
        self.scan_existing()
        marker = self.out_dir / SCAN_MARKER
        log.info("Output folder: %s", ascii_safe(self.out_dir.resolve()))
        log.info("Found %d announcement folder(s) already on disk. Workers: %d.", len(self.existing), self.workers)

        self.executor = cf.ThreadPoolExecutor(max_workers=self.workers, thread_name_prefix="worker")
        futures: set = set()
        seen: set[str] = set()
        page, total_pages, exit_code = 1, None, 0
        reached_end = False

        while True:
            try:
                data = self.fetch_page(page)
            except (TransientFailure, Unavailable) as e:
                log.error("Could not load listing page %d: %s. Stopping the listing; run again later to continue.",
                          page, e)
                exit_code = 1
                break
            letters = data.get("Letters") or []
            if total_pages is None:
                total_pages = int(data.get("Page") or 0)
                self.total_letters = int(data.get("Total") or 0)
                if not letters:
                    log.error("No announcements found for this symbol. Check the 'symbol' value in the config file "
                              "(Persian letters, exactly as shown on codal.ir).")
                    exit_code = 1
                    break
                log.info("Codal reports %d announcement(s) on %d page(s).", self.total_letters, total_pages)
            if not letters:
                reached_end = True
                break

            new = 0
            for letter in letters:
                t = str(letter.get("TracingNo"))
                if t in seen:
                    continue
                seen.add(t)
                if self.is_complete(t):
                    self.stats.add(skipped=1, processed=1)
                    continue
                futures.add(self.executor.submit(self._safe_process, letter))
                new += 1
            log.info("Listing page %d/%d: %d announcement(s), %d to download, %d already complete.",
                     page, total_pages, len(letters), new, len(letters) - new)

            if self.quick and marker.exists() and new == 0:
                log.info("--quick: this whole page is already on disk and an earlier run finished a full scan, "
                         "so older pages are skipped.")
                break
            if (total_pages and page >= total_pages) or (self.max_pages and page >= self.max_pages):
                reached_end = bool(total_pages and page >= total_pages)
                break
            page += 1
            futures = self._drain(futures, self.workers * 4)  # don't run too far ahead of the downloads

        self._drain(futures, 0)
        self.executor.shutdown(wait=True)

        if self.stats.failed:
            exit_code = 1
        if reached_end and not self.stats.failed and exit_code == 0:
            marker.write_text(datetime.now().isoformat(timespec="seconds"), encoding="utf-8")
        return exit_code

    def shutdown_after_interrupt(self) -> None:
        self.stop.set()
        if self.executor:
            self.executor.shutdown(wait=True, cancel_futures=True)

    # ---------------- Reporting ---------------- #
    def write_index(self) -> None:
        rows = []
        for info_path in self.out_dir.glob(f"*/{INFO_FILE}"):
            try:
                info = json.loads(info_path.read_text(encoding="utf-8"))
            except (OSError, ValueError):
                continue
            files = [f.get("file") for f in info.get("files", []) if f.get("status") == "ok"]
            missing = [f.get("key") for f in info.get("files", []) if f.get("status") != "ok"]
            rows.append({
                "published": info.get("published") or "",
                "sent": info.get("sent") or "",
                "tracing_no": info.get("tracing_no"),
                "letter_code": info.get("letter_code") or "",
                "title": info.get("title") or "",
                "folder": info_path.parent.name,
                "files": " | ".join(files),
                "unavailable": " | ".join(missing),
            })
        rows.sort(key=lambda r: str(r["published"]).translate(PERSIAN_DIGITS), reverse=True)
        out = self.out_dir / "index.csv"
        try:
            with open(out, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, fieldnames=list(rows[0].keys()) if rows else ["published"])
                w.writeheader()
                w.writerows(rows)
            log.info("Index written: index.csv (%d announcements).", len(rows))
        except OSError as e:
            log.warning("Could not write index.csv: %s", e)

    def summary(self) -> None:
        s = self.stats
        log.info("Summary: %d downloaded now (%d files), %d already complete, %d incomplete, %d file(s) unavailable.",
                 s.downloaded, s.files, s.skipped, s.failed, s.unavailable)


# --------------------------------------------------------------------------- #
class ConfigError(Exception):
    pass


SKIP_KINDS = ("html", "pdf", "excel", "xbrl", "attachment")

# key: (accepted types, default). A default of None means the key is required.
CONFIG_KEYS = {
    "symbol": ((str,), None),
    "output_dir": ((str,), ""),
    "workers": ((int,), 3),
    "delay": ((int, float), 0.5),
    "retries": ((int,), 10),
    "timeout": ((int, float), 90),
    "skip": ((list,), []),
    "main_only": ((bool,), False),
    "quick": ((bool,), False),
    "max_pages": ((int,), 0),
    "verbose": ((bool,), False),
}
ADVANCED_KEYS = {
    "search_url": ((str,), SEARCH_URL),
    "site_url": ((str,), SITE_URL),
}


class Config:
    """Validated settings. Relative paths are resolved against the config file's folder."""

    def __init__(self, path: Path, data: dict):
        self.path = path
        values = self._check(data, CONFIG_KEYS, "", allow_tables={"advanced"})
        advanced = data.get("advanced", {})
        if not isinstance(advanced, dict):
            raise ConfigError("'advanced' must be a table: [advanced]")
        values.update(self._check(advanced, ADVANCED_KEYS, "advanced."))

        self.symbol = values["symbol"].strip().translate(ARABIC_TO_PERSIAN)
        if not self.symbol:
            raise ConfigError("'symbol' is empty. Set it to the symbol as shown on codal.ir.")
        out = values["output_dir"].strip() or sanitize(self.symbol, 50)
        out_path = Path(out).expanduser()
        self.output_dir = out_path if out_path.is_absolute() else path.parent / out_path

        self.workers = values["workers"]
        self.delay = float(values["delay"])
        self.retries = values["retries"]
        self.timeout = float(values["timeout"])
        self.max_pages = values["max_pages"]
        self.main_only = values["main_only"]
        self.quick = values["quick"]
        self.verbose = values["verbose"]
        self.search_url = values["search_url"]
        self.site_url = values["site_url"].rstrip("/") + "/"

        if self.workers < 1:
            raise ConfigError("'workers' must be 1 or more.")
        if self.retries < 1:
            raise ConfigError("'retries' must be 1 or more.")
        if self.delay < 0 or self.timeout <= 0 or self.max_pages < 0:
            raise ConfigError("'delay' and 'max_pages' must be 0 or more, and 'timeout' must be above 0.")
        skip = [str(k).strip().lower() for k in values["skip"]]
        bad = [k for k in skip if k not in SKIP_KINDS]
        if bad:
            raise ConfigError(f"Unknown value(s) in 'skip': {', '.join(map(ascii_safe, bad))}. "
                              f"Allowed: {', '.join(SKIP_KINDS)}.")
        self.skip = skip

    @staticmethod
    def _check(data: dict, schema: dict, prefix: str, allow_tables=frozenset()) -> dict:
        unknown = [k for k in data if k not in schema and k not in allow_tables]
        if unknown:
            raise ConfigError(f"Unknown setting(s): {', '.join(prefix + ascii_safe(k) for k in unknown)}. "
                              f"Allowed: {', '.join(prefix + k for k in schema)}.")
        out = {}
        for key, (types, default) in schema.items():
            if key not in data:
                if default is None:
                    raise ConfigError(f"Required setting '{prefix}{key}' is missing.")
                out[key] = default
                continue
            val = data[key]
            # bool is a subclass of int in Python; don't accept true/false for numbers
            if not isinstance(val, types) or (isinstance(val, bool) and bool not in types):
                names = " or ".join({"str": "text in quotes", "int": "a whole number", "float": "a number",
                                     "bool": "true or false", "list": "a list like [\"html\", \"xbrl\"]"}
                                    [t.__name__] for t in types)
                raise ConfigError(f"'{prefix}{key}' must be {names}.")
            out[key] = val
        return out


def load_config(path_arg: str | None) -> Config:
    path = Path(path_arg).expanduser() if path_arg else Path.cwd() / DEFAULT_CONFIG
    path = path.resolve()
    if not path.is_file():
        hint = ("" if path_arg else
                f" No --config was given, so '{DEFAULT_CONFIG}' in the current folder was used.")
        raise ConfigError(f"Config file not found: {ascii_safe(path)}.{hint} "
                          "Copy config.example.toml to config.toml and edit it.")
    if tomllib is None:
        raise ConfigError("Reading TOML needs Python 3.11+, or on older Python: pip install tomli")
    try:
        text = path.read_bytes().decode("utf-8-sig")  # tolerate the BOM Windows editors add
    except UnicodeDecodeError:
        raise ConfigError("The config file is not UTF-8. Save it with UTF-8 encoding (needed for Persian text).")
    try:
        data = tomllib.loads(text)
    except tomllib.TOMLDecodeError as e:
        raise ConfigError(f"The config file is not valid TOML: {ascii_safe(e)}")
    return Config(path, data)


def parse_args(argv=None) -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Download all Codal announcements (and their files) for one symbol. "
                    "All settings are read from a TOML config file.")
    p.add_argument("-c", "--config", metavar="FILE",
                   help=f"Path to the config file (default: {DEFAULT_CONFIG} in the current folder)")
    return p.parse_args(argv)


def setup_logging(log_file: Path, verbose: bool) -> None:
    try:
        sys.stdout.reconfigure(errors="replace")  # type: ignore[attr-defined]
    except (AttributeError, ValueError):
        pass
    fmt = logging.Formatter("%(asctime)s %(levelname)-7s %(message)s", "%H:%M:%S")
    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(fmt)
    log_file.parent.mkdir(parents=True, exist_ok=True)
    fileh = logging.FileHandler(log_file, encoding="utf-8")
    fileh.setFormatter(logging.Formatter("%(asctime)s %(levelname)-7s [%(threadName)s] %(message)s"))
    log.setLevel(logging.DEBUG if verbose else logging.INFO)
    log.addHandler(console)
    log.addHandler(fileh)
    logging.getLogger("urllib3").setLevel(logging.WARNING)


def main(argv=None) -> int:
    args = parse_args(argv)
    try:
        cfg = load_config(args.config)
    except ConfigError as e:
        sys.stderr.write(f"Config error: {e}\n")
        return 2
    dl = CodalDownloader(cfg)
    setup_logging(dl.out_dir / "download.log", cfg.verbose)
    log.info("Using config file: %s", ascii_safe(cfg.path))
    log.info("Starting. Press Ctrl+C to pause; run the same command again to resume.")
    try:
        code = dl.run()
    except KeyboardInterrupt:
        log.warning("Paused by user. Stopping workers... (press Ctrl+C again to force quit)")
        try:
            dl.shutdown_after_interrupt()
        except KeyboardInterrupt:
            log.warning("Forced quit. Partial files are kept and will resume next time.")
            os._exit(130)
        log.warning("Stopped. Partial files are kept; run the same command again to resume.")
        code = 130
    dl.write_index()
    dl.summary()
    return code


if __name__ == "__main__":
    sys.exit(main())
