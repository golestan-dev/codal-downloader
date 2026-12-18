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
        1402-01-31 - [1234567] - <announcement title>/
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

Modes (set `mode` in the config file):
  * "download"  - download announcements and all their files. If `ids` is set,
                  only those announcements (by tracing number) are downloaded.
  * "metadata"  - download nothing; write <output_dir>/<symbol>.csv listing every
                  announcement (PublishDate, ID, Code, Title). Rows are saved page by
                  page; a rerun adds new announcements at the top and resumes an
                  interrupted listing from the last saved row.

Press Ctrl+C at any time to pause; run the same command again to resume.
"""

from __future__ import annotations

import argparse
import concurrent.futures as cf
import csv
import glob
import html as html_lib
import io
import json
import logging
import os
import random
import re
import shutil
import socket
import ssl
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urljoin, urlparse

try:
    import requests
    from bs4 import BeautifulSoup
    from urllib3.connection import HTTPConnection
    from urllib3.util.ssl_ import create_urllib3_context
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
CAPTCHA_CLIENT_ID = "ABBS"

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


class ListingError(Exception):
    """The announcement list could not be read (or is empty)."""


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


TITLE_DATE = re.compile(r"([0-9۰-۹٠-٩]{4})\s*/\s*([0-9۰-۹٠-٩]{1,2})\s*/\s*([0-9۰-۹٠-٩]{1,2})")
FOLDER_ID = re.compile(r"^\S+ - \[(\d+)\]")


def normalize_title_dates(title: str) -> str:
    """'۱۴۰۴/۱۲/۲۹' -> '1404-12-29' (a slash cannot appear in a folder name)."""
    def fix(m: re.Match) -> str:
        y, mo, d = (g.translate(PERSIAN_DIGITS) for g in m.groups())
        return f"{y}-{int(mo):02d}-{int(d):02d}"
    return TITLE_DATE.sub(fix, title)


def folder_name(letter: dict) -> str:
    """'1405-06-07 - [1591646] - <title>'"""
    title = sanitize(normalize_title_dates(letter.get("Title") or ""), TITLE_MAX_LEN)
    return f"{letter_date(letter)} - [{letter.get('TracingNo')}] - {title}"


def letter_code_ascii(code: str) -> str:
    return (code or "").translate(PERSIAN_DIGITS).replace("ن", "N").strip()


def backoff(attempt: int, cap: float, base: float = 2.0) -> float:
    """Exponential wait with jitter, never longer than `cap` seconds."""
    return min(cap, base * (2 ** (attempt - 1)) * random.uniform(0.8, 1.2))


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


def derive_ddos_url(search_url: str, override: str = "") -> str:
    if override.strip():
        return override.strip().rstrip("/")
    p = urlparse(search_url)
    return f"{p.scheme}://{p.netloc}/api/ddos/v1"


# --------------------------------------------------------------------------- #
# HTTP/1.1 Keep-Alive TCP + TLS reuse
# --------------------------------------------------------------------------- #
def _build_socket_options() -> list[tuple[int, int, int]]:
    opts = list(HTTPConnection.default_socket_options)
    opts.append((socket.IPPROTO_TCP, socket.TCP_NODELAY, 1))
    opts.append((socket.SOL_SOCKET, socket.SO_KEEPALIVE, 1))
    if hasattr(socket, "TCP_KEEPIDLE"):
        opts.append((socket.IPPROTO_TCP, socket.TCP_KEEPIDLE, 30))
    if hasattr(socket, "TCP_KEEPINTVL"):
        opts.append((socket.IPPROTO_TCP, socket.TCP_KEEPINTVL, 10))
    if hasattr(socket, "TCP_KEEPCNT"):
        opts.append((socket.IPPROTO_TCP, socket.TCP_KEEPCNT, 3))
    return opts


def _build_shared_ssl_context() -> ssl.SSLContext:
    """Shared SSLContext so OpenSSL caches TLS session tickets across reconnects/workers."""
    ctx = create_urllib3_context()
    ctx.load_default_certs()
    return ctx


class KeepAliveHTTPAdapter(requests.adapters.HTTPAdapter):
    """HTTP/1.1 adapter tuned for aggressive TCP + TLS connection reuse."""

    def __init__(self, ssl_context: ssl.SSLContext | None = None, **kwargs):
        self._ssl_context = ssl_context
        self._socket_options = _build_socket_options()
        super().__init__(**kwargs)

    def init_poolmanager(self, connections, maxsize, block=False, **pool_kwargs):
        pool_kwargs["socket_options"] = self._socket_options
        if self._ssl_context is not None:
            pool_kwargs["ssl_context"] = self._ssl_context
        return super().init_poolmanager(connections, maxsize, block=block, **pool_kwargs)


def _drain_and_close(resp: requests.Response, max_bytes: int = 65536) -> None:
    """Drain small unconsumed error bodies so urllib3 returns the TCP/TLS socket to the pool."""
    try:
        if not getattr(resp, "_content_consumed", True):
            cl = resp.headers.get("Content-Length", "")
            if not cl or (cl.isdigit() and int(cl) <= max_bytes):
                read = 0
                for chunk in resp.iter_content(8192):
                    read += len(chunk)
                    if read >= max_bytes:
                        break
    except Exception:
        pass
    finally:
        resp.close()


# --------------------------------------------------------------------------- #
# Lightweight CAPTCHA OCR solver (VPS-friendly: 512MB-1GB RAM, 1-2 vCPU)
# --------------------------------------------------------------------------- #
class CaptchaSolver:
    """Lazy-loaded local OCR solver for Codal's 7-char alphanumeric JPEGs.

    Backends:
      * "auto"      - uses ddddocr if installed (~80-100 MB RAM, ~95%+ first-try),
                      otherwise falls back to tesseract CLI (~25 MB RAM).
      * "ddddocr"   - requires `pip install ddddocr`.
      * "tesseract" - requires `tesseract-ocr` binary + `Pillow`.
      * "off"       - disabled.
    """

    def __init__(self, mode: str = "auto"):
        self.mode = mode
        self._backend: str | None = None
        self._dddd = None
        self._tesseract_bin: str | None = None
        self._init_done = False

    def _ensure_init(self) -> str | None:
        if self._init_done:
            return self._backend
        self._init_done = True
        if self.mode == "off":
            return None

        if self.mode in ("auto", "ddddocr"):
            try:
                import ddddocr  # type: ignore[import-not-found]
                ocr = ddddocr.DdddOcr(show_ad=False)
                if hasattr(ocr, "set_ranges"):
                    try:
                        ocr.set_ranges(6)  # uppercase letters + digits
                    except Exception:
                        pass
                self._dddd = ocr
                self._backend = "ddddocr"
                log.info("CAPTCHA solver initialized: ddddocr (ONNX).")
                return self._backend
            except Exception as e:
                if self.mode == "ddddocr":
                    log.error("captcha_solver = 'ddddocr' requested, but ddddocr could not be loaded: %s", e)
                    return None
                log.debug("ddddocr unavailable (%s); trying tesseract fallback.", e)

        if self.mode in ("auto", "tesseract"):
            tbin = shutil.which("tesseract")
            if tbin:
                try:
                    import PIL  # noqa: F401
                    self._tesseract_bin = tbin
                    self._backend = "tesseract"
                    log.info("CAPTCHA solver initialized: tesseract (%s).", tbin)
                    return self._backend
                except ImportError:
                    log.error("tesseract found, but Pillow is missing. Install with: pip install Pillow")
            elif self.mode == "tesseract":
                log.error("captcha_solver = 'tesseract' requested, but 'tesseract' binary is not in PATH.")

        if self._backend is None:
            log.warning("No local CAPTCHA OCR backend available. Install 'ddddocr' (recommended) "
                        "or 'tesseract-ocr' + 'Pillow' to enable automatic CAPTCHA solving.")
        return self._backend

    @staticmethod
    def _clean_text(raw: str) -> str:
        return "".join(ch for ch in (raw or "").upper() if ("A" <= ch <= "Z") or ("0" <= ch <= "9"))

    @staticmethod
    def _soft_clean_png(image_bytes: bytes, cutoff: int = 175, scale: int = 2) -> bytes:
        from PIL import Image, ImageOps
        with Image.open(io.BytesIO(image_bytes)) as im:
            g = im.convert("L")
            lut = [255 if p >= cutoff else int(p * 255 / cutoff) for p in range(256)]
            g = g.point(lut, mode="L")
            bbox = ImageOps.invert(g).getbbox()
            if bbox:
                g = g.crop(bbox)
            g = g.resize((g.width * scale, g.height * scale), Image.BICUBIC)
            g = ImageOps.expand(g, border=30, fill=255)
            buf = io.BytesIO()
            g.save(buf, format="PNG")
            return buf.getvalue()

    @staticmethod
    def _hard_thresh_png(image_bytes: bytes, thresh: int = 145, scale: int = 4) -> bytes:
        from PIL import Image, ImageOps
        with Image.open(io.BytesIO(image_bytes)) as im:
            g = im.convert("L")
            g = g.resize((g.width * scale, g.height * scale), Image.BICUBIC)
            bw = g.point(lambda p: 0 if p < thresh else 255, mode="L")
            bbox = ImageOps.invert(bw).getbbox()
            if bbox:
                bw = bw.crop(bbox)
            bw = ImageOps.expand(bw, border=40, fill=255)
            buf = io.BytesIO()
            bw.save(buf, format="PNG")
            return buf.getvalue()

    def _run_tesseract(self, png_bytes: bytes, psm: int = 7) -> str:
        assert self._tesseract_bin is not None
        res = subprocess.run(
            [
                self._tesseract_bin, "stdin", "stdout",
                "--psm", str(psm), "--oem", "1",
                "-c", "tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789",
                "-c", "load_system_dawg=0",
                "-c", "load_freq_dawg=0",
            ],
            input=png_bytes,
            capture_output=True,
            timeout=10,
        )
        return self._clean_text(res.stdout.decode("utf-8", errors="replace"))

    def candidates(self, image_bytes: bytes) -> list[str]:
        """Return ordered unique OCR candidates (preferring 7-char alphanumeric strings)."""
        backend = self._ensure_init()
        if not backend:
            raise RuntimeError("Critical failure: OCR is not initalized")
            return []

        raw_preds: list[str] = []
        if backend == "ddddocr":
            try:
                raw = self._dddd.classification(image_bytes)
                cleaned = self._clean_text(raw)

                log.debug(
                    "ddddocr raw prediction: %r | cleaned: %r | length: %d",
                    raw, cleaned, len(cleaned)
                )

                raw_preds.append(cleaned)

            except Exception as e:
                log.debug("ddddocr raw pass failed: %s", e)
            # If raw didn't produce a clean 7-char string, try denoised PNG once
            if not any(len(p) == 7 for p in raw_preds):
                try:

                    cleaned = self._soft_clean_png(image_bytes, cutoff=175, scale=2)
                    raw_preds.append(self._clean_text(self._dddd.classification(cleaned)))

                except Exception as e:
                    log.debug("ddddocr denoised pass failed: %s", e)
        elif backend == "tesseract":
            for prep_fn in (self._soft_clean_png, self._hard_thresh_png):
                try:
                    pred = self._run_tesseract(prep_fn(image_bytes), psm=7)
                    raw_preds.append(pred)
                except Exception as e:
                    log.debug("tesseract pass failed: %s", e)

        # Deduplicate while preferring exact 7-char reads, then 6-8 char reads
        exact7 = list(dict.fromkeys(p for p in raw_preds if len(p) == 7))
        near = list(dict.fromkeys(p for p in raw_preds if 6 <= len(p) <= 8 and p not in exact7))
        return exact7 + near

    @property
    def backend_name(self) -> str:
        return self._backend or self.mode


# --------------------------------------------------------------------------- #
# Single-flight CAPTCHA coordinator shared by all workers on this machine
# --------------------------------------------------------------------------- #
class CaptchaCoordinator:
    """Ensures only ONE worker solves Codal's IP-based CAPTCHA while all others wait.

    Uses a monotonic `generation` counter so stale in-flight 429 responses that
    arrive *after* another worker already unblocked the IP do NOT trigger a
    duplicate solve.
    """

    def __init__(self, ddos_url: str, origin: str, referer: str, client_id: str,
                 solver: CaptchaSolver, max_attempts: int = 10, timeout: tuple[float, float] = (15, 30)):
        self.ddos_url = ddos_url.rstrip("/")
        self.origin = origin
        self.referer = referer
        self.client_id = client_id
        self.solver = solver
        self.max_attempts = max_attempts
        self.timeout = timeout

        self._cond = threading.Condition()
        self._generation = 0
        self._solving = False
        self._waiting = 0
        self._last_failed_at = 0.0
        self.solved_count = 0

    @property
    def enabled(self) -> bool:
        return self.solver.mode != "off"

    def before_request(self, stop: threading.Event) -> int:
        """Pause if another worker is currently solving a CAPTCHA; return current generation."""
        with self._cond:
            while self._solving:
                if stop.is_set():
                    raise Interrupted()
                self._waiting += 1
                try:
                    self._cond.wait(timeout=0.5)
                finally:
                    self._waiting -= 1
            if stop.is_set():
                raise Interrupted()
            return self._generation

    def solve_if_needed(self, seen_gen: int, session: requests.Session, stop: threading.Event) -> bool:
        """Coordinate solving for a 429 observed at `seen_gen`.

        Returns True if the IP is now unblocked (either solved by us or by another
        worker), or False if solving failed / is unavailable.
        """
        if not self.enabled:
            return False

        with self._cond:
            # Already solved while our request was in flight
            if self._generation > seen_gen:
                return True

            # Another worker is already solving: wait for its notification
            if self._solving:
                self._waiting += 1
                try:
                    while self._solving:
                        if stop.is_set():
                            raise Interrupted()
                        self._cond.wait(timeout=0.5)
                finally:
                    self._waiting -= 1
                if stop.is_set():
                    raise Interrupted()
                return self._generation > seen_gen

            # Avoid hammering /begin immediately after a failed solve burst
            if time.monotonic() - self._last_failed_at < 5.0:
                return False

            # Claim single-flight solver role
            self._solving = True

        solved = False
        try:
            solved = self._solve_challenge(session, stop)
        finally:
            with self._cond:
                self._solving = False
                if solved:
                    self._generation += 1
                    self.solved_count += 1
                    if self._waiting:
                        log.info("Notifying %d waiting worker(s) to resume.", self._waiting)
                else:
                    self._last_failed_at = time.monotonic()
                self._cond.notify_all()
        return solved

    def _solve_challenge(self, session: requests.Session, stop: threading.Event) -> bool:
        json_headers = {
            "Accept": "application/json, text/plain, */*",
            "Content-Type": "application/json;charset=UTF-8",
            "Origin": self.origin,
            "Referer": self.referer,
        }
        img_headers = {
            "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
            "Referer": self.referer,
        }

        if self.solver._ensure_init() is None:
            return False

        log.info("HTTP 429 received; solving Codal CAPTCHA (%s) while other workers pause...",
                 self.solver.backend_name)
        t0 = time.monotonic()

        for attempt in range(1, self.max_attempts + 1):
            if stop.is_set():
                raise Interrupted()

            # 1) POST /api/ddos/v1/begin
            try:
                r_begin = session.post(
                    f"{self.ddos_url}/begin",
                    json={"clientId": self.client_id},
                    headers=json_headers,
                    timeout=self.timeout,
                )
            except requests.RequestException as e:
                log.warning("CAPTCHA /begin network error (attempt %d/%d): %s",
                            attempt, self.max_attempts, e.__class__.__name__)
                if stop.wait(min(2.0 * attempt, 10.0)):
                    raise Interrupted()
                continue

            try:
                if r_begin.status_code != 200:
                    log.warning("CAPTCHA /begin returned HTTP %s (attempt %d/%d).",
                                r_begin.status_code, attempt, self.max_attempts)
                    continue
                token = (r_begin.json() or {}).get("CaptchaToken")
            except ValueError:
                log.warning("CAPTCHA /begin returned non-JSON body (attempt %d/%d).",
                            attempt, self.max_attempts)
                continue
            finally:
                _drain_and_close(r_begin)

            if not token:
                log.warning("CAPTCHA /begin response missing CaptchaToken (attempt %d/%d).",
                            attempt, self.max_attempts)
                continue

            # 2) GET /api/ddos/v1/Captcha/<token>
            try:
                r_img = session.get(
                    f"{self.ddos_url}/Captcha/{token}",
                    headers=img_headers,
                    timeout=self.timeout,
                )
            except requests.RequestException as e:
                log.warning("CAPTCHA image download error (attempt %d/%d): %s",
                            attempt, self.max_attempts, e.__class__.__name__)
                continue

            img_bytes = r_img.content if r_img.status_code == 200 else b""
            img_status = r_img.status_code
            _drain_and_close(r_img)
            if img_status != 200 or not img_bytes:
                log.warning("CAPTCHA image returned HTTP %s (attempt %d/%d).",
                            img_status, attempt, self.max_attempts)
                continue

            img_type = r_img.headers.get("Content-Type", "")

            log.debug(
                    "CAPTCHA image response: status=%s, type=%s, size=%d bytes, magic=%s",
                    img_status,
                    img_type,
                    len(img_bytes),
                    img_bytes[:16].hex()
            )                

            # Save the actual server response for inspection
            Path("/tmp/codal-captcha-response.bin").write_bytes(img_bytes)

            # 3) Local OCR
            cands = self.solver.candidates(img_bytes)
            if not cands:
                log.debug("CAPTCHA attempt %d/%d: OCR produced no valid 6-8 char candidate; fetching fresh image.",
                          attempt, self.max_attempts)
                continue

            # 4) POST /api/ddos/v1/end (try up to 2 distinct candidates on this token)
            for cand in cands[:2]:
                if stop.is_set():
                    raise Interrupted()
                try:
                    r_end = session.post(
                        f"{self.ddos_url}/end",
                        json={"CaptchaToken": token, "Captchatext": cand},
                        headers=json_headers,
                        timeout=self.timeout,
                    )
                except requests.RequestException as e:
                    log.warning("CAPTCHA /end network error (attempt %d/%d): %s",
                                attempt, self.max_attempts, e.__class__.__name__)
                    break

                end_status = r_end.status_code
                _drain_and_close(r_end)

                if 200 <= end_status < 300:
                    log.info("CAPTCHA solved in %.2fs (attempt %d/%d, code=%s, backend=%s).",
                             time.monotonic() - t0, attempt, self.max_attempts, cand,
                             self.solver.backend_name)
                    return True
                if end_status == 400:
                    log.debug("CAPTCHA attempt %d/%d rejected code %r (HTTP 400).",
                              attempt, self.max_attempts, cand)
                    continue
                log.warning("CAPTCHA /end returned unexpected HTTP %s (attempt %d/%d).",
                            end_status, attempt, self.max_attempts)
                break

        log.warning("Failed to solve CAPTCHA after %d attempt(s); falling back to pause.",
                    self.max_attempts)
        return False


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
        self.max_wait = cfg.max_retry_wait
        self.timeout = (15, cfg.timeout)
        self.quick = cfg.quick
        self.mode = cfg.mode
        self.ids = cfg.ids
        self.main_only = cfg.main_only
        self.skip_kinds = set(cfg.skip)
        self.search_url = cfg.search_url
        self.site_url = cfg.site_url
        self.user_agent = cfg.user_agent
        global SITE_URL
        SITE_URL = cfg.site_url

        self.stop = threading.Event()
        self.throttle = Throttle(cfg.delay)
        self.stats = Stats()
        self.total_letters = 0
        self._local = threading.local()
        self._sessions_lock = threading.Lock()
        self._sessions: list[requests.Session] = []
        self._ssl_context = _build_shared_ssl_context()
        self._map_lock = threading.Lock()
        self.existing: dict[str, Path] = {}
        self.executor: cf.ThreadPoolExecutor | None = None

        ddos_url = derive_ddos_url(cfg.search_url, cfg.ddos_url)
        self.captcha = CaptchaCoordinator(
            ddos_url=ddos_url,
            origin=cfg.site_url.rstrip("/"),
            referer=cfg.site_url,
            client_id=cfg.captcha_client_id,
            solver=CaptchaSolver(cfg.captcha_solver),
            max_attempts=cfg.captcha_attempts,
            timeout=(15, min(30.0, cfg.timeout)),
        )

    # ---------------- HTTP ---------------- #
    def _session(self) -> requests.Session:
        s = getattr(self._local, "session", None)
        if s is None:
            s = requests.Session()
            s.headers.update({
                "User-Agent": self.user_agent,
                "Referer": self.site_url,
                "Accept-Language": "fa,en;q=0.8",
                "Connection": "keep-alive",
            })
            adapter = KeepAliveHTTPAdapter(
                ssl_context=self._ssl_context,
                pool_connections=8,
                pool_maxsize=8,
            )
            s.mount("https://", adapter)
            s.mount("http://", adapter)
            self._local.session = s
            with self._sessions_lock:
                self._sessions.append(s)
        return s

    def close_sessions(self) -> None:
        with self._sessions_lock:
            sessions, self._sessions = self._sessions, []
        for s in sessions:
            try:
                s.close()
            except Exception:
                pass

    def _sleep(self, seconds: float) -> None:
        if self.stop.wait(seconds):
            raise Interrupted()

    def get(self, url, *, params=None, headers=None, stream=False, expect_json=False, what="request"):
        """GET with retries, keep-alive reuse, and coordinated CAPTCHA solving."""
        attempt = 0
        server_errors = 0
        captcha_reloads = 0
        while True:
            attempt += 1
            if self.stop.is_set():
                raise Interrupted()
            gen = self.captcha.before_request(self.stop)
            self.throttle.wait(self.stop)
            try:
                r = self._session().get(url, params=params, headers=headers, stream=stream, timeout=self.timeout)
            except requests.RequestException as e:
                if attempt >= self.retries:
                    raise TransientFailure(f"network error ({e.__class__.__name__}) after {attempt} attempts")
                wait = backoff(attempt, self.max_wait)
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
                _drain_and_close(r)
                if self.captcha.enabled and captcha_reloads < 5:
                    if self.captcha.solve_if_needed(gen, self._session(), self.stop):
                        captcha_reloads += 1
                        attempt = max(0, attempt - 1)  # don't burn retry budget on solved captcha
                        self._sleep(random.uniform(0.05, 0.25))  # stagger woken workers
                        continue
                if attempt >= self.retries:
                    raise TransientFailure("server keeps refusing requests (rate limit or captcha)")
                wait = backoff(attempt, self.max_wait, base=20)
                self.throttle.pause_all(wait)
                log.warning("Server is throttling us during %s (HTTP %s%s). All workers pause for %.0fs. "
                            "If this repeats, lower 'workers' or raise 'delay'.",
                            what, code, ", non-JSON reply" if code == 200 else "", wait)
                continue
            if code >= 500:
                _drain_and_close(r)
                server_errors += 1
                if server_errors >= 3:
                    raise Unavailable(f"HTTP {code} (server error, repeated)")
                wait = backoff(attempt, self.max_wait)
                log.warning("Server error HTTP %s during %s, retrying in %.0fs.", code, what, wait)
                self._sleep(wait)
                continue
            if code == 416:
                return r
            if code >= 400:
                _drain_and_close(r)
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
    def fetch_page(self, page: int, tracing_no: str | None = None) -> dict:
        params = {
            "Audited": "true", "AuditorRef": "-1", "Category": "-1",
            "Childs": "false" if self.main_only else "true",
            "CompanyState": "-1", "CompanyType": "-1",
            "Consolidatable": "true", "IsNotAudited": "false", "Length": "-1",
            "LetterType": "-1", "Mains": "true", "NotAudited": "true",
            "NotConsolidatable": "true", "PageNumber": str(page), "Publisher": "false",
            "Symbol": self.symbol, "TracingNo": tracing_no or "-1", "search": "true",
        }
        headers = {"Accept": "application/json, text/plain, */*", "Origin": self.site_url.rstrip("/")}
        return self.get(self.search_url, params=params, headers=headers,
                        expect_json=True,
                        what=f"lookup of ID {tracing_no}" if tracing_no else f"listing page {page}")

    # ---------------- Disk state ---------------- #
    def scan_existing(self) -> None:
        for d in self.out_dir.iterdir():
            if d.is_dir():
                m = FOLDER_ID.match(d.name)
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
                    _drain_and_close(r)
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
                    _drain_and_close(r)
                    raise Unavailable("server returned a web page instead of the PDF")

                try:
                    with open(part, mode) as f:
                        for chunk in r.iter_content(CHUNK_SIZE):
                            if self.stop.is_set():
                                raise Interrupted()
                            if chunk:
                                f.write(chunk)
                except requests.RequestException as e:
                    wait = backoff(attempt, self.max_wait)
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

    def iter_listing(self, start: int = 1):
        """Yield (page, total_pages, letters) from page `start` to the end. Raises ListingError."""
        page, total_pages = start, None
        while True:
            try:
                data = self.fetch_page(page)
            except (TransientFailure, Unavailable) as e:
                raise ListingError(f"Could not load listing page {page}: {e}")
            letters = data.get("Letters") or []
            if total_pages is None:
                total_pages = int(data.get("Page") or 0)
                if not self.total_letters:
                    self.total_letters = int(data.get("Total") or 0)
                if not letters and start == 1:
                    raise ListingError("No announcements found for this symbol. Check the 'symbol' value in the "
                                       "config file (Persian letters, exactly as shown on codal.ir)")
                log.info("Codal reports %d announcement(s) on %d page(s).", int(data.get("Total") or 0), total_pages)
            if not letters:
                return
            yield page, total_pages, letters
            if total_pages and page >= total_pages:
                return
            page += 1

    def submit(self, letter: dict, futures: set) -> bool:
        """Queue one announcement unless it is already complete. Returns True if queued."""
        if self.is_complete(str(letter.get("TracingNo"))):
            self.stats.add(skipped=1, processed=1)
            return False
        futures.add(self.executor.submit(self._safe_process, letter))
        return True

    def run(self) -> int:
        self.out_dir.mkdir(parents=True, exist_ok=True)
        self.ensure_gitignore()
        log.info("Output folder: %s", ascii_safe(self.out_dir.resolve()))
        try:
            if self.mode == "metadata":
                return self.run_metadata()

            self.scan_existing()
            log.info("Found %d announcement folder(s) already on disk. Workers: %d.", len(self.existing), self.workers)
            self.executor = cf.ThreadPoolExecutor(max_workers=self.workers, thread_name_prefix="worker")
            futures: set = set()
            code = self.run_ids(futures) if self.ids else self.run_all(futures)
            self._drain(futures, 0)
            self.executor.shutdown(wait=True)
            return 1 if self.stats.failed else code
        finally:
            self.close_sessions()

    def run_all(self, futures: set) -> int:
        marker = self.out_dir / SCAN_MARKER
        seen: set[str] = set()
        code, reached_end = 0, False
        try:
            for page, total_pages, letters in self.iter_listing():
                new = 0
                for letter in letters:
                    t = str(letter.get("TracingNo"))
                    if t not in seen:
                        seen.add(t)
                        new += self.submit(letter, futures)
                log.info("Listing page %d/%d: %d announcement(s), %d to download, %d already complete.",
                         page, total_pages, len(letters), new, len(letters) - new)
                if self.quick and marker.exists() and new == 0:
                    log.info("quick = true: this whole page is already on disk and an earlier run finished a "
                             "full scan, so older pages are skipped.")
                    break
                futures = self._drain(futures, self.workers * 4)  # don't run too far ahead of the downloads
            else:
                reached_end = True
        except ListingError as e:
            log.error("%s. Run again later to continue.", e)
            code = 1
        self._drain(futures, 0)
        if reached_end and code == 0 and not self.stats.failed:
            marker.write_text(datetime.now().isoformat(timespec="seconds"), encoding="utf-8")
        return code

    def run_ids(self, futures: set) -> int:
        wanted = list(dict.fromkeys(self.ids))
        self.total_letters = len(wanted)
        log.info("Downloading %d announcement ID(s) listed in the config file.", len(wanted))
        missing: list[str] = []
        for t in wanted:
            if self.is_complete(t):
                self.stats.add(skipped=1, processed=1)
                log.info("ID %s: already complete on disk.", t)
                continue
            try:
                letters = self.fetch_page(1, tracing_no=t).get("Letters") or []
            except (TransientFailure, Unavailable) as e:
                log.warning("ID %s: direct lookup failed (%s); will search the full list instead.", t, e)
                letters = []
            match = next((x for x in letters if str(x.get("TracingNo")) == t), None)
            if match:
                self.submit(match, futures)
            else:
                missing.append(t)

        code = 0
        if missing:
            log.info("%d ID(s) not found by direct lookup; searching the full announcement list.", len(missing))
            remaining = set(missing)
            try:
                for page, total_pages, letters in self.iter_listing():
                    for letter in letters:
                        t = str(letter.get("TracingNo"))
                        if t in remaining:
                            remaining.discard(t)
                            self.submit(letter, futures)
                    log.info("Listing page %d/%d searched; %d ID(s) still to find.", page, total_pages, len(remaining))
                    if not remaining:
                        break
                    futures = self._drain(futures, self.workers * 4)
            except ListingError as e:
                log.error("%s.", e)
                code = 1
            for t in sorted(remaining):
                log.warning("ID %s was not found among this symbol's announcements. Check the 'ids' list.", t)
                code = 1
        return code

    # ---------------- Metadata mode ---------------- #
    @staticmethod
    def meta_row(letter: dict) -> list[str]:
        title = re.sub(r"[\r\n]+", " ", letter.get("Title") or "")  # one row = one line
        return [letter_date(letter), str(letter.get("TracingNo")),
                letter_code_ascii(letter.get("LetterCode") or ""), title]

    def inspect_csv(self, path: Path):
        """Return (first_row, last_row, row_count) reading only the edges of the file.

        A half-written last line (from a crash) is cut off first. Rows are counted by
        counting line breaks, which needs no parsing.
        """
        with open(path, "r+b") as f:
            size = f.seek(0, os.SEEK_END)
            if size == 0:
                return None, None, 0
            f.seek(max(0, size - 65536))
            tail = f.read()
            if not tail.endswith(b"\n"):
                cut = tail.rfind(b"\n")
                new_size = (size - len(tail) + cut + 1) if cut >= 0 else 0
                log.warning("The CSV ends with an incomplete row (interrupted write); removing it.")
                f.truncate(new_size)
                size = new_size
                tail = tail[:cut + 1] if cut >= 0 else b""
            f.seek(0)
            header = f.readline()
            first = f.readline()
            lines = 0
            f.seek(0)
            for block in iter(lambda: f.read(1 << 20), b""):
                lines += block.count(b"\n")
        parse = lambda raw: next(csv.reader([raw.decode("utf-8-sig").rstrip("\r\n")]), None)
        if parse(header) != META_FIELDS:
            raise ValueError("unexpected header")
        if lines <= 1 or not first:
            return None, None, 0
        last = tail.rstrip(b"\r\n").rsplit(b"\n", 1)[-1]
        return parse(first), parse(last), lines - 1

    def append_rows(self, path: Path, letters: list[dict], written: set) -> int:
        rows = []
        for letter in letters:
            t = str(letter.get("TracingNo"))
            if t not in written:
                written.add(t)
                rows.append(self.meta_row(letter))
        if rows:
            with open(path, "a", newline="", encoding="utf-8") as f:
                csv.writer(f).writerows(rows)
        return len(rows)

    def start_fresh_csv(self, path: Path) -> None:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:  # BOM so Excel shows Persian correctly
            csv.writer(f).writerow(META_FIELDS)

    def prepend_rows(self, path: Path, letters: list[dict]) -> None:
        tmp = path.with_name(path.name + ".tmp")
        with open(tmp, "w", newline="", encoding="utf-8-sig") as out:
            w = csv.writer(out)
            w.writerow(META_FIELDS)
            w.writerows(self.meta_row(x) for x in letters)
        with open(tmp, "ab") as out, open(path, "rb") as old:
            old.readline()  # skip the old header
            shutil.copyfileobj(old, out)
        os.replace(tmp, path)

    def append_from(self, path: Path, written: set, last_id: str | None, guess_page: int) -> bool:
        """Append every announcement older than `last_id` (all of them if None).

        Starts at `guess_page`, where `last_id` should be. If it is not there (the
        list shifted), searches again from page 1. Returns False if never found.
        """
        starts = [1] if last_id is None or guess_page <= 1 else [guess_page, 1]
        for start in starts:
            found = last_id is None
            for page, total_pages, letters in self.iter_listing(start):
                if not found:
                    ids = [str(x.get("TracingNo")) for x in letters]
                    if last_id in ids:
                        found = True
                        letters = letters[ids.index(last_id) + 1:]
                        log.info("Found the last saved row on page %d; continuing from there.", page)
                    elif start != 1:
                        break  # wrong guess
                    else:
                        continue
                n = self.append_rows(path, letters, written)
                self.meta_added += n
                log.info("Listing page %d/%d: %d row(s) added.", page, total_pages, n)
            if found:
                return True
            if start != 1:
                log.info("The announcement list has shifted; searching for the last saved row from page 1.")
        return False

    def run_metadata(self) -> int:
        if self.ids:
            log.info("'ids' is ignored in metadata mode; every announcement is listed.")
        path = self.out_dir / f"{sanitize(self.symbol, 50)}.csv"
        written: set[str] = set()
        self.meta_added = 0
        try:
            first = last = None
            count = 0
            if path.exists():
                try:
                    first, last, count = self.inspect_csv(path)
                except (ValueError, OSError, UnicodeDecodeError):
                    log.warning("The existing CSV has an unexpected format; rebuilding it from scratch.")
            if not count:
                log.info("Creating a new metadata CSV.")
                self.start_fresh_csv(path)
                self.append_from(path, written, None, 1)
                return self._meta_done(path, 0)

            log.info("Existing CSV has %d row(s): newest ID %s (%s), oldest ID %s (%s).",
                     count, first[1], first[0], last[1], last[0])

            # 1) Newer announcements: everything above the newest saved ID.
            new, page_size, found = [], 0, False
            for page, total_pages, letters in self.iter_listing():
                page_size = page_size or len(letters)
                for x in letters:
                    if str(x.get("TracingNo")) == first[1]:
                        found = True
                        break
                    new.append(x)
                if found:
                    break
            if not found:
                log.warning("The newest saved row is no longer in Codal's list; rebuilding the CSV from scratch.")
                self.start_fresh_csv(path)
                self.append_from(path, written, None, 1)
                return self._meta_done(path, 0)
            if new:
                self.prepend_rows(path, new)
                written.update(str(x.get("TracingNo")) for x in new)
                count += len(new)
                log.info("%d new announcement(s) since the last run added at the top.", len(new))
            else:
                log.info("No new announcements since the last run.")

            # 2) Resume: continue after the oldest saved row. With no gaps it sits at
            #    position count-1 of the list, so jump straight to that page.
            guess = (count - 1) // max(page_size, 1) + 1
            if not self.append_from(path, written, last[1], guess):
                log.warning("The oldest saved row is no longer in Codal's list; rebuilding the CSV from scratch.")
                written.clear()
                self.meta_added = 0
                self.start_fresh_csv(path)
                self.append_from(path, written, None, 1)
            return self._meta_done(path, len(new))
        except ListingError as e:
            log.error("%s. Rows saved so far are kept; run again to resume.", e)
            return 1

    def _meta_done(self, path: Path, prepended: int) -> int:
        _, _, total = self.inspect_csv(path)
        log.info("Metadata CSV is complete: %d row(s) (%d new at the top, %d added at the end).",
                 total, prepended, self.meta_added)
        return 0

    def shutdown_after_interrupt(self) -> None:
        self.stop.set()
        with self.captcha._cond:
            self.captcha._cond.notify_all()
        if self.executor:
            self.executor.shutdown(wait=True, cancel_futures=True)
        self.close_sessions()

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
        log.info("Summary: %d downloaded now (%d files), %d already complete, %d incomplete, "
                 "%d file(s) unavailable, %d captcha(s) solved.",
                 s.downloaded, s.files, s.skipped, s.failed, s.unavailable, self.captcha.solved_count)


# --------------------------------------------------------------------------- #
class ConfigError(Exception):
    pass


META_FIELDS = ["PublishDate", "ID", "Code", "Title"]
SKIP_KINDS = ("html", "pdf", "excel", "xbrl", "attachment")
MODES = ("download", "metadata")
CAPTCHA_SOLVERS = ("auto", "ddddocr", "tesseract", "off")

# key: (accepted types, default). A default of None means the key is required.
CONFIG_KEYS = {
    "symbol": ((str,), None),
    "mode": ((str,), "download"),
    "ids": ((list,), []),
    "output_dir": ((str,), ""),
    "workers": ((int,), 3),
    "delay": ((int, float), 0.5),
    "retries": ((int,), 10),
    "max_retry_wait": ((int, float), 60),
    "timeout": ((int, float), 90),
    "user_agent": ((str,), USER_AGENT),
    "captcha_solver": ((str,), "auto"),
    "captcha_attempts": ((int,), 10),
    "skip": ((list,), []),
    "main_only": ((bool,), False),
    "quick": ((bool,), False),
    "verbose": ((bool,), False),
}
ADVANCED_KEYS = {
    "search_url": ((str,), SEARCH_URL),
    "site_url": ((str,), SITE_URL),
    "ddos_url": ((str,), ""),
    "captcha_client_id": ((str,), CAPTCHA_CLIENT_ID),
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
        self.max_retry_wait = float(values["max_retry_wait"])
        if self.max_retry_wait < 1:
            raise ConfigError("'max_retry_wait' must be at least 1 (seconds).")
        self.timeout = float(values["timeout"])
        self.user_agent = values["user_agent"].strip() or USER_AGENT
        self.captcha_solver = values["captcha_solver"].strip().lower()
        if self.captcha_solver not in CAPTCHA_SOLVERS:
            raise ConfigError(f"'captcha_solver' must be one of: {', '.join(CAPTCHA_SOLVERS)}.")
        self.captcha_attempts = values["captcha_attempts"]
        if self.captcha_attempts < 1:
            raise ConfigError("'captcha_attempts' must be 1 or more.")

        self.mode = values["mode"].strip().lower()
        if self.mode not in MODES:
            raise ConfigError(f"'mode' must be one of: {', '.join(MODES)}.")
        self.ids = []
        for v in values["ids"]:
            if isinstance(v, bool) or not (isinstance(v, int) or (isinstance(v, str) and v.strip().isdigit())):
                raise ConfigError("'ids' must be a list of announcement IDs (tracing numbers), "
                                  "for example: ids = [1591646, 1590012]")
            self.ids.append(str(int(v)))
        self.main_only = values["main_only"]
        self.quick = values["quick"]
        self.verbose = values["verbose"]
        self.search_url = values["search_url"]
        self.site_url = values["site_url"].rstrip("/") + "/"
        self.ddos_url = values["ddos_url"].strip()
        self.captcha_client_id = values["captcha_client_id"].strip() or CAPTCHA_CLIENT_ID

        if self.workers < 1:
            raise ConfigError("'workers' must be 1 or more.")
        if self.retries < 1:
            raise ConfigError("'retries' must be 1 or more.")
        if self.delay < 0 or self.timeout <= 0:
            raise ConfigError("'delay' must be 0 or more, and 'timeout' must be above 0.")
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
                example = {"ids": "[1591646, 1590012]", "skip": '["html", "xbrl"]'}.get(key, "[...]")
                names = " or ".join({"str": "text in quotes", "int": "a whole number", "float": "a number",
                                     "bool": "true or false", "list": f"a list like {example}"}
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
    log.info("Mode: %s%s", cfg.mode,
             f" ({len(cfg.ids)} ID(s) from the config)" if cfg.mode == "download" and cfg.ids else "")
    log.info("Starting. Press Ctrl+C to pause; run the same command again to resume.")
    try:
        code = dl.run()
    except KeyboardInterrupt:
        log.warning("Paused by user. Stopping workers... (press Ctrl+C again to force quit)")
        try:
            dl.shutdown_after_interrupt()
        except KeyboardInterrupt:
            log.warning("Forced quit. Progress is saved and will resume next time.")
            os._exit(130)
        log.warning("Stopped. Progress is saved; run the same command again to resume.")
        code = 130
    if cfg.mode == "download":
        dl.write_index()
        dl.summary()
    return code


if __name__ == "__main__":
    sys.exit(main())
