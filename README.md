# Codal Downloader

Download **every announcement** of a Tehran Stock Exchange / Farabourse symbol from [Codal](https://codal.ir), along with all of its files: the HTML page, PDF, Excel, XBRL and every attachment. Each announcement gets its own folder.

The download can be paused and resumed, and running it again later fetches only what is new.


## Features

- **One folder per announcement**, named `date - [tracing number] - title`, so folders sort by date.
- **All files**: announcement page (HTML), PDF, Excel, XBRL and all attachments.
- **Pause and resume**: press `Ctrl+C` at any time. Partly downloaded files are resumed from the byte where they stopped (HTTP Range).
- **Incremental updates**: announcements already on disk are skipped. No database is used; the state is the files themselves.
- **Automatic CAPTCHA solving with single-flight coordination**: when Codal returns HTTP 429, one worker solves the IP-based CAPTCHA locally (`ddddocr` or `tesseract`) while all other workers pause and automatically resume once unblocked.
- **HTTP/1.1 keep-alive TCP & TLS reuse**: per-worker persistent sessions with `TCP_NODELAY`, `SO_KEEPALIVE`, shared `SSLContext` for TLS session resumption, and error-body draining so sockets stay warm.
- **Survives connection drops**: retries with exponential back-off before giving up until the next run.
- **English logs** that work in any terminal, plus a `download.log` file.
- **`index.csv`**: a list of every downloaded announcement that opens correctly in Excel.

## Installation

Requires Python 3.9 or newer.

```bash
git clone https://github.com/golestan-dev/codal-downloader.git
cd codal-downloader
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### Automatic CAPTCHA OCR backend (choose one)

- **Recommended (1 GB VPS, ~95%+ first-try accuracy, ~80–100 MB RAM):**
  ```bash
  pip install ddddocr
  ```
- **Minimal RAM (512 MB VPS, ~25 MB RAM):**
  ```bash
  sudo apt-get install -y tesseract-ocr
  ```
  (`Pillow` is already in `requirements.txt`.)

With `captcha_solver = "auto"` (default), `ddddocr` is used if installed and `tesseract` is used as a fallback. The solver is lazy-loaded only if HTTP 429 occurs.

## Usage

All settings, including the symbol, go in a config file, so you never have to type Persian in the terminal.

1. Copy the example config and edit it in any text editor (save it as UTF-8):

   ```bash
   cp config.example.toml config.toml        # Windows: copy config.example.toml config.toml
   ```

   ```toml
   symbol = "فولاد"     # exactly as shown on codal.ir
   workers = 3
   ```

2. Run the script:

   ```bash
   python codal_downloader.py                  # reads config.toml in the current folder
   python codal_downloader.py -c other.toml    # or point to any config file
   ```

`-c` / `--config` is the only command-line option. Keeping one config file per symbol (for example `foolad.toml`, `khodro.toml`) makes it easy to switch between them.

### Modes

- **`mode = "download"`** (default) downloads announcements with all their files. With `ids = []` it downloads every announcement of the symbol. With a list such as `ids = [1591646, 1590012]` it downloads only those announcements.
- **`mode = "metadata"`** downloads no files. It writes `<output_dir>/<symbol>.csv` (for example `فولاد/فولاد.csv`) with one row per announcement:

  | PublishDate | ID | Code | Title |
  |---|---|---|---|
  | 1405-06-07 | 1591646 | N-10 | (announcement title) |

A handy workflow: run once in `metadata` mode, open the CSV in Excel, copy the IDs you care about into `ids`, then switch to `download` mode.

The ID is Codal's tracing number (شماره پیگیری).

### Settings

| Setting | Default | Description |
|---|---|---|
| `symbol` | required | Symbol in Persian, exactly as shown on codal.ir |
| `mode` | `"download"` | `"download"` or `"metadata"` |
| `ids` | `[]` | Specific tracing numbers to download (empty = all) |
| `output_dir` | symbol name | Output folder. A relative path is relative to the config file's folder. |
| `workers` | `3` | Announcements downloaded in parallel. |
| `delay` | `0.5` | Average pause in seconds before each request, per worker |
| `retries` | `10` | Attempts per request before giving up until the next run |
| `max_retry_wait` | `60` | Longest backoff wait in seconds |
| `timeout` | `90` | Read timeout in seconds |
| `user_agent` | built-in Chrome UA | Custom HTTP `User-Agent` sent on all requests |
| `captcha_solver` | `"auto"` | `"auto"`, `"ddddocr"`, `"tesseract"`, or `"off"` |
| `captcha_attempts` | `10` | Max CAPTCHA challenge rounds before falling back to pause |
| `skip` | `[]` | File kinds to skip, e.g. `["html", "xbrl"]`. Any of `html`, `pdf`, `excel`, `xbrl`, `attachment` |
| `main_only` | `false` | Exclude announcements of subsidiaries |
| `quick` | `false` | After one full run has finished, stop at the first listing page that is already on disk |
| `verbose` | `false` | More detailed logs |

Typos and wrong types are reported clearly, for example `Unknown setting(s): worker` or `'workers' must be a whole number`.

### Output layout

```
فولاد/                               # output_dir, defaults to the symbol name
├── 1402-01-31 - [1234567] - <announcement title>/
│   ├── letter.html
│   ├── pdf.pdf
│   ├── excel.xls
│   ├── attachment_01_<description>.pdf
│   └── _info.json                  # written last; marks the announcement as complete
├── index.csv
└── download.log
```

### How resume works

- A folder that contains `_info.json` is complete and is skipped on later runs.
- Each file is written as `<name>.part` first and renamed only once it is complete. A leftover `.part` file is resumed on the next run.
- A file the server reports as missing (for example HTTP 404) is recorded as `unavailable` in `_info.json` and is not requested again.

## Testing without Codal

`tests/mock_codal.py` is a local imitation of Codal's API, including optional DDOS CAPTCHA simulation (`captcha-every=N` and `samples=<dir>`):

```bash
python tests/mock_codal.py 8765 0.05 captcha-every=25 samples=./samples &
python codal_downloader.py -c tests/config.example.toml
```

## Notes and disclaimer

- Codal may block requests from outside Iran or through VPNs.
- Keep `workers` and `delay` modest. Codal rate-limits heavy use.
- This is an unofficial tool with no connection to Codal.
Codal's web pages and API can change without notice, which may break this tool.

## License

[MIT](LICENSE)
