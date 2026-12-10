# Codal Downloader

Download **every announcement** of a Tehran Stock Exchange / Farabourse symbol from [Codal](https://codal.ir), along with all of its files: the HTML page, PDF, Excel, XBRL and every attachment. Each announcement gets its own folder.

The download can be paused and resumed, and running it again later fetches only what is new.


## Features

- **One folder per announcement**, named `date - title [tracing number]`, so folders sort by date.
- **All files**: announcement page (HTML), PDF, Excel, XBRL and all attachments.
- **Pause and resume**: press `Ctrl+C` at any time. Partly downloaded files are resumed from the byte where they stopped (HTTP Range).
- **Incremental updates**: announcements already on disk are skipped. No database is used; the state is the files themselves.
- **Configurable concurrency** (`--workers`) with automatic back-off when Codal rate-limits or shows a captcha.
- **Survives connection drops**: retries with exponential back-off for about 10 minutes before giving up until the next run.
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

## Usage

```bash
python codal_downloader.py فولاد
```

Write the symbol in Persian, exactly as it appears on codal.ir.

| Option | Default | Description |
|---|---|---|
| `-o, --out` | `codal_downloads` | Output root folder |
| `-w, --workers` | `3` | Announcements downloaded in parallel. High values trigger Codal's captcha. |
| `--delay` | `0.5` | Average pause in seconds before each request, per worker |
| `--retries` | `10` | Attempts per request before giving up until the next run |
| `--timeout` | `90` | Read timeout in seconds |
| `--skip` | | File kinds to skip, comma-separated: `html,pdf,excel,xbrl,attachment` |
| `--main-only` | off | Exclude announcements of subsidiaries |
| `--quick` | off | After one full run has finished, stop at the first listing page that is already on disk |
| `--max-pages` | `0` (all) | Read at most this many listing pages |
| `-v, --verbose` | off | More detailed logs |

### Output layout

```
codal_downloads/
└── فولاد/
    ├── 1402-01-31 - <announcement title> [1234567]/
    │   ├── letter.html
    │   ├── pdf.pdf
    │   ├── excel.xls
    │   ├── attachment_01_<description>.pdf
    │   └── _info.json          # written last; marks the announcement as complete
    ├── index.csv
    └── download.log
```

### How resume works

- A folder that contains `_info.json` is complete and is skipped on later runs.
- Each file is written as `<name>.part` first and renamed only once it is complete. A leftover `.part` file is resumed on the next run.
- A file the server reports as missing (for example HTTP 404) is recorded as `unavailable` in `_info.json` and is not requested again.

## Testing without Codal

`tests/mock_codal.py` is a small local imitation of Codal's API, useful for testing changes without sending requests to the real site:

```bash
python tests/mock_codal.py 8765 0.05 &
python codal_downloader.py فولاد -o out --delay 0 \
  --search-url http://127.0.0.1:8765/api/search/v2/q \
  --site-url http://127.0.0.1:8765/
```

## Notes and disclaimer

- Codal may block requests from outside Iran or through VPNs.
- Keep `--workers` and `--delay` modest. Codal rate-limits heavy use.
- This is an unofficial tool with no connection to Codal.
Codal's web pages and API can change without notice, which may break this tool.

## License

[MIT](LICENSE)
