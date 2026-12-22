# Release Notes

## 1.0.1 — 2026-12-22

Full English localization (repository, docs, GUI, CLI output).

### Changed
- README, CHANGELOG and the quick-start guide (`QUICKSTART.txt`, formerly `OKUBENI.txt`) are now in English.
- GUI, command-line help, progress output, HTML index, `report.txt` and Excel/CSV headers are in English.
- Output files renamed to English: `list.xlsx`, `filtered.mbox`, `report.txt`; default output folder is `output`.
- Settings file renamed: `settings.json` (formerly `ayarlar.json`).
- Windows launcher renamed: `Start.bat` (formerly `Baslat.bat`).
- Direction values in CSV/XLSX/HTML are `sent` / `received` (formerly `giden` / `gelen`).
- `eml/unknown-date/` for messages without a usable date (formerly `bilinmeyen-tarih`).

## 1.0.0 — 2026-12-17

Initial release.

### Features
- **Single-file `MailExport.exe` for Windows** (built with PyInstaller, no Python install required;
  embedded icon and version info, portable, `--selftest` supported).
- Streaming scan of 16 GB+ `.mbox` archives in 8 MB chunks without loading them into memory.
- Header-only parsing (never touches the body) — real measurement: 15.3 GB archive, 14,048 messages, **49 s (~320 MB/s)**.
- Sent/received classification:
  - **Sent**: messages whose `From`/`Sender` address matches yours (if you are the sender it always counts as sent).
  - **Received**: messages where your address appears in one of `To`, `Cc`, `Bcc`, `Delivered-To`, `X-Original-To`, `X-Envelope-To`, `Envelope-To`, `X-Delivered-To`, `Apparently-To`.
- Address normalization: case-insensitive (including Turkish `İ/ı`), `+tag` ignored, Gmail dots ignored, `Name <address>` format supported.
- Duplicate dropping by Message-ID (can be disabled).
- Outputs:
  - `list.xlsx` — Excel list (streamed without external libraries; frozen header + auto filter)
  - `index.csv` — same list as CSV (UTF-8 BOM, `;` delimited)
  - `index.html` — searchable/filterable web list in the browser
  - `eml/YYYY/YYYY-MM/*.eml` — one file per message (optional)
  - `filtered.mbox` — single filtered archive (optional)
  - `report.txt` — numeric summary + most frequent sender/recipient addresses in the archive
- Tkinter GUI (`MailExport.bat` to launch):
  - **Find my addresses (from archive)** — lists the most frequent addresses with counts, adds the selected ones
  - **Find archive** — searches the computer for `.mbox` files
  - Drag & drop an `.mbox` onto the `.bat` to open it preselected
  - Progress bar, speed, remaining time, cancel with partial outputs kept, remembered settings
- Command line: `-a`, `-f`, `-o`, `--format`, `--suggest`, `--no-dedupe`, `--quiet`.
- Unit tests: `python -m unittest discover -s tests -v`.

### Known limitations
- In old-style `mboxo` archives, an unescaped `From ` body line is treated as a boundary by the mbox format itself.
- `index.html` renders at most 400,000 rows; the full list is in `index.csv` / `list.xlsx`.
- Group/list messages that do not expose your address in any header (e.g. a Gmail group without `Delivered-To`) may not match.
