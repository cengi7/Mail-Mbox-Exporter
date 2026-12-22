# Mail Export — MBOX Filter

Streams through huge `.mbox` archives (16 GB+) without loading them into memory and extracts
**the messages that mention your own e-mail addresses** (sent + received).

## Download and run (no Python required)

👉 **[Download the latest release](https://github.com/cengi7/Mail-Mbox-Exporter/releases/latest)** → double-click
**`MailExport.exe`** inside the zip. No installation; it is a single portable file.
You can also drag and drop your `.mbox` file straight onto `MailExport.exe`.
Step-by-step instructions are in [`QUICKSTART.txt`](QUICKSTART.txt).

> **If Windows SmartScreen warns you ("Windows protected your PC"):**
> `.exe` is not code-signed, so Windows may show this warning. To avoid it completely:
> **(1)** double-click **`Start.bat`** in the zip instead of `MailExport.exe` — it clears the
> "downloaded from the internet" mark for you and launches the app without any warning; or
> **(2)** before extracting, right-click the zip → **Properties → Unblock → OK**.
> If the warning still appears: **More info → Run anyway** (it is shown once because the file is unsigned).

## Run from source (for developers)

1. Double-click **`MailExport.bat`** (opens the GUI).
2. **MBOX file:** pick your archive with Browse.
3. **My e-mail addresses:** type all addresses that belong to you (one per line or comma-separated).
   `first.last@gmail.com` and `First Last <first@site.com>` formats are both accepted.
4. **Output folder:** defaults to `output` next to the app (changeable).
5. Press **Start filtering**. A progress bar, speed and remaining time are shown.

Settings are saved to `settings.json` and restored on the next launch.

## What counts as "my mail"?

| Direction | Rule |
|---|---|
| **Sent** | The address in the `From` or `Sender` header matches yours (if you are the sender it always counts as `sent`) |
| **Received** | You are not the sender and your address appears in one of `To`, `Cc`, `Bcc`, `Delivered-To`, `X-Original-To`, `X-Envelope-To`, `Envelope-To`, `X-Delivered-To`, `Apparently-To` |

Address comparison is normalized:
- Case-insensitive (including Turkish İ/ı).
- `address+tag@site.com` → matches `address@site.com`.
- For Gmail/Googlemail addresses, dots are ignored (`a.b@gmail.com` = `ab@gmail.com`).

## Output folder

```
output/
├── list.xlsx                          Excel list: Date, Direction, From, To, Cc, Subject, Labels, Size, File, Message-ID
├── index.csv                          same list as CSV (; delimited, Excel-friendly)
├── index.html                         searchable web list (click a subject to open the .eml)
├── report.txt                         numeric summary + most frequent addresses in the archive
├── eml/                               each matching mail as a separate .eml file (optional)
│   └── 2022/2022-01/20220102-110000_a1b2c3d4e5.eml
└── filtered.mbox                      a single archive containing only the matches (optional)
```

**Quick start:** the **"Find my addresses (from archive)"** button on the toolbar lists the
most frequent addresses in the archive — pick yours from there if you are not sure.
**"Find archive"** searches your computer for `.mbox` files automatically.
You can also drag a `.mbox` file onto `MailExport.bat` and the GUI opens with it.
If you only need the list, untick the `.eml` and `filtered.mbox` options (much faster).

`.eml` files open one by one in Outlook, Thunderbird, Gmail "Import", etc.
`filtered.mbox` can be imported into Thunderbird directly.

**Duplicates:** if the same `Message-ID` appears in several folders (e.g. Inbox + Archive),
only the first one is written. Untick the option in the GUI / pass `--no-dedupe` on the CLI to disable.

## Command line usage

```bat
python mbox_filter.py "D:\archive.mbox" -a "me@example.com" -a "me@work.com" -o "D:\output"
```

Options:

| Option | Description |
|---|---|
| `-a, --address` | Your address (repeatable or comma-separated) |
| `-f, --addresses-file` | Text file with one address per line |
| `-o, --output` | Output folder (default `.\output`) |
| `--format eml,mbox,xlsx,html` | Output types to produce (default all; `csv` and `report.txt` are always written) |
| `--suggest` | List the most frequent addresses in the archive without filtering (to find your own address) |
| `--no-dedupe` | Do not drop duplicate Message-IDs |
| `--quiet` | Do not print the progress line |

List only (fastest):

```bat
python mbox_filter.py "D:\archive.mbox" -a "me@example.com" --format xlsx,html -o "D:\list"
```

## Performance

- The engine reads the file in 8 MB chunks and only parses the headers; RAM usage is
  independent of file size (stays in the tens of MB).
- Real measurement (this machine, 15.3 GB Gmail Takeout archive, 14,048 messages, list output):
  **49 seconds — ~320 MB/s**.
- With `.eml` + `filtered.mbox` enabled, output files are written too, so time depends on disk
  speed (roughly 8–15 min for a 16 GB archive).
- You can stop mid-run with **Cancel**; everything written so far stays in the folder.

## Notes / limitations

- Body lines starting with `From ` are escaped as `>From ` in standard mbox (mboxrd).
  Original message bytes are preserved as-is; in old mboxo archives with unescaped `From `
  lines, the mbox format itself may split the message at that point.
- Messages with broken/missing headers are not skipped; they are counted as "header could not
  be parsed" in `report.txt`.
- `index.html` renders at most 400,000 rows; the full list is always in `index.csv`.

## Requirements

- Windows 10/11 (the engine also runs on Linux/macOS; the `.bat` launchers are for Windows)
- Python 3.9+ (tested with 3.15 on this machine) — **no extra packages**, standard library only.

## Tests

```bat
python -m unittest discover -s tests -v
```

The tests cover chunk boundaries (from 8 bytes up to the full file size), RFC 2047 subject
decoding, CRLF line endings, Gmail dot/`+tag` matching, Turkish `İ/ı` normalization,
duplicate Message-ID dropping, messages without dates, cancellation, `.xlsx` validity and
address suggestion.

## Building the .exe (for developers)

```bat
python -m pip install pyinstaller
python -m PyInstaller --noconfirm --clean --onefile --windowed --name MailExport ^
  --icon assets/mail.ico --add-data "assets/mail.ico;." ^
  --version-file assets/version_info.txt --distpath dist --workpath build/work mbox_filter_gui.py
dist\MailExport.exe --selftest
```

Run these from the repository root (the generated `MailExport.spec`, `build/` and `dist/` are git-ignored).

`--selftest` exercises the engine on a small sample without opening the GUI (exit code 0 = success).
The `.exe` is portable: it writes its settings to `settings.json` next to it
(or `%APPDATA%\MailExport` if the folder is not writable).

## Files

```
Mail-Mbox-Exporter/
├── MailExport.bat            double-click launcher (.mbox can be dragged onto it, requires Python)
├── Start.bat                 launcher for the .exe package: clears the SmartScreen mark and opens the app
├── mbox_filter.py            core engine + command line (single file, no dependencies)
├── mbox_filter_gui.py        graphical interface (Tkinter) — .exe entry point
├── assets/                   application icon and Windows version info
├── tests/test_mbox_filter.py unit tests
├── QUICKSTART.txt            quick guide for .exe users (shipped inside the release package)
├── README.md                 this guide
├── CHANGELOG.md              release notes
└── LICENSE                   MIT
```

The GUI saves its last settings to `settings.json` (created after the first run, listed in
`.gitignore`). The `output/` folder is not tracked in the repository either.

## License

[MIT](LICENSE) © 2026 Cengiz KAYA
