#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Mail Export — graphical interface (Windows 11 / Tkinter)

Scans a large .mbox archive and extracts only your own messages (received + sent).
Core engine: mbox_filter.py (must live in the same folder).
"""

import json
import os
import queue
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import mbox_filter

APP_VERSION = "1.0.0"
APP_TITLE = "Mail Export — MBOX Filter  v%s" % APP_VERSION
FROZEN = getattr(sys, "frozen", False)

if FROZEN:
    # PyInstaller .exe: the folder containing the executable
    APP_DIR = os.path.dirname(os.path.abspath(sys.executable))
    RES_DIR = getattr(sys, "_MEIPASS", APP_DIR)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    RES_DIR = APP_DIR
SCRIPT_DIR = APP_DIR


def resource_path(name):
    return os.path.join(RES_DIR, name)


def _writable_dir(path):
    try:
        os.makedirs(path, exist_ok=True)
        probe = os.path.join(path, ".write_test.tmp")
        with open(probe, "w") as f:
            f.write("x")
        os.remove(probe)
        return True
    except Exception:
        return False


# Settings and default output: keep them next to the exe/script when that folder
# is writable (portable); otherwise (e.g. Program Files) under %APPDATA%\MailExport.
if _writable_dir(APP_DIR):
    DATA_DIR = APP_DIR
else:
    DATA_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "MailExport")
    os.makedirs(DATA_DIR, exist_ok=True)

SETTINGS_PATH = os.path.join(DATA_DIR, "settings.json")
DEFAULT_OUT = os.path.join(DATA_DIR, "output")


def human_size(n):
    n = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return ("%.0f %s" % (n, unit)) if unit == "B" else ("%.1f %s" % (n, unit))
        n /= 1024.0
    return "%.1f TB" % n


def human_time(sec):
    sec = int(max(0, sec))
    h, rem = divmod(sec, 3600)
    m, s = divmod(rem, 60)
    if h:
        return "%dh %02dm" % (h, m)
    if m:
        return "%dm %02ds" % (m, s)
    return "%ds" % s


class App(tk.Tk):
    def __init__(self, initial_mbox=None):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("860x680")
        self.minsize(740, 600)
        try:
            ttk.Style(self).theme_use("vista")
        except tk.TclError:
            pass
        try:
            ico = resource_path("mail.ico")
            if os.path.isfile(ico):
                self.iconbitmap(default=ico)
        except Exception:
            pass

        self._running = False
        self._task = None            # 'filter' | 'scan' | 'find'
        self._cancel = threading.Event()
        self._progress = None
        self._result = None
        self._scan_result = None
        self._find_result = None
        self._last_out = None
        self._q = queue.Queue()

        self._build_ui()
        self._load_settings()
        if initial_mbox and os.path.isfile(initial_mbox):
            self.var_mbox.set(os.path.normpath(initial_mbox))
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(200, self._poll)

    # ------------------------------------------------------------------ UI
    def _build_ui(self):
        pad = {"padx": 10, "pady": 4}
        main = ttk.Frame(self)
        main.pack(fill="both", expand=True, padx=6, pady=6)

        # --- Input frame
        box = ttk.LabelFrame(main, text="1) Settings")
        box.pack(fill="x", padx=4, pady=4)

        self.var_mbox = tk.StringVar()
        self.var_out = tk.StringVar(value=DEFAULT_OUT)
        self.var_eml = tk.BooleanVar(value=True)
        self.var_mbox_out = tk.BooleanVar(value=True)
        self.var_xlsx = tk.BooleanVar(value=True)
        self.var_html = tk.BooleanVar(value=True)
        self.var_dedupe = tk.BooleanVar(value=True)

        row = 0
        ttk.Label(box, text="MBOX file:").grid(row=row, column=0, sticky="w", **pad)
        e1 = ttk.Entry(box, textvariable=self.var_mbox)
        e1.grid(row=row, column=1, sticky="ew", **pad)
        f1 = ttk.Frame(box)
        f1.grid(row=row, column=2, sticky="e", **pad)
        ttk.Button(f1, text="Browse...", command=self._pick_mbox).pack(side="left")
        ttk.Button(f1, text="Find archive", command=self._find_mbox).pack(side="left", padx=(6, 0))

        row += 1
        ttk.Label(box, text="My e-mail addresses:").grid(row=row, column=0, sticky="nw", **pad)
        self.txt_addrs = tk.Text(box, height=3, wrap="word", font=("Segoe UI", 10))
        self.txt_addrs.grid(row=row, column=1, sticky="ew", **pad)
        ttk.Button(box, text="Find my addresses\n(from archive)", command=self._suggest_addresses)\
            .grid(row=row, column=2, sticky="nsew", **pad)
        ttk.Label(box, text="(Enter multiple addresses one per line or comma-separated. "
                            "E.g. first.last@gmail.com — the 'Name <name@site.com>' format is also accepted.)",
                  foreground="#666").grid(row=row + 1, column=1, columnspan=2, sticky="w", padx=10)

        row += 2
        ttk.Label(box, text="Output folder:").grid(row=row, column=0, sticky="w", **pad)
        ttk.Entry(box, textvariable=self.var_out).grid(row=row, column=1, sticky="ew", **pad)
        ttk.Button(box, text="Browse...", command=self._pick_out).grid(row=row, column=2, sticky="w", **pad)

        row += 1
        opt = ttk.Frame(box)
        opt.grid(row=row, column=0, columnspan=3, sticky="w", padx=10, pady=6)
        ttk.Checkbutton(opt, text="list.xlsx (Excel list)",
                        variable=self.var_xlsx).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(opt, text="index.html (web list)",
                        variable=self.var_html).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(opt, text=".eml files (one per message)",
                        variable=self.var_eml).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(opt, text="filtered.mbox",
                        variable=self.var_mbox_out).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(opt, text="Skip duplicates",
                        variable=self.var_dedupe).pack(side="left")

        box.columnconfigure(1, weight=1)

        # --- Action frame
        box2 = ttk.LabelFrame(main, text="2) Run")
        box2.pack(fill="x", padx=4, pady=4)

        self.btn_start = ttk.Button(box2, text="Start filtering", command=self._start)
        self.btn_start.pack(side="left", padx=10, pady=8)
        self.btn_cancel = ttk.Button(box2, text="Cancel", command=self._do_cancel, state="disabled")
        self.btn_cancel.pack(side="left", padx=(0, 10), pady=8)
        self.btn_open = ttk.Button(box2, text="Open output folder", command=self._open_out, state="disabled")
        self.btn_open.pack(side="left", padx=(0, 10), pady=8)

        self.pbar = ttk.Progressbar(box2, mode="determinate", maximum=100)
        self.pbar.pack(fill="x", padx=10, pady=(2, 4))
        self.lbl_status = ttk.Label(box2, text="Ready. Choose your MBOX file and enter your e-mail addresses.")
        self.lbl_status.pack(anchor="w", padx=10, pady=(0, 8))

        # --- Log
        box3 = ttk.LabelFrame(main, text="Log")
        box3.pack(fill="both", expand=True, padx=4, pady=4)
        self.log = ScrolledText(box3, height=10, state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, padx=6, pady=6)

    # --------------------------------------------------------------- settings
    def _load_settings(self):
        try:
            with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
                s = json.load(f)
        except Exception:
            return
        self.var_mbox.set(s.get("mbox", ""))
        self.var_out.set(s.get("out", DEFAULT_OUT) or DEFAULT_OUT)
        self.txt_addrs.insert("1.0", s.get("addresses", ""))
        self.var_eml.set(bool(s.get("eml", True)))
        self.var_mbox_out.set(bool(s.get("mbox_out", True)))
        self.var_xlsx.set(bool(s.get("xlsx", True)))
        self.var_html.set(bool(s.get("html", True)))
        self.var_dedupe.set(bool(s.get("dedupe", True)))
        if s.get("last_out") and os.path.isdir(s["last_out"]):
            self._last_out = s["last_out"]

    def _save_settings(self):
        s = {
            "mbox": self.var_mbox.get().strip(),
            "out": self.var_out.get().strip(),
            "addresses": self.txt_addrs.get("1.0", "end").strip(),
            "eml": self.var_eml.get(),
            "mbox_out": self.var_mbox_out.get(),
            "xlsx": self.var_xlsx.get(),
            "html": self.var_html.get(),
            "dedupe": self.var_dedupe.get(),
            "last_out": self._last_out or "",
        }
        try:
            with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
                json.dump(s, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    # ---------------------------------------------------------------- actions
    def _pick_mbox(self):
        initial = os.path.dirname(self.var_mbox.get()) if self.var_mbox.get() else SCRIPT_DIR
        p = filedialog.askopenfilename(
            title="Select the MBOX archive",
            initialdir=initial if os.path.isdir(initial) else SCRIPT_DIR,
            filetypes=[("MBOX files", "*.mbox"), ("All files", "*.*")])
        if p:
            self.var_mbox.set(os.path.normpath(p))

    def _pick_out(self):
        initial = self.var_out.get() or SCRIPT_DIR
        p = filedialog.askdirectory(title="Select the output folder",
                                    initialdir=initial if os.path.isdir(initial) else SCRIPT_DIR)
        if p:
            self.var_out.set(os.path.normpath(p))

    def _log(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text.rstrip() + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _open_out(self):
        target = self._last_out or self.var_out.get().strip()
        if target and os.path.isdir(target):
            try:
                os.startfile(target)  # type: ignore[attr-defined]
            except Exception as exc:
                messagebox.showerror(APP_TITLE, "Could not open the folder: %s" % exc)

    def _start(self):
        if self._running:
            return
        mbox = self.var_mbox.get().strip().strip('"')
        if not mbox or not os.path.isfile(mbox):
            messagebox.showwarning(APP_TITLE, "Please select a valid MBOX file.")
            return
        addrs = mbox_filter.parse_address_list(self.txt_addrs.get("1.0", "end"))
        if not addrs:
            messagebox.showwarning(APP_TITLE, "Please enter at least one e-mail address.")
            return
        out = self.var_out.get().strip().strip('"') or DEFAULT_OUT
        formats = []
        if self.var_eml.get():
            formats.append("eml")
        if self.var_mbox_out.get():
            formats.append("mbox")
        if self.var_xlsx.get():
            formats.append("xlsx")
        if self.var_html.get():
            formats.append("html")
        if not formats:
            messagebox.showwarning(APP_TITLE, "You must select at least one output type.")
            return
        dedupe = self.var_dedupe.get()

        self._save_settings()
        try:
            os.makedirs(out, exist_ok=True)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, "Could not create the output folder:\n%s" % exc)
            return

        self._running = True
        self._task = "filter"
        self._cancel.clear()
        self._progress = None
        self._result = None
        self.pbar["value"] = 0
        self._last_out = out
        self.btn_start.configure(state="disabled")
        self.btn_cancel.configure(state="normal")
        self.btn_open.configure(state="disabled")
        self.lbl_status.configure(text="Scanning...")
        self._log("=" * 70)
        self._log("Started: %s" % time.strftime("%Y-%m-%d %H:%M:%S"))
        self._log("Archive : %s (%s)" % (mbox, human_size(os.path.getsize(mbox))))
        self._log("Address : %s" % ", ".join(addrs))
        self._log("Output  : %s  [%s]" % (out, ", ".join(formats)))

        t = threading.Thread(target=self._worker, args=(mbox, addrs, out, tuple(formats), dedupe),
                             daemon=True)
        t.start()

    def _worker(self, mbox, addrs, out, formats, dedupe):
        try:
            stats = mbox_filter.filter_mbox(
                [mbox], addrs, out, formats=formats, dedupe=dedupe,
                progress=self._on_progress, cancel=self._cancel)
            self._result = ("ok", stats)
        except mbox_filter.Cancelled:
            self._result = ("cancelled", None)
        except Exception as exc:  # noqa: BLE001
            self._result = ("error", "%s: %s" % (type(exc).__name__, exc))

    def _on_progress(self, info):
        # Called from the worker thread; assignment only (thread-safe).
        self._progress = info

    def _do_cancel(self):
        if self._running:
            self._cancel.set()
            self.btn_cancel.configure(state="disabled")
            self.lbl_status.configure(text="Cancelling...")

    # --------------------------------------------------- find addresses in archive
    def _suggest_addresses(self):
        if self._running:
            return
        mbox = self.var_mbox.get().strip().strip('"')
        if not mbox or not os.path.isfile(mbox):
            messagebox.showwarning(APP_TITLE, "Select the MBOX file first.")
            return
        self._running = True
        self._task = "scan"
        self._cancel.clear()
        self._progress = None
        self._scan_result = None
        self.pbar["value"] = 0
        self.btn_start.configure(state="disabled")
        self.btn_cancel.configure(state="normal")
        self.lbl_status.configure(text="Scanning addresses...")
        threading.Thread(target=self._scan_worker, args=(mbox,), daemon=True).start()

    def _scan_worker(self, mbox):
        try:
            cands = mbox_filter.scan_top_addresses([mbox], top=25,
                                                   progress=self._on_progress,
                                                   cancel=self._cancel)
            self._scan_result = ("ok", cands)
        except mbox_filter.Cancelled:
            self._scan_result = ("cancelled", None)
        except Exception as exc:  # noqa: BLE001
            self._scan_result = ("error", "%s: %s" % (type(exc).__name__, exc))

    def _show_suggest_dialog(self, cands):
        if not cands:
            messagebox.showinfo(APP_TITLE, "No addresses found in the archive.")
            return
        existing = set(mbox_filter.parse_address_list(self.txt_addrs.get("1.0", "end")))
        dlg = tk.Toplevel(self)
        dlg.title("Find my addresses")
        dlg.geometry("560x460")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text="Most frequent addresses in the archive. Tick the ones that belong to you:",
                  padding=10).pack(anchor="w")
        frm = ttk.Frame(dlg)
        frm.pack(fill="both", expand=True, padx=10)
        canvas = tk.Canvas(frm, highlightthickness=0)
        sb = ttk.Scrollbar(frm, orient="vertical", command=canvas.yview)
        inner = ttk.Frame(canvas)
        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        canvas.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        inner.bind("<MouseWheel>", lambda e: canvas.yview_scroll(int(-e.delta / 120), "units"))

        checks = []
        for i, c in enumerate(cands[:15]):
            var_c = tk.BooleanVar(value=(i == 0 and c["address"] not in existing))
            txt = "%-42s  sender: %d   recipient: %d   total: %d" % (
                c["address"], c["from"], c["to"], c["total"])
            if c["address"] in existing:
                txt += "   (already in list)"
            ttk.Checkbutton(inner, text=txt, variable=var_c).pack(anchor="w", pady=2)
            checks.append((c["address"], var_c))

        btns = ttk.Frame(dlg)
        btns.pack(fill="x", padx=10, pady=10)

        def add_selected():
            picked = [a for a, v in checks if v.get() and a not in existing]
            if picked:
                cur = self.txt_addrs.get("1.0", "end").strip()
                new = (cur + ("\n" if cur else "") + "\n".join(picked))
                self.txt_addrs.delete("1.0", "end")
                self.txt_addrs.insert("1.0", new)
            dlg.destroy()

        ttk.Button(btns, text="Add selected", command=add_selected).pack(side="right")
        ttk.Button(btns, text="Cancel", command=dlg.destroy).pack(side="right", padx=(0, 8))

    # ------------------------------------------------------- auto-find archive
    def _find_mbox(self):
        if self._running:
            return
        self._running = True
        self._task = "find"
        self._cancel.clear()
        self._progress = None
        self._find_result = None
        self.btn_start.configure(state="disabled")
        self.lbl_status.configure(text="Searching the computer for .mbox files...")
        threading.Thread(target=self._find_worker, daemon=True).start()

    def _find_worker(self):
        try:
            self._find_result = ("ok", mbox_filter.find_mbox_files())
        except Exception as exc:  # noqa: BLE001
            self._find_result = ("error", "%s: %s" % (type(exc).__name__, exc))

    def _show_find_dialog(self, found):
        if not found:
            messagebox.showinfo(APP_TITLE, "No .mbox files found on the computer.\n"
                                           "You can pick the file manually with 'Browse...'.")
            return
        if len(found) == 1:
            self.var_mbox.set(os.path.normpath(found[0]))
            return
        dlg = tk.Toplevel(self)
        dlg.title("Found .mbox files")
        dlg.geometry("760x380")
        dlg.transient(self)
        dlg.grab_set()
        ttk.Label(dlg, text="Choose an archive (double-click):", padding=10).pack(anchor="w")
        lb = tk.Listbox(dlg, font=("Segoe UI", 9))
        lb.pack(fill="both", expand=True, padx=10)
        for p in found[:200]:
            try:
                sz = human_size(os.path.getsize(p))
            except OSError:
                sz = "?"
            lb.insert("end", "%-10s  %s" % (sz, p))

        def choose(_evt=None):
            sel = lb.curselection()
            if sel:
                self.var_mbox.set(os.path.normpath(found[sel[0]]))
                dlg.destroy()

        lb.bind("<Double-Button-1>", choose)
        ttk.Button(dlg, text="Select", command=choose).pack(pady=8)

    def _poll(self):
        if self._running:
            info = self._progress
            if info:
                total = info.get("bytes_total") or 0
                done = info.get("bytes_done") or 0
                pct = (done * 100.0 / total) if total else 0.0
                self.pbar["value"] = min(100.0, pct)
                elapsed = info.get("elapsed") or 0.0
                speed = info.get("speed_mb_s") or 0.0
                eta = ""
                if speed > 0.05 and total > done:
                    eta = " | ETA ~%s" % human_time((total - done) / (speed * 1048576.0))
                if self._task == "scan":
                    self.lbl_status.configure(
                        text="Scanning addresses: %%%.0f | %s / %s | %.1f MB/s%s"
                             % (pct, human_size(done), human_size(total), speed, eta))
                else:
                    self.lbl_status.configure(
                        text="%%%5.1f  |  %s / %s  |  messages: %s  |  matched: %s  |  %.1f MB/s%s"
                             % (pct, human_size(done), human_size(total),
                                format(info.get("messages", 0), ","),
                                format(info.get("matched", 0), ","), speed, eta))

            if self._task == "filter":
                res = self._result
                if res is not None:
                    self._result = None
                    self._finish(*res)
            elif self._task == "scan":
                res = self._scan_result
                if res is not None:
                    self._scan_result = None
                    self._running = False
                    self._task = None
                    self.btn_start.configure(state="normal")
                    self.btn_cancel.configure(state="disabled")
                    self.lbl_status.configure(text="Address scan completed.")
                    if res[0] == "ok":
                        self._show_suggest_dialog(res[1])
                    elif res[0] == "error":
                        messagebox.showerror(APP_TITLE, "Address scan error:\n\n%s" % res[1])
            elif self._task == "find":
                res = self._find_result
                if res is not None:
                    self._find_result = None
                    self._running = False
                    self._task = None
                    self.btn_start.configure(state="normal")
                    self.btn_cancel.configure(state="disabled")
                    self.lbl_status.configure(text="Ready.")
                    if res[0] == "ok":
                        self._show_find_dialog(res[1])
                    else:
                        messagebox.showerror(APP_TITLE, "Search error:\n\n%s" % res[1])
        self.after(200, self._poll)

    def _finish(self, status, payload):
        self._running = False
        self._task = None
        self.btn_start.configure(state="normal")
        self.btn_cancel.configure(state="disabled")
        if status == "ok":
            st = payload
            self.pbar["value"] = 100
            self.lbl_status.configure(text="Completed. Unique matched messages: %s"
                                           % format(st.unique, ","))
            self._log("")
            self._log("COMPLETED  (%.1f s, average %.1f MB/s)"
                      % (st.elapsed, (st.bytes_in / 1048576.0 / st.elapsed) if st.elapsed > 0.01 else 0.0))
            self._log("  Messages scanned      : %s" % format(st.total_messages, ","))
            self._log("  Matched (received+sent): %s" % format(st.matched, ","))
            self._log("    Sent                 : %s" % format(st.sent, ","))
            self._log("    Received             : %s" % format(st.received, ","))
            self._log("  Duplicates (skipped)  : %s" % format(st.duplicates, ","))
            self._log("  .eml files written    : %s" % format(st.eml_written, ","))
            self._log("  mbox messages written : %s (%s)"
                      % (format(st.mbox_written, ","), human_size(st.mbox_bytes)))
            self._log("  Output folder         : %s" % self._last_out)
            self._log("  List files            : list.xlsx, index.csv, index.html, report.txt")
            self.btn_open.configure(state="normal")
            if st.unique == 0:
                messagebox.showwarning(
                    APP_TITLE,
                    "No matching messages found.\n\nIs the address you typed correct? "
                    "Use the 'Find my addresses (from archive)' button to see addresses in the archive.\n"
                    "Details are in report.txt.")
            elif messagebox.askyesno(APP_TITLE,
                                     "Filtering completed.\n\nUnique matched messages: %s\nOutput folder:\n%s\n\nOpen the folder now?"
                                     % (format(st.unique, ","), self._last_out)):
                self._open_out()
        elif status == "cancelled":
            self.lbl_status.configure(text="Cancelled. Partial outputs remain in the folder.")
            self._log("CANCELLED — partial outputs: %s" % self._last_out)
            if os.path.isdir(self._last_out or ""):
                self.btn_open.configure(state="normal")
        else:
            self.lbl_status.configure(text="An error occurred.")
            self._log("ERROR: %s" % payload)
            messagebox.showerror(APP_TITLE, "An error occurred during the operation:\n\n%s" % payload)

    def _on_close(self):
        if self._running:
            if not messagebox.askyesno(APP_TITLE, "An operation is still running. Close anyway?"):
                return
            self._cancel.set()
        self._save_settings()
        self.destroy()


def _selftest():
    """--selftest: exercises the engine on a tiny sample without opening the UI (package check)."""
    import shutil
    import tempfile
    tmp = tempfile.mkdtemp(prefix="mailexport_selftest_")
    try:
        m = os.path.join(tmp, "t.mbox")
        with open(m, "wb") as f:
            f.write(b"From a@b.com Mon Jan  3 09:30:00 2022\n"
                    b"From: Ali <ali@foo.com>\nTo: cengiz@example.com\nSubject: test\n"
                    b"Date: Mon, 3 Jan 2022 09:30:00 +0000\nMessage-ID: <s1@x>\n\nbody\n\n")
        out = os.path.join(tmp, "out")
        st = mbox_filter.filter_mbox(m, ["cengiz@example.com"], out,
                                     formats=("eml", "mbox", "xlsx", "html"),
                                     progress=lambda i: None)
        ok = (st.unique == 1 and st.received == 1
              and os.path.isfile(os.path.join(out, "list.xlsx"))
              and os.path.isfile(os.path.join(out, "index.html")))
        return 0 if ok else 2
    except Exception:
        return 3
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    if "--selftest" in sys.argv:
        sys.exit(_selftest())
    # Crisp rendering on high-DPI screens (Windows)
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    app = App(initial_mbox=(sys.argv[1] if len(sys.argv) > 1 else None))
    app.mainloop()


if __name__ == "__main__":
    main()
