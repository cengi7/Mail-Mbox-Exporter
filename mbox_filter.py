#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
mbox_filter.py — Büyük .mbox arşivlerini akış (streaming) hâlinde tarar ve
içinde kendi e-posta adreslerinizin geçtiği mesajları (gelen + giden) ayıklar.

Özellikler
----------
* 16 GB+ mbox dosyalarını belleğe yüklemeden 8 MB'lık parçalarla okur.
* Yalnızca başlıkları ayrıştırır (gövdeye hiç dokunmaz), bu yüzden çok hızlıdır.
* Gelen: To/Cc/Bcc/Delivered-To/X-Original-To/... adreslerinden biri sizin adresiniz.
  Giden : From/Sender adreslerinden biri sizin adresiniz.
* E-posta adresleri normalize edilir: büyük/küçük harf farkı yok sayılır,
  "+etiket" ekleri yok sayılır, Gmail/Googlemail noktaları yok sayılır.
* Çıktılar: .eml dosyaları (yıl/ay klasörlerinde), filtrelenmiş .mbox,
  index.csv (Excel uyumlu), index.html (aranabilir özet) ve rapor.txt.
* Message-ID'ye göre yinelenen mesajları atlar (isteğe bağlı kapatılabilir).

Yalnızca Python standart kütüphanesi kullanılır (Python 3.9+).
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import html as html_mod
import os
import re
import sys
import time
import zipfile
from collections import Counter
from dataclasses import dataclass
from email.header import Header, decode_header
from email.parser import BytesHeaderParser
from email.utils import getaddresses, parsedate_to_datetime

__version__ = "1.0.0"

CHUNK_SIZE = 8 * 1024 * 1024          # okuma parçası boyutu (8 MB)
HTML_ROW_LIMIT = 400_000              # index.html'e yazılacak azami satır

FROM_HEADERS = ("from", "sender", "resent-from")
TO_HEADERS = (
    "to", "cc", "bcc", "resent-to", "resent-cc",
    "delivered-to", "x-original-to", "x-envelope-to", "envelope-to",
    "x-delivered-to", "apparently-to",
)
ALL_ADDR_HEADERS = FROM_HEADERS + TO_HEADERS

_HEADER_PARSER = BytesHeaderParser()


class Cancelled(Exception):
    """Kullanıcı işlemi iptal etti."""


@dataclass
class Stats:
    bytes_in: int = 0
    total_messages: int = 0
    matched: int = 0
    sent: int = 0
    received: int = 0
    duplicates: int = 0
    unparsed: int = 0
    eml_written: int = 0
    mbox_written: int = 0
    mbox_bytes: int = 0
    elapsed: float = 0.0
    cancelled: bool = False

    @property
    def unique(self) -> int:
        return self.matched - self.duplicates


# ---------------------------------------------------------------------------
# Adres yardımcıları
# ---------------------------------------------------------------------------

def _parse_addrs(value: str):
    try:
        return getaddresses([value], strict=False)
    except TypeError:               # Python <= 3.11
        return getaddresses([value])


def canonical_addr(addr: str) -> str:
    """Adresi karşılaştırma için sadeleştirir. Geçersizse '' döner."""
    addr = (addr or "").strip().strip("<>").strip()
    # Türkçe büyük İ / küçük ı ve Latin I sorunlarını önceden gider
    addr = addr.replace("İ", "i").replace("I", "i").replace("ı", "i").lower()
    if not addr or "@" not in addr or " " in addr:
        return ""
    local, _, domain = addr.rpartition("@")
    if not local or not domain:
        return ""
    local = local.split("+", 1)[0]
    if not local:
        return ""
    if domain in ("gmail.com", "googlemail.com"):
        domain = "gmail.com"
        local = local.replace(".", "")
    return local + "@" + domain


def parse_address_list(text: str) -> list[str]:
    """Kullanıcı girdisinden ('Ad <a@b.com>, c@d.com' gibi) adres listesi üretir."""
    out: list[str] = []
    for chunk in re.split(r"[\r\n,;]+", text or ""):
        chunk = chunk.strip()
        if not chunk or "@" not in chunk:
            continue
        found = [a for _, a in _parse_addrs(chunk) if "@" in a]
        if not found:
            found = [chunk.strip("<> ")]
        for a in found:
            ca = canonical_addr(a)
            if ca and ca not in out:
                out.append(ca)
    return out


# ---------------------------------------------------------------------------
# mbox akış okuyucusu
# ---------------------------------------------------------------------------

def iter_messages(path: str, on_chunk=None):
    """
    mbox dosyasını parça parça okur; her mesaj için
    (envelope_line: bytes, raw_message: bytes, offset: int) üretir.

    envelope_line : "From " satırının "From " sonrasındaki kısmı
    raw_message   : gövde (başlıklar dahil), "From " ayraç satırı hariç
    offset        : mesajın dosyadaki başlangıç baytı
    on_chunk      : işlenen bayt sayısıyla periyodik çağrılır (ilerleme için)
    """
    carry = b""
    pos_base = 0
    cur_env = None
    cur_parts: list[bytes] = []
    cur_off = 0
    have_sep = False
    preamble: list[bytes] = []

    with open(path, "rb") as f:
        while True:
            chunk = f.read(CHUNK_SIZE)
            if not chunk:
                break
            buf = carry + chunk
            nl = buf.rfind(b"\n")
            if nl == -1:                    # parça içinde satır sonu yok: biriktir
                carry = buf
                continue
            safe = buf[: nl + 1]            # satır sınırında biten güvenli kısım
            carry = buf[nl + 1 :]

            seps: list[int] = []
            if safe.startswith(b"From "):
                seps.append(0)
            i = safe.find(b"\nFrom ")
            while i != -1:
                seps.append(i + 1)
                i = safe.find(b"\nFrom ", i + 1)

            if seps:
                have_sep = True
                preamble = []
                body_start = 0
                for p in seps:
                    if cur_env is not None:
                        if p > body_start:
                            cur_parts.append(safe[body_start:p])
                        yield cur_env, b"".join(cur_parts), cur_off
                    eol = safe.find(b"\n", p)
                    cur_env = safe[p + 5 : eol] if eol != -1 else b""
                    cur_off = pos_base + p
                    cur_parts = []
                    body_start = eol + 1 if eol != -1 else len(safe)
                if body_start < len(safe):
                    cur_parts.append(safe[body_start:])
            elif cur_env is None:
                if not have_sep:
                    preamble.append(safe)
            else:
                cur_parts.append(safe)

            pos_base += len(safe)
            if on_chunk is not None:
                on_chunk(pos_base)

    if cur_env is not None:
        if carry:
            cur_parts.append(carry)
        yield cur_env, b"".join(cur_parts), cur_off
    elif not have_sep:
        full = b"".join(preamble) + carry
        if full.strip():
            yield b"", full, 0


# ---------------------------------------------------------------------------
# Başlık ayrıştırma
# ---------------------------------------------------------------------------

def parse_message_headers(raw: bytes):
    """Yalnızca başlık bloğunu ayrıştırır (gövde kopyalanmaz)."""
    i1 = raw.find(b"\r\n\r\n")
    i2 = raw.find(b"\n\n")
    cands = [i for i in (i1, i2) if i != -1]
    head = raw[: min(cands)] if cands else raw
    try:
        return _HEADER_PARSER.parsebytes(head)
    except Exception:
        return None


def _decode_value(v) -> str:
    if isinstance(v, Header):
        try:
            return str(v)
        except Exception:
            return ""
    try:
        s = str(v)
    except Exception:
        return ""
    if "=?" not in s:
        return s
    try:
        out = []
        for part, cs in decode_header(s):
            if isinstance(part, bytes):
                try:
                    out.append(part.decode(cs or "utf-8", "replace"))
                except (LookupError, UnicodeError, ValueError):
                    out.append(part.decode("utf-8", "replace"))
            else:
                out.append(part)
        return "".join(out)
    except Exception:
        return s


def _header_text(msg, name: str) -> str:
    """Başlığı çözülmüş, tek satırlık metin olarak döndürür."""
    try:
        vals = msg.get_all(name)
    except Exception:
        vals = None
    if not vals:
        return ""
    parts = []
    for v in vals:
        t = _decode_value(v).replace("\r", " ").replace("\n", " ")
        t = re.sub(r"\s+", " ", t).strip()
        if t:
            parts.append(t)
    return " | ".join(parts)


def collect_addresses(msg):
    """Mesajdan normalize edilmiş (gonderen_kume, alici_kume) döndürür."""
    senders: set[str] = set()
    recipients: set[str] = set()
    for name in ALL_ADDR_HEADERS:
        try:
            vals = msg.get_all(name)
        except Exception:
            vals = None
        if not vals:
            continue
        target = senders if name in FROM_HEADERS else recipients
        for v in vals:
            try:
                s = str(v)
            except Exception:
                continue
            if not s:
                continue
            for _dn, addr in _parse_addrs(s):
                ca = canonical_addr(addr)
                if ca:
                    target.add(ca)
    return senders, recipients


def parse_date(msg, env: bytes):
    """Date başlığından yerel saatli datetime üretir; olmazsa envelope tarihine bakar."""
    dt = None
    raw_date = _header_text(msg, "date")
    if raw_date:
        try:
            dt = parsedate_to_datetime(raw_date)
        except Exception:
            dt = None
    if dt is not None and dt.tzinfo is not None:
        try:
            dt = dt.astimezone().replace(tzinfo=None)
        except Exception:
            dt = dt.replace(tzinfo=None)
    if dt is None and env:
        parts = env.decode("latin-1", "replace").split()
        if len(parts) >= 3:
            try:
                dt = parsedate_to_datetime(" ".join(parts[1:]))
                if dt.tzinfo is not None:
                    dt = dt.astimezone().replace(tzinfo=None)
            except Exception:
                dt = None
    if dt is not None and (dt.year < 1970 or dt.year > 2100):
        dt = None
    return dt


# ---------------------------------------------------------------------------
# Ana filtreleme
# ---------------------------------------------------------------------------

def _human_size(n: float) -> str:
    n = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if n < 1024 or unit == "TB":
            return ("%.0f %s" % (n, unit)) if unit == "B" else ("%.1f %s" % (n, unit))
        n /= 1024.0
    return "%.1f TB" % n


# ---------------------------------------------------------------------------
# Akış halinde .xlsx (Excel) yazıcı — harici kütüphane gerektirmez
# ---------------------------------------------------------------------------

_XML_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_XLSX_MAX_CELL = 32000          # Excel hücre sınırı 32767 karakter


def _xml_escape(s: str) -> str:
    s = _XML_ILLEGAL.sub("", s)
    if len(s) > _XLSX_MAX_CELL:
        s = s[:_XLSX_MAX_CELL] + "…"
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
             .replace('"', "&quot;"))


def _col_letter(idx: int) -> str:
    """1 -> A, 26 -> Z, 27 -> AA ..."""
    out = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        out = chr(65 + rem) + out
    return out


class XlsxListWriter:
    """
    Satırları doğrudan zip akışına yazdığı için milyonlarca satırda bile
    belleği şişirmez. Excel'de başlık satırı sabit (frozen) ve filtreli açılır.
    """

    HEADERS = ["Tarih", "Yön", "Kimden", "Kime", "Cc", "Konu", "Etiketler",
               "Boyut (KB)", "Dosya", "Message-ID"]
    WIDTHS = [19, 12, 38, 38, 28, 60, 24, 11, 44, 30]
    MAX_ROWS = 1_048_575

    _PREFIX = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '</sheetView></sheetViews>'
        '<cols>' + "".join(
            '<col min="%d" max="%d" width="%d" customWidth="1"/>' % (i + 1, i + 1, w)
            for i, w in enumerate(WIDTHS)) + '</cols>'
        '<sheetData>'
    )

    def __init__(self, path: str):
        self.path = path
        self._tmp = path + ".tmp"
        self._zf = zipfile.ZipFile(self._tmp, "w", zipfile.ZIP_DEFLATED, allowZip64=True)
        self._sheet = self._zf.open("xl/worksheets/sheet1.xml", "w", force_zip64=True)
        self._sheet.write(self._PREFIX.encode("utf-8"))
        self._write_row(1, [_xml_escape(h) for h in self.HEADERS], style=1, raw_text=True)
        self.rows = 0
        self.truncated = False
        self._closed = False

    def _write_row(self, r, values, style=0, raw_text=False):
        cells = []
        for ci, v in enumerate(values, 1):
            ref = "%s%d" % (_col_letter(ci), r)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                cells.append('<c r="%s" s="%d"><v>%s</v></c>' % (ref, style, v))
            else:
                txt = str(v) if raw_text else _xml_escape(str(v))
                cells.append('<c r="%s" t="inlineStr" s="%d"><is><t xml:space="preserve">%s</t></is></c>'
                             % (ref, style, txt))
        self._sheet.write(('<row r="%d">%s</row>' % (r, "".join(cells))).encode("utf-8"))

    def add_row(self, values):
        if self.rows >= self.MAX_ROWS:
            self.truncated = True
            return False
        self._write_row(self.rows + 2, values)
        self.rows += 1
        return True

    def close(self):
        if self._closed:
            return
        self._closed = True
        try:
            last = self.rows + 1
            suffix = ('</sheetData><autoFilter ref="A1:%s%d"/></worksheet>'
                      % (_col_letter(len(self.HEADERS)), last))
            self._sheet.write(suffix.encode("utf-8"))
            self._sheet.close()
            self._zf.writestr("[Content_Types].xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                '</Types>')
            self._zf.writestr("_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                '</Relationships>')
            self._zf.writestr("xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Mailler" sheetId="1" r:id="rId1"/></sheets></workbook>')
            self._zf.writestr("xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                '</Relationships>')
            self._zf.writestr("xl/styles.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
                '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
                '<fills count="2"><fill><patternFill patternType="none"/></fill>'
                '<fill><patternFill patternType="gray125"/></fill></fills>'
                '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
                '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
                '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
                '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
                '</styleSheet>')
        finally:
            try:
                self._zf.close()
            except Exception:
                pass
            try:
                os.replace(self._tmp, self.path)
            except Exception:
                pass


def filter_mbox(paths, addresses, out_dir, formats=("eml", "mbox", "xlsx", "html"), dedupe=True,
                progress=None, cancel=None) -> Stats:
    """
    paths      : mbox dosya yolu veya yolları
    addresses  : kullanıcının e-posta adresleri (ham veya normalize)
    out_dir    : çıktı klasörü
    formats    : ('eml', 'mbox', 'xlsx', 'html') alt kümesi
                 (index.csv ve rapor.txt her zaman yazılır)
    dedupe     : Message-ID'ye göre yinelenenleri atla
    progress   : 0.25 sn'de bir çağrılan callback(dict)
    cancel     : threading.Event benzeri (.is_set()) — iptal için
    """
    if isinstance(paths, str):
        paths = [paths]
    users: list[str] = []
    for raw_addr in addresses:
        for a in (parse_address_list(str(raw_addr)) or [str(raw_addr)]):
            ca = canonical_addr(a)
            if ca and ca not in users:
                users.append(ca)
    if not users:
        raise ValueError("En az bir geçerli e-posta adresi gerekli.")
    user_set = set(users)

    formats = tuple(f.strip().lower() for f in formats if f and f.strip())
    want_eml = "eml" in formats
    want_mbox = "mbox" in formats
    want_xlsx = "xlsx" in formats
    want_html = "html" in formats
    if not (want_eml or want_mbox or want_xlsx or want_html):
        raise ValueError("En az bir çıktı biçimi seçilmeli (eml, mbox, xlsx, html).")

    os.makedirs(out_dir, exist_ok=True)
    eml_dir = os.path.join(out_dir, "eml")
    if want_eml:
        os.makedirs(eml_dir, exist_ok=True)

    stats = Stats()
    seen: set[str] = set()
    rows: list[tuple] = []
    html_truncated = False
    # Arşivde en sık görülen adresler (rapor için — doğru adresi doğrulamaya yarar)
    top_from: Counter = Counter()
    top_to: Counter = Counter()
    top_limit_info = {}       # hiç eşleşme yoksa rapor için üst adaylar

    t0 = time.time()
    total_size = 0
    for p in paths:
        try:
            total_size += os.path.getsize(p)
        except OSError:
            pass
    last_report = 0.0

    def report(force=False):
        nonlocal last_report
        now = time.time()
        stats.elapsed = now - t0
        if not force and now - last_report < 0.25:
            return
        last_report = now
        speed = (stats.bytes_in / 1048576.0 / stats.elapsed) if stats.elapsed > 0.01 else 0.0
        if progress is not None:
            progress({
                "bytes_done": stats.bytes_in,
                "bytes_total": total_size,
                "messages": stats.total_messages,
                "matched": stats.matched,
                "duplicates": stats.duplicates,
                "elapsed": stats.elapsed,
                "speed_mb_s": speed,
            })
        else:
            pct = (stats.bytes_in * 100.0 / total_size) if total_size else 0.0
            sys.stderr.write(
                "\r%6.2f%% | %6.2f/%6.2f GB | mesaj: %d | eşleşen: %d | yinelenen: %d | %5.1f MB/s   "
                % (pct, stats.bytes_in / 1073741824.0, total_size / 1073741824.0,
                   stats.total_messages, stats.matched, stats.duplicates, speed)
            )
            sys.stderr.flush()

    csv_path = os.path.join(out_dir, "index.csv")
    csv_f = open(csv_path, "w", newline="", encoding="utf-8-sig")
    csv_w = csv.writer(csv_f, delimiter=";")
    csv_w.writerow(["dosya", "yon", "tarih", "kimden", "kime", "cc", "konu", "etiketler",
                    "message_id", "boyut_bayt", "kaynak_dosya", "kaynak_offset"])

    xlsx_w = XlsxListWriter(os.path.join(out_dir, "liste.xlsx")) if want_xlsx else None

    mbox_f = None
    if want_mbox:
        mbox_f = open(os.path.join(out_dir, "filtrelenmis.mbox"), "wb")

    try:
        done_prior = 0
        for path in paths:
            try:
                fsize = os.path.getsize(path)
            except OSError:
                fsize = 0
            src_name = os.path.basename(path)

            def on_chunk(processed, _base=done_prior):
                stats.bytes_in = _base + processed
                if cancel is not None and cancel.is_set():
                    raise Cancelled()
                report()

            for env, raw, offset in iter_messages(path, on_chunk):
                if cancel is not None and cancel.is_set():
                    raise Cancelled()
                stats.total_messages += 1

                msg = parse_message_headers(raw)
                if msg is None:
                    stats.unparsed += 1
                    report()
                    continue

                senders, recipients = collect_addresses(msg)
                top_from.update(senders)
                top_to.update(recipients)
                is_sent = bool(senders & user_set)
                is_recv = bool(recipients & user_set)
                if not (is_sent or is_recv):
                    report()
                    continue

                stats.matched += 1

                mid = _header_text(msg, "message-id").strip().strip("<>").strip()
                if dedupe:
                    key = ("m:" + mid.lower()) if mid else ("s:" + hashlib.sha1(raw).hexdigest())
                    if key in seen:
                        stats.duplicates += 1
                        report()
                        continue
                    seen.add(key)

                # Gönderen sizseniz mail her zaman "giden" sayılır (Gmail Takeout kendi
                # gönderdiğiniz maillere de Delivered-To: siz eklediği için aksi hâlde
                # yanlışlıkla "gelen" de sayılırdı). Aksi hâlde "gelen"dir.
                if is_sent:
                    stats.sent += 1
                else:
                    stats.received += 1

                short = hashlib.sha1(
                    mid.lower().encode("utf-8", "replace") if mid else raw
                ).hexdigest()[:10]

                dt = parse_date(msg, env)
                from_txt = _header_text(msg, "from")
                to_txt = _header_text(msg, "to")
                cc_txt = _header_text(msg, "cc")
                subj = _header_text(msg, "subject")
                labels = _header_text(msg, "x-gmail-labels")

                if is_sent:
                    yon = "giden"
                else:
                    yon = "gelen"

                rel = ""
                if want_eml:
                    if dt is not None:
                        sub = os.path.join(eml_dir, "%04d" % dt.year, "%04d-%02d" % (dt.year, dt.month))
                        base = "%s_%s" % (dt.strftime("%Y%m%d-%H%M%S"), short)
                    else:
                        sub = os.path.join(eml_dir, "bilinmeyen-tarih")
                        base = "00000000-000000_%s" % short
                    os.makedirs(sub, exist_ok=True)
                    fpath = os.path.join(sub, base + ".eml")
                    n = 1
                    while os.path.exists(fpath):
                        fpath = os.path.join(sub, "%s_%d.eml" % (base, n))
                        n += 1
                    data = raw if raw.endswith(b"\n") else raw + b"\n"
                    with open(fpath, "wb") as ef:
                        ef.write(data)
                    stats.eml_written += 1
                    rel = os.path.relpath(fpath, out_dir).replace("\\", "/")

                if mbox_f is not None:
                    env_line = env.strip()
                    if not env_line:
                        env_line = ("MAILER-DAEMON " + time.strftime("%a %b %d %H:%M:%S %Y")).encode(
                            "ascii", "replace")
                    out = b"From " + env_line.rstrip(b"\r\n") + b"\n" + raw
                    if not out.endswith(b"\n"):
                        out += b"\n"
                    if not out.endswith(b"\n\n"):
                        out += b"\n"
                    mbox_f.write(out)
                    stats.mbox_written += 1
                    stats.mbox_bytes += len(out)

                date_str = dt.strftime("%Y-%m-%d %H:%M:%S") if dt is not None else ""
                csv_w.writerow([rel, yon, date_str, from_txt, to_txt, cc_txt, subj, labels, mid,
                                len(raw), src_name, offset])

                if xlsx_w is not None:
                    xlsx_w.add_row([date_str, yon, from_txt, to_txt, cc_txt, subj, labels,
                                    round(len(raw) / 1024.0, 1), rel, mid])

                if want_html:
                    if len(rows) < HTML_ROW_LIMIT:
                        rows.append((rel, yon, date_str, from_txt, to_txt, subj, len(raw)))
                    else:
                        html_truncated = True

                report()

            done_prior += fsize
            stats.bytes_in = done_prior
    except Cancelled:
        stats.cancelled = True
    finally:
        csv_f.close()
        if mbox_f is not None:
            mbox_f.close()
        if xlsx_w is not None:
            xlsx_w.close()

    if stats.bytes_in < total_size and not stats.cancelled:
        stats.bytes_in = total_size
    report(force=True)
    if progress is None:
        sys.stderr.write("\n")
        sys.stderr.flush()

    if want_html:
        write_html_index(out_dir, rows, users, stats, html_truncated)
    write_report(out_dir, stats, users, formats, dedupe, paths, top_from=top_from, top_to=top_to)
    return stats


# ---------------------------------------------------------------------------
# HTML özet ve rapor
# ---------------------------------------------------------------------------

def write_html_index(out_dir, rows, addresses, stats, truncated=False):
    e = html_mod.escape
    parts = []
    ap = parts.append
    ap("<!doctype html>\n<html lang='tr'><head><meta charset='utf-8'>")
    ap("<meta name='viewport' content='width=device-width, initial-scale=1'>")
    ap("<title>Mail Export Özeti</title><style>")
    ap("body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1f2328;background:#fafbfc}")
    ap("h1{font-size:20px;margin:0 0 6px}.meta{color:#57606a;font-size:13px;margin:0 0 14px}")
    ap(".bar{display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap}")
    ap("input,select{padding:7px 10px;border:1px solid #d0d7de;border-radius:6px;font-size:14px;background:#fff}")
    ap("input{flex:1;min-width:220px}table{border-collapse:collapse;width:100%;font-size:13px;background:#fff}")
    ap("th,td{border-bottom:1px solid #eaeef2;padding:6px 8px;text-align:left;vertical-align:top}")
    ap("th{position:sticky;top:0;background:#f6f8fa;font-weight:600;z-index:1}")
    ap("td.sub{max-width:420px}td.addr{max-width:260px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}")
    ap("tr:hover td{background:#f6f8fa}a{color:#0969da;text-decoration:none}a:hover{text-decoration:underline}")
    ap(".yon{white-space:nowrap;font-size:12px;padding:1px 6px;border-radius:10px;background:#eaeef2}")
    ap(".y-gelen{background:#ddf4ff}.y-giden{background:#dafbe1}.y-both{background:#fff8c5}")
    ap("</style></head><body>")
    ap("<h1>Mail Export Özeti</h1>")
    ap("<p class='meta'>Aranan adresler: <b>%s</b> &middot; Listelenen kayıt: <b>%s</b> &middot; Taranan mesaj: %s &middot; Eşleşen (tekil): %s &middot; Giden: %s &middot; Gelen: %s%s</p>"
       % (e(", ".join(addresses)), format(len(rows), ","), format(stats.total_messages, ","),
          format(stats.unique, ","), format(stats.sent, ","), format(stats.received, ","),
          " &middot; <b>Liste kısaltıldı (tümü index.csv içinde)</b>" if truncated else ""))
    ap("<div class='bar'><input id='q' placeholder='Konu, adres, tarih ara...'>")
    ap("<select id='dir'><option value=''>Tümü (gelen + giden)</option>"
       "<option value='gelen'>Sadece gelen</option><option value='giden'>Sadece giden</option></select></div>")
    ap("<table id='t'><thead><tr><th>Tarih</th><th>Yön</th><th>Kimden</th><th>Kime</th>"
       "<th>Konu</th><th>Boyut</th></tr></thead><tbody>")
    for rel, yon, date_str, from_txt, to_txt, subj, size in rows:
        dirs = "gelen giden" if yon == "gelen+giden" else yon
        cls = "y-gelen" if yon == "gelen" else ("y-giden" if yon == "giden" else "y-both")
        subj_html = e(subj) if subj else "<i>(konu yok)</i>"
        if rel:
            subj_html = "<a href='%s'>%s</a>" % (e(rel, quote=True), subj_html)
        ap("<tr data-dir='%s'><td style='white-space:nowrap'>%s</td>"
           "<td><span class='yon %s'>%s</span></td>"
           "<td class='addr' title='%s'>%s</td><td class='addr' title='%s'>%s</td>"
           "<td class='sub'>%s</td><td style='white-space:nowrap'>%s</td></tr>"
           % (dirs, e(date_str), cls, e(yon), e(from_txt), e(from_txt) or "-",
              e(to_txt), e(to_txt) or "-", subj_html, _human_size(size)))
    ap("</tbody></table><script>")
    ap("var q=document.getElementById('q'),d=document.getElementById('dir');")
    ap("function upd(){var t=q.value.toLowerCase(),dv=d.value;"
       "document.querySelectorAll('#t tbody tr').forEach(function(tr){"
       "var ds=tr.dataset.dir.split(' '),ok=(!dv||ds.indexOf(dv)>=0)&&"
       "(!t||tr.textContent.toLowerCase().indexOf(t)>=0);tr.style.display=ok?'':'none';});}")
    ap("q.addEventListener('input',upd);d.addEventListener('change',upd);")
    ap("</script></body></html>")
    with open(os.path.join(out_dir, "index.html"), "w", encoding="utf-8") as f:
        f.write("".join(parts))


def write_report(out_dir, stats, addresses, formats, dedupe, paths, top_from=None, top_to=None):
    lines = []
    a = lines.append
    a("MBOX FİLTRELEME RAPORU")
    a("=" * 60)
    a("Tarih          : %s" % time.strftime("%Y-%m-%d %H:%M:%S"))
    a("Durum          : %s" % ("İPTAL EDİLDİ" if stats.cancelled else "TAMAMLANDI"))
    a("Süre           : %.1f sn" % stats.elapsed)
    if stats.elapsed > 0.01:
        a("Ortalama hız   : %.1f MB/sn" % (stats.bytes_in / 1048576.0 / stats.elapsed))
    a("")
    a("Girdi dosyaları:")
    for p in paths:
        try:
            sz = _human_size(os.path.getsize(p))
        except OSError:
            sz = "?"
        a("  - %s (%s)" % (p, sz))
    a("")
    a("Aranan adresler: %s" % ", ".join(addresses))
    a("Çıktı biçimleri: %s%s" % (", ".join(formats) + ", csv, rapor", "" if dedupe else " (yinelenen atma KAPALI)"))
    a("")
    a("Taranan mesaj              : %s" % format(stats.total_messages, ","))
    a("Eşleşen (gelen+giden)      : %s" % format(stats.matched, ","))
    a("  - Giden (benim gönderdiğim): %s" % format(stats.sent, ","))
    a("  - Gelen (bana gelen)       : %s" % format(stats.received, ","))
    a("Yinelenen (atlanan)        : %s" % format(stats.duplicates, ","))
    a("Yazılan tekil mesaj        : %s" % format(stats.unique, ","))
    if stats.eml_written or stats.mbox_written:
        a("Yazılan .eml dosyası       : %s" % format(stats.eml_written, ","))
        a("Yazılan mbox mesajı        : %s (%s)" % (format(stats.mbox_written, ","),
                                                   _human_size(stats.mbox_bytes)))
    if stats.unparsed:
        a("Başlığı ayrıştırılamayan   : %s" % format(stats.unparsed, ","))
    a("")
    if top_to:
        a("Arşivde en sık görülen ALICI adresleri (ilk 12):")
        for addr, n in top_to.most_common(12):
            a("  %7d  %s" % (n, addr))
        a("")
    if top_from:
        a("Arşivde en sık görülen GÖNDEREN adresleri (ilk 12):")
        for addr, n in top_from.most_common(12):
            a("  %7d  %s" % (n, addr))
        a("")
    a("Çıktı klasörü: %s" % out_dir)
    a("  - liste.xlsx         : Excel listesi (Tarih, Yön, Kimden, Kime, Cc, Konu, Etiketler, Boyut, Dosya, Message-ID)")
    a("  - index.csv          : aynı liste CSV olarak (noktalı virgül ayraçlı, Excel uyumlu)")
    a("  - index.html         : tarayıcıda aranabilir özet sayfası")
    a("  - eml/               : her mesaj ayrı .eml dosyası (yıl/ay klasörlerinde)")
    a("  - filtrelenmis.mbox : tek dosyada filtrelenmiş arşiv")
    with open(os.path.join(out_dir, "rapor.txt"), "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


# ---------------------------------------------------------------------------
# Yardımcı taramalar: adres önerisi ve arşiv arama
# ---------------------------------------------------------------------------

def scan_top_addresses(paths, top=20, progress=None, cancel=None):
    """
    Arşivdeki tüm mesajların başlıklarını hızlıca tarar ve en sık görülen
    adresleri döndürür: [{'address','from','to','total'}, ...] (çoktan aza).
    Kullanıcının kendi adresini hatırlamadığı/yanlış yazdığı durumlar için.
    """
    if isinstance(paths, str):
        paths = [paths]
    from_c: Counter = Counter()
    to_c: Counter = Counter()
    total_size = sum(os.path.getsize(p) for p in paths if os.path.isfile(p))
    done = 0
    t0 = time.time()
    last = 0.0

    for path in paths:
        fsize = os.path.getsize(path) if os.path.isfile(path) else 0

        def on_chunk(processed, _base=done):
            nonlocal last
            if cancel is not None and cancel.is_set():
                raise Cancelled()
            now = time.time()
            if progress is not None and now - last >= 0.25:
                last = now
                progress({
                    "bytes_done": _base + processed, "bytes_total": total_size,
                    "messages": 0, "matched": 0, "duplicates": 0,
                    "elapsed": now - t0,
                    "speed_mb_s": (_base + processed) / 1048576.0 / max(now - t0, 0.01),
                })

        for env, raw, offset in iter_messages(path, on_chunk):
            if cancel is not None and cancel.is_set():
                raise Cancelled()
            msg = parse_message_headers(raw)
            if msg is None:
                continue
            senders, recipients = collect_addresses(msg)
            from_c.update(senders)
            to_c.update(recipients)
        done += fsize

    all_addrs = set(from_c) | set(to_c)
    out = []
    for a in all_addrs:
        f, t = from_c.get(a, 0), to_c.get(a, 0)
        out.append({"address": a, "from": f, "to": t, "total": f + t})
    out.sort(key=lambda d: (-d["to"], -d["total"], d["address"]))
    return out[:top]


def find_mbox_files(max_depth=4, extra_roots=None):
    """Sık kullanılan klasörlerde .mbox dosyalarını arar (GUI 'Arşivi bul' için)."""
    home = os.path.expanduser("~")
    roots = [home, os.path.join(home, "Desktop"), os.path.join(home, "Downloads"),
             os.path.join(home, "Documents"), os.path.join(home, "OneDrive")]
    if os.name == "nt":
        for letter in "DEFGH":
            roots.append(letter + ":\\")
    if extra_roots:
        roots.extend(extra_roots)
    skip = {"windows", "program files", "program files (x86)", "programdata", "appdata",
            "$recycle.bin", "system volume information", "perflogs", "recovery",
            "msocache", "node_modules", ".git", "__pycache__"}
    found = []
    seen_dirs = set()
    for root in roots:
        if not root or not os.path.isdir(root):
            continue
        rp = os.path.abspath(root)
        if rp.lower() in seen_dirs:
            continue
        seen_dirs.add(rp)
        base_depth = rp.rstrip("\\/").count(os.sep)
        for dirpath, dirnames, filenames in os.walk(rp, topdown=True, onerror=lambda e: None):
            depth = dirpath.rstrip("\\/").count(os.sep) - base_depth
            dirnames[:] = [d for d in dirnames
                           if d.lower() not in skip and not d.startswith("$")
                           and depth < max_depth]
            for fn in filenames:
                if fn.lower().endswith(".mbox"):
                    found.append(os.path.join(dirpath, fn))
    found.sort(key=lambda p: -os.path.getsize(p) if os.path.isfile(p) else 0)
    return found


# ---------------------------------------------------------------------------
# Komut satırı arayüzü
# ---------------------------------------------------------------------------

def main(argv=None) -> int:
    default_out = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cikti")
    ap = argparse.ArgumentParser(
        description="Büyük .mbox arşivinden yalnızca size ait (gelen + giden) mesajları ayıklar.")
    ap.add_argument("mbox", nargs="+", help="Taranacak .mbox dosyası/dosyaları")
    ap.add_argument("-a", "--address", action="append", default=[],
                    help="Kendi e-posta adresiniz. Birden fazla adres için tekrarlayın veya virgülle yazın.")
    ap.add_argument("-f", "--addresses-file", help="Her satırda bir adres bulunan metin dosyası")
    ap.add_argument("-o", "--output", default=default_out, help="Çıktı klasörü (varsayılan: ./cikti)")
    ap.add_argument("--format", default="eml,mbox,xlsx,html",
                    help="Çıktı biçimleri, virgülle: eml,mbox,xlsx,html (varsayılan hepsi; "
                         "csv ve rapor.txt her zaman yazılır)")
    ap.add_argument("--suggest", action="store_true",
                    help="Filtreleme yapmadan arşivde en sık görülen adresleri listele (kendi adresinizi bulmak için)")
    ap.add_argument("--no-dedupe", action="store_true",
                    help="Message-ID'ye göre yinelenen mesajları atma (varsayılan: atar)")
    ap.add_argument("--quiet", action="store_true", help="İlerleme satırını yazma")
    ap.add_argument("--version", action="version", version="mbox_filter " + __version__)
    args = ap.parse_args(argv)

    for p in args.mbox:
        if not os.path.isfile(p):
            ap.error("Dosya bulunamadı: %s" % p)

    if args.suggest:
        prog = (lambda info: None) if args.quiet else None
        try:
            cands = scan_top_addresses(args.mbox, top=30, progress=prog)
        except KeyboardInterrupt:
            return 130
        print("\nArşivde en sık görülen adresler (gönderen / alıcı / toplam):")
        for c in cands:
            print("  %-48s  %7d / %7d / %7d" % (c["address"], c["from"], c["to"], c["total"]))
        return 0

    addresses: list[str] = []
    for a in args.address:
        for x in parse_address_list(a):
            if x not in addresses:
                addresses.append(x)
    if args.addresses_file:
        with open(args.addresses_file, "r", encoding="utf-8-sig", errors="replace") as f:
            for x in parse_address_list(f.read()):
                if x not in addresses:
                    addresses.append(x)
    if not addresses:
        ap.error("En az bir e-posta adresi gerekli: -a adres@ornek.com veya --addresses-file dosya.txt")

    formats = tuple(x.strip() for x in args.format.split(",") if x.strip())
    prog_cb = (lambda info: None) if args.quiet else None

    try:
        stats = filter_mbox(args.mbox, addresses, args.output, formats=formats,
                            dedupe=not args.no_dedupe, progress=prog_cb)
    except KeyboardInterrupt:
        print("\nİptal edildi.", file=sys.stderr)
        return 130
    except Exception as exc:
        print("\nHata: %s" % exc, file=sys.stderr)
        return 1

    print("\nTamamlandı." if not stats.cancelled else "\nİptal edildi.")
    print("  Taranan mesaj        : %s" % format(stats.total_messages, ","))
    print("  Eşleşen (tekil)      : %s  (giden: %s, gelen: %s, yinelenen atlanan: %s)"
          % (format(stats.unique, ","), format(stats.sent, ","),
             format(stats.received, ","), format(stats.duplicates, ",")))
    print("  Yazılan .eml         : %s" % format(stats.eml_written, ","))
    print("  Yazılan mbox mesajı  : %s (%s)" % (format(stats.mbox_written, ","),
                                               _human_size(stats.mbox_bytes)))
    print("  Süre                 : %.1f sn" % stats.elapsed)
    print("  Çıktı klasörü        : %s" % os.path.abspath(args.output))
    print("  Liste dosyaları      : liste.xlsx, index.csv, index.html, rapor.txt")
    return 0 if not stats.cancelled else 130


if __name__ == "__main__":
    sys.exit(main())
