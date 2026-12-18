#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""mbox_filter.py için birim testleri — yalnızca standart kütüphane.

Çalıştırma:
    python -m unittest discover -s tests -v
    veya:  python tests/test_mbox_filter.py
"""

import os
import shutil
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import mbox_filter  # noqa: E402

ME = "cengiz@example.com"
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _entry(env: bytes, raw: bytes) -> bytes:
    return b"From " + env + b"\n" + raw + b"\n"


def _raw(headers, body=b"Govde.\n"):
    return b"\n".join(headers) + b"\n\n" + body


def build_sample_mbox() -> bytes:
    msgs = []
    # 0: giden (From = ben), kodlanmış konu, kaçırılmış >From satırı
    msgs.append((b"cengiz@example.com Sat Jan  1 10:00:00 2022", _raw([
        b"From: Cengiz <cengiz@example.com>",
        b"To: Ali <ali@foo.com>",
        b"Subject: =?UTF-8?Q?Merhaba_d=C3=BCnya?=",
        b"Date: Sat, 1 Jan 2022 10:00:00 +0300",
        b"Message-ID: <sent-1@example.com>",
    ], b"Merhaba Ali,\n>From escaped line\nIkinci satir.\n")))
    # 1: gelen (To = ben)
    msgs.append((b"ali@foo.com Sat Jan  2 11:00:00 2022", _raw([
        b"From: Ali <ali@foo.com>",
        b"To: cengiz@example.com, Veli <veli@foo.com>",
        b"Cc: ayse@foo.com",
        b"Subject: Re: Merhaba",
        b"Date: Sun, 2 Jan 2022 11:00:00 +0300",
        b"Message-ID: <recv-1@foo.com>",
    ], b"Cevap metni.\n")))
    # 2: alakasız
    msgs.append((b"ali@foo.com Sat Jan  2 12:00:00 2022", _raw([
        b"From: Ali <ali@foo.com>",
        b"To: Veli <veli@foo.com>",
        b"Subject: Sana degil",
        b"Date: Sun, 2 Jan 2022 12:00:00 +0300",
        b"Message-ID: <other-1@foo.com>",
    ], b"x\n")))
    # 3: gelen, e-posta listesinden; Delivered-To = ben; CRLF satır sonları
    msgs.append((b"liste@lists.example.org Mon Jan  3 09:30:00 2022",
        b"From: Liste <liste@lists.example.org>\r\n"
        b"To: liste@lists.example.org\r\n"
        b"Delivered-To: cengiz@example.com\r\n"
        b"Subject: =?ISO-8859-9?Q?T=FDkl=FDm?= duyuru\r\n"
        b"Date: Mon, 3 Jan 2022 09:30:00 +0000\r\n"
        b"Message-ID: <list-1@lists.example.org>\r\n\r\n"
        b"Duyuru icerigi.\r\n"))
    # 4: gelen (Bcc = ben)
    msgs.append((b"veli@foo.com Tue Jan  4 10:00:00 2022", _raw([
        b"From: Veli <veli@foo.com>",
        b"To: baskasi@foo.com",
        b"Bcc: Cengiz <cengiz@example.com>",
        b"Subject: Gizli kopya",
        b"Date: Tue, 4 Jan 2022 10:00:00 +0300",
        b"Message-ID: <bcc-1@foo.com>",
    ], b"gizli\n")))
    # 5: yinelenen (1 ile aynı Message-ID)
    msgs.append((b"ali@foo.com Wed Jan  5 11:00:00 2022", _raw([
        b"From: Ali <ali@foo.com>",
        b"To: cengiz@example.com",
        b"Subject: Re: Merhaba",
        b"Date: Wed, 5 Jan 2022 11:00:00 +0300",
        b"Message-ID: <recv-1@foo.com>",
    ], b"Cevap metni.\n")))
    # 6: Message-ID ve Date yok -> envelope tarihi kullanılmalı (giden)
    msgs.append((b"cengiz@example.com Thu Feb 10 08:15:00 2022", _raw([
        b"From: cengiz@example.com",
        b"To: ali@foo.com",
        b"Subject: Tarihsiz giden",
    ], b"govde\n")))
    body = b"".join(_entry(e, r) for e, r in msgs)
    return b"Bu bir preamble satiri\nsadece metin\n" + body


class MboxFilterTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="mbox_filter_test_")
        self.mbox = os.path.join(self.tmp, "arsiv.mbox")
        with open(self.mbox, "wb") as f:
            f.write(build_sample_mbox())
        self._orig_chunk = mbox_filter.CHUNK_SIZE

    def tearDown(self):
        mbox_filter.CHUNK_SIZE = self._orig_chunk
        shutil.rmtree(self.tmp, ignore_errors=True)

    # ------------------------------------------------------------ temel akış
    def test_all_formats_and_chunk_boundaries(self):
        size = os.path.getsize(self.mbox)
        for chunk in (size, 64, 37, 8):
            mbox_filter.CHUNK_SIZE = chunk
            out = os.path.join(self.tmp, "cikti_%d" % chunk)
            st = mbox_filter.filter_mbox(self.mbox, [ME], out,
                                         formats=("eml", "mbox", "xlsx", "html"),
                                         dedupe=True, progress=lambda i: None)
            self.assertEqual(st.total_messages, 7)
            self.assertEqual(st.matched, 6)          # 5 tekil + 1 yinelenen
            self.assertEqual(st.duplicates, 1)
            self.assertEqual(st.unique, 5)
            self.assertEqual(st.sent, 2)
            self.assertEqual(st.received, 3)
            self.assertEqual(st.unparsed, 0)
            self.assertEqual(st.eml_written, 5)
            self.assertEqual(st.mbox_written, 5)

            emls = []
            for root, _dirs, files in os.walk(os.path.join(out, "eml")):
                emls.extend(os.path.join(root, f) for f in files)
            self.assertEqual(len(emls), 5)
            allraw = b"".join(open(p, "rb").read() for p in emls)
            self.assertIn(b"Merhaba Ali,\n>From escaped line", allraw)
            self.assertIn(b"Tarihsiz giden", allraw)
            self.assertIn(b"Duyuru icerigi.", allraw)
            self.assertIn(b"Gizli kopya", allraw)
            self.assertNotIn(b"Sana degil", allraw)

            rels = [os.path.relpath(p, out).replace("\\", "/") for p in emls]
            self.assertTrue(any(r.startswith("eml/2022/2022-01/") for r in rels))
            self.assertTrue(any(r.startswith("eml/2022/2022-02/") for r in rels))

            mbox_out = os.path.join(out, "filtrelenmis.mbox")
            self.assertEqual(len(list(mbox_filter.iter_messages(mbox_out))), 5)

            with open(os.path.join(out, "index.csv"), encoding="utf-8-sig") as f:
                csv_txt = f.read()
            self.assertIn("giden", csv_txt)
            self.assertIn("gelen", csv_txt)
            self.assertEqual(len(csv_txt.strip().splitlines()), 6)  # başlık + 5

            with open(os.path.join(out, "index.html"), encoding="utf-8") as f:
                self.assertIn("Mail Export", f.read())
            with open(os.path.join(out, "rapor.txt"), encoding="utf-8") as f:
                rep = f.read()
            self.assertIn("TAMAMLANDI", rep)
            self.assertIn("en sık görülen ALICI", rep)

    # ------------------------------------------------------------------ xlsx
    def test_xlsx_is_valid_and_decodes_headers(self):
        out = os.path.join(self.tmp, "xlsx")
        mpath = os.path.join(self.tmp, "gmail.mbox")
        with open(mpath, "wb") as f:
            f.write(_entry(b"a@b.com Mon Jan  3 09:30:00 2022",
                b"From: Ali <ali@foo.com>\r\n"
                b"To: Cengiz <cengiz@example.com>\r\n"
                b"Subject: =?UTF-8?Q?Test_=C3=A7=C4=9F?=\r\n"
                b"X-Gmail-Labels: =?UTF-8?Q?Gelen_Kutusu,=C3=96nemli?=\r\n"
                b"Date: Mon, 3 Jan 2022 09:30:00 +0000\r\n"
                b"Message-ID: <m1@x>\r\n\r\nBody & <test> \x01 char\r\n"))
        st = mbox_filter.filter_mbox(mpath, [ME], out, formats=("xlsx",), dedupe=True,
                                     progress=lambda i: None)
        self.assertEqual(st.unique, 1)
        xp = os.path.join(out, "liste.xlsx")
        z = zipfile.ZipFile(xp)
        self.assertIsNone(z.testzip())
        root = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
        rows = root.findall(".//m:sheetData/m:row", NS)
        self.assertEqual(len(rows), 2)               # başlık + 1 veri
        texts = ["".join(t.text or "" for t in r.findall(".//m:t", NS)) for r in rows]
        self.assertIn("Tarih", texts[0])
        joined = "|".join(texts)
        self.assertIn("Test çğ", joined)             # RFC 2047 çözümü
        self.assertIn("Gelen Kutusu,Önemli", joined)
        self.assertNotIn("\x01", joined)             # geçersiz XML karakteri temizlendi

    # ------------------------------------------------- adres normalizasyonu
    def test_address_normalization(self):
        self.assertEqual(mbox_filter.canonical_addr("CENGİZ@Example.COM"), ME)
        self.assertEqual(mbox_filter.canonical_addr("a.b+tag@gmail.com"), "ab@gmail.com")
        self.assertEqual(mbox_filter.canonical_addr("user+news@site.com"), "user@site.com")
        self.assertEqual(mbox_filter.canonical_addr("gecersiz"), "")
        self.assertEqual(mbox_filter.parse_address_list("Cengiz <cengiz@example.com>, x@y.com"),
                         ["cengiz@example.com", "x@y.com"])

    def test_gmail_plus_and_dots_match(self):
        out = os.path.join(self.tmp, "gmail_out")
        mpath = os.path.join(self.tmp, "g.mbox")
        with open(mpath, "wb") as f:
            f.write(_entry(b"x@y.com Mon Jan  3 09:30:00 2022", _raw([
                b"From: Biri <biri@x.com>",
                b"To: C.E.N.G.I.Z+is@gmail.com",
                b"Subject: gmail test",
                b"Date: Mon, 3 Jan 2022 09:30:00 +0000",
                b"Message-ID: <g1@x.com>",
            ], b"a\n")))
        st = mbox_filter.filter_mbox(mpath, ["Cengiz <cengiz@gmail.com>"], out,
                                     formats=("eml",), dedupe=True, progress=lambda i: None)
        self.assertEqual(st.matched, 1)

    # ------------------------------------------------------ iptal / öneri
    def test_cancel(self):
        class Cancelled:
            def is_set(self):
                return True

        out = os.path.join(self.tmp, "iptal")
        st = mbox_filter.filter_mbox(self.mbox, [ME], out, formats=("eml",),
                                     cancel=Cancelled(), progress=lambda i: None)
        self.assertTrue(st.cancelled)
        self.assertEqual(st.total_messages, 0)

    def test_scan_top_addresses(self):
        cands = mbox_filter.scan_top_addresses([self.mbox], top=5)
        self.assertEqual(cands[0]["address"], ME)
        self.assertEqual(cands[0]["to"], 4)          # 3 tekil + 1 yinelenen

    def test_parse_address_list_multiline(self):
        self.assertEqual(mbox_filter.parse_address_list("a@b.com\nc@d.com; a@b.com"),
                         ["a@b.com", "c@d.com"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
