# Sürüm Notları

## 1.0.0 — 2026-12-17

İlk sürüm.

### Özellikler
- **Windows için tek dosya `MailExport.exe`** (PyInstaller ile derlendi, Python kurulumu gerektirmez;
  ikon ve sürüm bilgisi gömülü, taşınabilir, `--selftest` destekli).
- 16 GB+ `.mbox` arşivlerini belleğe yüklemeden, 8 MB'lık parçalar hâlinde akış (streaming) tarama.
- Yalnızca başlık ayrıştırma (gövdeye dokunmaz) — gerçek ölçüm: 15,3 GB arşiv, 14.048 mesaj, **39 sn (~320 MB/sn)**.
- Gelen/giden sınıflandırması:
  - **Giden**: `From`/`Sender` adresi sizinkiyle eşleşen mesajlar (gönderen sizseniz her zaman giden).
  - **Gelen**: `To`, `Cc`, `Bcc`, `Delivered-To`, `X-Original-To`, `X-Envelope-To`, `Envelope-To`, `X-Delivered-To`, `Apparently-To` başlıklarından birinde adresiniz geçen mesajlar.
- Adres normalizasyonu: büyük/küçük harf (Türkçe `İ/ı` dahil), `+etiket` yok sayma, Gmail nokta yok sayma, `Ad <adres>` biçimi desteği.
- Message-ID'ye göre yinelenen mesaj atma (kapatılabilir).
- Çıktılar:
  - `liste.xlsx` — Excel listesi (harici kütüphane olmadan akış halinde yazılır; başlık sabit + otomatik filtre)
  - `index.csv` — aynı liste CSV (UTF-8 BOM, `;` ayraçlı)
  - `index.html` — tarayıcıda aranabilir/filtrelenebilir web listesi
  - `eml/YYYY/YYYY-MM/*.eml` — her mesaj ayrı dosya (isteğe bağlı)
  - `filtrelenmis.mbox` — filtrelenmiş tek arşiv (isteğe bağlı)
  - `rapor.txt` — sayısal özet + arşivde en sık görülen gönderen/alıcı adresleri
- Türkçe Tkinter arayüzü (`MailExport.bat` ile çift tıkla):
  - **Adreslerimi bul (arşivden)** — en sık geçen adresleri sayılarıyla listeler, seçilenleri ekler
  - **Arşivi bul** — bilgisayardaki `.mbox` dosyalarını arar
  - `.mbox` dosyasını `.bat` üzerine sürükleyip bırakınca dosya önceden seçili açılır
  - İlerleme çubuğu, hız, kalan süre, iptal, kısmi çıktıların korunması, ayarların hatırlanması
- Komut satırı: `-a`, `-f`, `-o`, `--format`, `--suggest`, `--no-dedupe`, `--quiet`.
- Birim testleri: `python -m unittest discover -s tests -v`.

### Bilinen sınırlar
- Eski tip `mboxo` arşivlerinde kaçırılmamış `From ` gövde satırı mbox formatı gereği sınır sayılır.
- `index.html` en fazla 400.000 kayıt gösterir; tamamı `index.csv`/`liste.xlsx` içindedir.
- Yalnızca adres başlıklarında gözükmeyen grup/liste iletileri (ör. Gmail grubu, `Delivered-To` yoksa) eşleşmeyebilir.
