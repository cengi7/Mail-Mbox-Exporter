# Mail Export — MBOX Filtreleyici

16 GB gibi çok büyük `.mbox` arşivlerini belleğe yüklemeden tarar ve **içinde kendi
e-posta adreslerinizin geçtiği mesajları** (gönderdiğiniz + size gelen) ayıklar.

## İndir ve çalıştır (Python gerekmez)

👉 **[Son sürümü indir](https://github.com/cengi7/Mail-Mbox-Exporter/releases/latest)** → `MailExport-v1.0.0-win64.zip` içindeki
**`MailExport.exe`** dosyasına çift tıklayın. Kurulum yoktur; taşınabilir tek dosyadır.
`.mbox` dosyanızı doğrudan `MailExport.exe` üzerine sürükleyip bırakabilirsiniz.
Ayrıntılı adımlar `OKUBENI.txt` içinde.

> **Windows SmartScreen uyarısı ("Windows korumalı bilgisayarınızı korudu") çıkarsa:**
> `.exe` kod imzalı olmadığı için Windows bunu gösterebilir. Uyarıyı hiç görmemek için:
> **(1)** `MailExport.exe` yerine zip içindeki **`Baslat.bat`** dosyasına çift tıklayın —
> dosyanın "internetten geldi" işaretini kendisi kaldırıp programı uyarısız açar; veya
> **(2)** zip'i çıkarmadan önce zip'e sağ tık → **Özellikler → Engellemeyi kaldır → Tamam**.
> Yine çıkarsa: **Daha fazla bilgi → Yine de çalıştır** (yalnızca bir kez, dosya imzasızdır).

## Kaynaktan çalıştırma (geliştiriciler için)

1. `MailExport.bat` dosyasına **çift tıklayın** (grafik arayüz açılır).
2. **MBOX dosyası:** Gözat ile arşiv dosyanızı seçin.
3. **E-posta adreslerim:** Size ait tüm adresleri yazın (satır satır veya virgülle).
   `ad.soyad@gmail.com` ya da `Ad Soyad <ad@site.com>` biçimi kabul edilir.
4. **Çıktı klasörü:** Varsayılan `Mailexport\cikti` (değiştirilebilir).
5. **Filtrelemeyi Başlat** düğmesine basın. İlerleme çubuğu, hız ve kalan süre gösterilir.

Ayarlar `ayarlar.json` dosyasına kaydedilir; bir sonraki açılışta hazır gelir.

## Neler "benim mailim" sayılır?

| Yön | Kural |
|---|---|
| **Giden** | `From` veya `Sender` başlığındaki adres sizinkiyle eşleşiyorsa (gönderen sizseniz her zaman `giden` sayılır) |
| **Gelen** | Gönderen siz değilseniz ve `To`, `Cc`, `Bcc`, `Delivered-To`, `X-Original-To`, `X-Envelope-To`, `Envelope-To`, `X-Delivered-To`, `Apparently-To` başlıklarından birinde adresiniz varsa |

Adres karşılaştırması normalize edilir:
- Büyük/küçük harf farkı yok sayılır (Türkçe İ/ı dahil).
- `adres+etiket@site.com` → `adres@site.com` olarak eşleşir.
- Gmail/Googlemail adreslerinde noktalar yok sayılır (`a.b@gmail.com` = `ab@gmail.com`).

## Çıktı klasörü

```
cikti/
├── liste.xlsx                            Excel listesi: Tarih, Yön, Kimden, Kime, Cc, Konu, Etiketler, Boyut, Dosya, Message-ID
├── index.csv                             aynı liste CSV olarak (; ayraçlı, Excel uyumlu)
├── index.html                            tarayıcıda aranabilir web listesi (konuya tıklayınca .eml açılır)
├── rapor.txt                             sayısal özet + arşivde en sık görülen adresler
├── eml/                                  her eşleşen mail ayrı .eml dosyası (isteğe bağlı)
│   └── 2022/2022-01/20220102-110000_a1b2c3d4e5.eml
└── filtrelenmis.mbox                     yalnız eşleşenlerden oluşan tek arşiv (isteğe bağlı)
```

**Hızlı başlangıç:** Araç çubuğundaki **"Adreslerimi bul (arşivden)"** düğmesi arşivde en sık
geçen adresleri listeler — kendi adresinizden emin değilseniz buradan seçin.
**"Arşivi bul"** düğmesi bilgisayardaki `.mbox` dosyalarını kendisi arar.
Bir `.mbox` dosyasını `MailExport.bat` üzerine sürükleyip bırakırsanız da arayüz o dosyayla açılır.
Sadece liste istiyorsanız `.eml` ve `filtrelenmis.mbox` kutularını kaldırmanız yeterli (çok daha hızlıdır).

`.eml` dosyaları Outlook, Thunderbird, Gmail "İçe aktar" vb. ile tek tek açılabilir.
`filtrelenmis.mbox` dosyası Thunderbird'e doğrudan içe aktarılabilir.

**Yinelenenler:** Aynı `Message-ID` birden fazla klasörde (ör. Gelen Kutusu + Arşiv) varsa
yalnızca ilki yazılır. Kapatmak için arayüzde kutuyu kaldırın / komut satırında `--no-dedupe`.

## Komut satırı kullanımı

```bat
python mbox_filter.py "D:\arsiv.mbox" -a "ben@ornek.com" -a "ben@is.com" -o "D:\cikti"
```

Seçenekler:

| Seçenek | Açıklama |
|---|---|
| `-a, --address` | Adresiniz (tekrarlanabilir veya virgülle) |
| `-f, --addresses-file` | Her satırda bir adres olan dosya |
| `-o, --output` | Çıktı klasörü (varsayılan `.\cikti`) |
| `--format eml,mbox,xlsx,html` | Üretilecek çıktı türleri (varsayılan hepsi; `csv` ve `rapor.txt` her zaman yazılır) |
| `--suggest` | Filtrelemeden arşivde en sık geçen adresleri listele (kendi adresinizi bulmak için) |
| `--no-dedupe` | Yinelenen Message-ID'leri atma |
| `--quiet` | İlerleme satırını yazma |

Sadece liste üretmek (en hızlısı):

```bat
python mbox_filter.py "D:\arsiv.mbox" -a "ben@ornek.com" --format xlsx,html -o "D:\liste"
```

## Performans

- Motor dosyayı 8 MB'lık parçalar hâlinde okur, yalnızca başlıkları ayrıştırır; RAM kullanımı
  dosya boyutundan bağımsızdır (onlarca MB seviyesinde kalır).
- Gerçek ölçüm (bu makinede, 15,3 GB Gmail Takeout arşivi, 14.048 mesaj, liste çıktısı):
  **49 saniye — ~320 MB/sn**.
- `.eml` + `filtrelenmis.mbox` da açıksa çıktı dosyaları yazıldığı için süre disk hızına göre uzar
  (16 GB arşiv için ~8-15 dk).
- İşlem sırasında "İptal" ile durdurulabilir; o ana kadar yazılan çıktılar klasörde kalır.

## Notlar / sınırlar

- `From ` ile başlayan gövde satırları standart mbox'ta `>From ` şeklinde kaçırılmıştır
  (mboxrd). Orijinal mesaj baytları olduğu gibi korunur; eski tip mboxo arşivlerinde
  kaçırılmamış `From ` satırı varsa mbox formatının doğası gereği o noktada bölünme olabilir.
- Bozuk/eksik başlıklı mesajlar atlanmaz; `rapor.txt` içinde "Başlığı ayrıştırılamayan"
  olarak sayılır.
- `index.html` en fazla 400.000 kayıt gösterir; tamamı her zaman `index.csv` içindedir.

## Gereksinimler

- Windows 10/11 (motor Linux/macOS'ta da çalışır; başlatıcı `.bat` Windows içindir)
- Python 3.9+ (bu makinede 3.15 ile test edildi) — **ek paket gerekmez**, yalnızca standart kütüphane.

## Test

```bat
python -m unittest discover -s tests -v
```

Testler; parça sınırlarını (8 bayttan tam dosya boyutuna kadar), RFC 2047 konu çözümünü,
CRLF satır sonlarını, Gmail nokta/`+etiket` eşleşmesini, Türkçe `İ/ı` normalizasyonunu,
yinelenen Message-ID atmayı, tarihsiz mesajları, iptali, `.xlsx` geçerliliğini ve adres
önerisini kapsar.

## .exe derleme (geliştiriciler için)

```bat
python -m pip install pyinstaller
python -m PyInstaller --noconfirm --clean --onefile --windowed --name MailExport ^
  --icon assets/mail.ico --add-data "assets/mail.ico;." ^
  --version-file assets/version_info.txt --distpath dist --workpath build/work --specpath build mbox_filter_gui.py
dist\MailExport.exe --selftest
```

`--selftest` arayüz açmadan motoru küçük bir örnekle dener (çıkış kodu 0 = başarılı).
`.exe` taşınabilirdir: ayarlarını yanındaki `ayarlar.json` dosyasına yazar
(klasör yazılamıyorsa `%APPDATA%\MailExport`).

## Dosyalar

```
Mail-Mbox-Exporter/
├── MailExport.bat            çift tıkla başlatıcı (.mbox sürükleyip bırakılabilir, Python gerekir)
├── Baslat.bat                .exe paketi için başlatıcı: SmartScreen işaretini kaldırıp açar
├── mbox_filter.py            çekirdek motor + komut satırı (tek dosya, bağımlılık yok)
├── mbox_filter_gui.py        grafik arayüz (Tkinter) — .exe giriş noktası
├── assets/                   uygulama ikonu ve Windows sürüm bilgisi
├── tests/test_mbox_filter.py birim testleri
├── OKUBENI.txt               .exe kullanıcıları için hızlı kılavuz (sürüm paketine eklenir)
├── README.md                 bu kılavuz
├── CHANGELOG.md              sürüm notları
└── LICENSE                   MIT
```

Arayüz son ayarlarını `ayarlar.json` dosyasına kaydeder (ilk çalıştırmadan sonra oluşur,
`.gitignore` içindedir). `cikti/` klasörü de depoya dahil edilmez.

## Lisans

[MIT](LICENSE) © 2026 Cengiz KAYA
