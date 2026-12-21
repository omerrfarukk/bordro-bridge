# Bordro Bridge — Türkçe kullanım

Excel ve CSV bordro dışa aktarımlarını ortak bir şablona dönüştüren, yerelde
çalışan açık kaynak araç. İlk sürümdür. Gerçek müşteri verisiyle veya belirli
bir muhasebe programının şablonuyla doğrulanmış uyumluluk iddiası yoktur.

## Kurulum

Python 3.10 veya daha yenisini kurun. Bu klasörde terminal açıp çalıştırın:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m pip install --no-deps -e .
.\.venv\Scripts\python.exe -m bordro_bridge.gui
```

Kurulumdan sonra Windows'ta `BASLAT.cmd` dosyasına çift tıklayabilirsiniz.
Mac/Linux'ta Python yolu `.venv/bin/python` olur. Grafik arayüz için Tkinter gerekir.

## İlk deneme

1. Kaynak dosya olarak `examples/ornek-bordro.csv` seçin. Veriler tamamen kurgudur.
2. Çıktı dosyasını yeni bir adla kaydedin.
3. Tutar biçimi `tr` kalsın. `1.234,56` Türkçe, `1,234.56` İngilizce biçimdir.
4. **Excel'e dönüştür** düğmesine basın.
5. Çıktıda `Bordro` kabul edilen satırları, `Hatalar` dışlanan satırları ve
   nedenlerini, `Ozet` ise sayıları gösterir.

Hata örneği için `examples/hatalari-goster.csv` kullanın. 5 veri satırının
1'i kabul edilir; hatalı tutar, mükerrer personel/dönem ve geçersiz dönem/gün
nedeniyle 4 satır dışlanır. Bir satırda birden fazla hata olabilir.

## Sütunlar

| Standart alan | Tanınan başlık örneği | Kural |
| --- | --- | --- |
| `employee_id` | Sicil No, Personel Numarası | Zorunlu, kaynakta metin |
| `full_name` | Ad Soyad, Adı Soyadı | Zorunlu |
| `period` | Dönem, Bordro Dönemi | YYYY-AA veya AA.YYYY vb. |
| `gross_pay` | Brüt Ücret, Toplam Brüt | Brüt veya netten biri gerekli |
| `net_pay` | Net Ücret, Net Ödenecek | Brüt veya netten biri gerekli |
| `paid_days` | Gün, Çalışma Günü | İsteğe bağlı, tam sayı 0–31 |

Kaynakta sayısal saklanmış sicil numaraları reddedilir; kaybolmuş baştaki
sıfırlar tahmin edilmez. Eksik tutar sıfıra çevrilmez. Aynı personel ve dönem
birden fazla satırdaysa bütün tekrarlar dışlanır. Formüller hesaplanmaz;
eşlenen sütunlarda formül varsa ilgili satır dışlanır.

Farklı başlıklar için `examples/mapping.json` örneğini düzenleyip arayüzden
seçin. Aynı hedefe birden çok sütun eşleşirse araç tahmin yapmak yerine hata verir.

## Komut satırı

```powershell
.\.venv\Scripts\python.exe -m bordro_bridge examples/ornek-bordro.csv sonuc.xlsx
.\.venv\Scripts\python.exe -m bordro_bridge examples/ozel-basliklar.csv ozel.xlsx --mapping examples/mapping.json --money-locale en
.\.venv\Scripts\python.exe -m bordro_bridge girdi.xlsx sonuc.xlsx --sheet Export --header-row 3 --period 2026-12
```

Eski Türkçe CSV için `--encoding cp1254`, ayıraç için `--delimiter ";"`
kullanabilirsiniz. GUI UTF-8 CSV varsayar. Çıkış kodu 0 tam dönüşüm, 1 işlem
hatası, 2 ise dosya üretildi ancak bazı satırlar dışlandı anlamına gelir.

## Kapsam ve gizlilik

Araç bordro hesaplamaz, vergi/teşvik hesabı yapmaz. Resmî SGK dosyası veya
Logo/Luca/Mikro/ETA yükleme şablonu üretmez. PDF/OCR desteği yoktur.
Sadece ortak bir veri aktarım şablonu üretir. Gün aralığı bir dosya kontrolüdür;
mevzuat uygunluk kontrolü değildir.

Uygulama dosyaları internete göndermez. Bağımlılık kurulumu internet gerektirir.
Çıktının Bordro sayfası kabul edilen kişisel verileri içerir; gerçek dosyaları
GitHub'a yüklemeyin. Hata sayfasında ham hücre değerleri bulunmaz. Sorun
bildirirken yalnızca kurgusal örnek kullanın.

Boyut, para hassasiyeti, özel eşleme ve API ayrıntıları için [README](README.md).
MIT lisanslıdır. İlk uygulama yapay zekâ desteğiyle hazırlanmıştır.
