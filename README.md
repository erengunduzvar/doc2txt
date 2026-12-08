# doc2txt (`d2t`)

Ofis belgelerini ve alternatif formatları hızlıca `.txt` dosyasına, tabloları/hesap tablolarını ise `.csv` dosyasına toplu (mass) olarak dönüştüren Windows komut satırı aracı.

## Desteklenen Formatlar

- **Metin / Belge -> `.txt` (UTF-8)**: `.docx`, `.odt`, `.rtf`, `.pdf`, `.doc` *(Windows Office COM)*
- **Sunum -> `.txt` (UTF-8)**: `.pptx`, `.odp`, `.ppt` *(Windows Office COM)*
- **Kaynak Kod / Tanım -> `.txt` (UTF-8)**: `.lf`, `.rpg`, `.clp`, `.java` *(büyük/küçük harf duyarsız, ör. `.LF`, `.RPG`, `.CLP`)*
- **E-posta -> `.txt` (UTF-8)**: `.msg` *(Outlook e-posta başlıkları, ek dosya adları ve gövde metni)*
- **Hesap Tablosu -> `.csv` (UTF-8 / `--bom`)**: `.xlsx`, `.xlsm`, `.xls`, `.ods`
  - Tek sayfalı dosyalar: `<dosya>.csv`
  - Çok sayfalı dosyalar: `<dosya>__<sayfa_adı>.csv`

## CMD / PowerShell Kullanımı

```cmd
:: Grafik arayüzü (pencere) aç — tüm flag'leri ve çıktı klasörünü ekrandan seç
doc2txt
d2t
doc2txt --gui

:: Bulunduğunuz klasördeki desteklenen tüm dosyaları dönüştür
doc2txt .

:: Kısa komut adı (d2t) ile alt klasörler dahil tümünü dönüştür
d2t "C:\Belgelerim" -r

:: Çıktıları ayrı bir klasöre (alt klasör yapısını koruyarak) kaydet
doc2txt "C:\Belgelerim" -r -o "C:\Ciktilar"

:: Sadece belirli uzantıları dönüştür
doc2txt . --ext docx,xlsx

:: Tekil dosya dönüştürme
doc2txt rapor.docx tablo.xlsx

:: Excel'de Türkçe karakterlerin doğru açılması için CSV'lere UTF-8 BOM ekle
doc2txt . --bom

:: Mevcut çıktıları atla / sadece önizleme yap
doc2txt "C:\Belgelerim" -r --skip-existing
doc2txt "C:\Belgelerim" -r --dry-run

:: Dönüştürdükten sonra orijinal dosyaları sil (sadece .txt / .csv kalsın)
doc2txt "C:\Belgelerim" -r --deleteOriginal
```

## Seçenekler

- `-r, --recursive`: Alt klasörleri de tarar.
- `-o, --output <KLASÖR>`: Çıktıların yazılacağı klasör.
- `-w, --workers <N>`: Paralel iş parçacığı sayısı.
- `--ext <UZANTILAR>`: Virgülle ayrılmış uzantı filtresi (ör. `docx,pptx,xlsx`).
- `--skip-existing`: Çıktı dosyası zaten varsa atlar.
- `--bom`: CSV dosyalarını UTF-8 BOM (`utf-8-sig`) ile yazar.
- `--delete-original, --deleteOriginal`: Başarıyla dönüştürülen orijinal dosyaları siler, sadece çıktılar kalır.
- `--dry-run`: Dönüştürmeden, işlenecek dosyaları listeler.
- `-q, --quiet`: Sadece hataları ve özeti gösterir.
- `--gui`: Grafik arayüz penceresini açar (hiç parametre vermeden `doc2txt` veya `d2t` yazmak da arayüzü açar).
- `--version`: Sürüm bilgisini gösterir.
