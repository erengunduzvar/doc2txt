# doc2txt (`d2t`)

Ofis belgelerini ve alternatif formatları hızlıca `.txt` dosyasına, tabloları/hesap tablolarını ise `.csv` dosyasına toplu (mass) olarak dönüştüren Windows komut satırı aracı.

## Desteklenen Formatlar

- **Metin / Belge / Web -> `.txt` (UTF-8)**: `.docx`, `.docm`, `.dotx`, `.dotm`, `.odt`, `.ott`, `.rtf`, `.pdf`, `.html`, `.htm`, `.mht`, `.mhtml`, `.epub`, `.doc`, `.dot` *(Windows Office COM)*
- **Sunum -> `.txt` (UTF-8)**: `.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm`, `.odp`, `.otp`, `.ppt`, `.pps`, `.pot` *(Windows Office COM)*
- **E-posta -> `.txt` (UTF-8)**: `.msg`, `.oft` *(Outlook)*, `.eml` *(RFC 822 standart e-posta)*
- **Windows İkili / Assembly -> `.txt` (UTF-8)**: `.dll` *(güvenli statik analiz — Native PE başlıkları, sürüm bilgisi, bölümler, export/import fonksiyonları, .NET namespace/sınıf/metot ve string çıkarımı)*
- **Kaynak Kod / Tanım -> `.txt` (UTF-8, büyük/küçük harf duyarsız)**:
  - IBM i / AS/400 DDS & DB: `.lf`, `.pf`, `.dspf`, `.prtf`, `.dds`, `.icff`
  - IBM i / AS/400 RPG & ILE: `.rpg`, `.rpgle`, `.sqlrpgle`, `.sqlrpg`, `.rpg38`, `.rpg36`, `.bnd`, `.bnddir`
  - IBM i / AS/400 CL: `.clp`, `.clle`, `.cl`
  - COBOL / Mainframe: `.cbl`, `.cob`, `.cblle`, `.sqlcblle`, `.cpy`
  - JVM / SQL / Web-XML Tanımları: `.java`, `.sql`, `.jsp`, `.jspx`, `.kt`, `.kts`, `.groovy`, `.scala`, `.properties`, `.xml`, `.xsd`, `.xsl`, `.xslt`, `.wsdl`
- **Hesap Tablosu -> `.csv` (UTF-8 / `--bom`)**: `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, `.xlt`, `.xlsb`, `.ods`, `.ots`, `.tsv`
  - Tek sayfalı dosyalar: `<dosya>.csv`
  - Çok sayfalı dosyalar: `<dosya>__<sayfa_adı>.csv`

## Kurulum (Windows)

### 1. Hazır Kurulum Paketi (GitHub Releases — Önerilen)

1. [GitHub Releases](https://github.com/erengunduzvar/doc2txt/releases) sayfasından `doc2txt-1.1.0-windows-installer.zip` dosyasını indirin ve bir klasöre çıkarın.
2. **`install.bat`** dosyasına çift tıklayın (veya PowerShell üzerinden `.\install.ps1` çalıştırın).
   - Sistemde Python >= 3.10 yoksa `winget` ile Python 3.12'yi otomatik kurar.
   - Edge WebView2 Runtime eksikse `winget` üzerinden kurmayı dener.
   - `%LOCALAPPDATA%\doc2txt\venv` içinde izole ortam oluşturup tüm bağımlılıkları yükler.
   - `doc2txt` ve `d2t` komutlarını kullanıcı `PATH` değişkenine ekler.
3. Yeni bir terminal açıp `doc2txt` veya `d2t` yazarak doğrudan kullanın. Kaldırmak için `uninstall.bat` dosyasını çalıştırabilirsiniz.

### 2. Doğrudan Wheel ile Kurulum

```powershell
pip install doc2txt-1.1.0-py3-none-any.whl
```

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
