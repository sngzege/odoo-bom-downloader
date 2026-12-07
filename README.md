# odoo-bom-downloader

Odoo 15 ürün ağaçlarını (BOM) alt montajlarıyla birlikte açar; PDF, DXF ve IGS dosyalarını indirir, parça listesini Excel olarak üretir.

## Özellikler

- Birden fazla ürün ağacı için indirme listesi, ürün ağacı başına miktar
- Önizleme: ürün ağacı ve parça listesi, sınıf, kontrol notu, Odoo bağlantısı
- Parça sınıflandırma: Sac, Boru/Profil, Bağlantı Elemanı, Sarf Malzeme, Elektrik/Elektronik, Freze / Tornalık
- Önizlemede sınıf, plaka ve metin filtresi
- Excel: hiyerarşik BOM, sınıf sayfaları, plaka (malzeme-kalınlık) özeti, kontrol listesi, eksik PDF listesi (parça ve montaj), ürün bağlantıları
- DXF dosyalarını plaka alt klasörlerine ayırma
- Toplu liste: birden fazla ürün ağacının birleşik parça listesi
- İsteğe bağlı ürün görselleri (liste, önizleme, Excel); görsele tıklama: büyük görsel, Ctrl + tekerlek: görsel boyutu

## Kurulum

[Releases](https://github.com/sngzege/odoo-bom-downloader/releases) sayfasından `BOM_Indirici_Setup_<sürüm>.exe` indirilip çalıştırılır. Yönetici yetkisi gerekmez; kurulum konumu `%LOCALAPPDATA%\Programs\BOM Indirici`, Başlat menüsü ve isteğe bağlı masaüstü kısayolu oluşturulur.

## Güncelleme

Ayarlar > Güncelle: son sürümü kontrol eder, yeni sürüm varsa kurulum dosyasını indirir, sessiz kurulum yapar ve programı yeniden açar. Ayarlar korunur.

## Sürüm yayınlama

1. `odoo_bom_export.py` içinde `__version__` artırılır, `CHANGELOG.md` güncellenir.
2. Değişiklik `main` dalına alınır.
3. `Release` iş akışı (GitHub Actions) testleri çalıştırır, kurulum dosyasını derler, `v<sürüm>` sürümünü yayımlar. Sürüm zaten varsa derleme atlanır.

Güncelleme kontrolü GitHub API'sini kimlik doğrulamasız kullanır; repo herkese açık olmalıdır.

## Yerel derleme

Windows, Python 3.10+, isteğe bağlı Inno Setup 6:

```
build_exe.bat
```

Çıktı: `dist\BOM_Indirici\` ve Inno Setup kuruluysa `dist\BOM_Indirici_Setup_<sürüm>.exe`.

Geliştirme ortamında çalıştırma:

```
pip install openpyxl pillow keyring
python bom_indirici.py
```

## Ayarlar

| Alan | Açıklama |
|---|---|
| Odoo adresi | `odoo.firma.com` |
| Veritabanı | Boş bırakılırsa otomatik |
| Kullanıcı | Odoo giriş e-postası |
| Şifre / API anahtarı | Odoo giriş şifresi. İki adımlı doğrulama açıksa API anahtarı: geliştirici modu (`/web?debug=1`) > Tercihlerim > Hesap Güvenliği > Yeni API Anahtarı |
| Ek alan | Dosyalar özel many2many alanındaysa: `product.template.<alan>` |

Ayarlar `%APPDATA%\OdooBomIndirici\ayarlar.json` dosyasında, şifre / API anahtarı Windows Kimlik Bilgisi Yöneticisi'nde tutulur.

## Çıktı

```
<kayıt konumu>\            (varsayılan: İndirilenler)
├── Toplu_Liste_<tarih>.xlsx
└── <iç referans>\
    ├── BOM_<iç referans>.xlsx
    ├── PDF\
    ├── DXF\
    │   ├── stnpsl304-2mm\
    │   ├── st37-2mm\
    │   └── FE-Profil\
    └── IGS\
```

### Dosya adları

| Tür | Kural |
|---|---|
| PDF | `<iç referans>.pdf` |
| DXF | Odoo'daki ad korunur, yalnızca adet güncellenir: `...-2mm-2adet.dxf` → `...-2mm-12adet.dxf` |
| DXF (`FE-`) | Profil kesiti, değiştirilmez |
| DXF klasörü | Plaka seçeneği açıkken `<malzeme>-<kalınlık>mm`; `FE-` dosyaları `FE-Profil`, ayrıştırılamayanlar `Belirsiz` |
| IGS | Odoo'daki ad |

### Excel sayfaları

| Sayfa | İçerik |
|---|---|
| Özet | Sınıf bazında kalem ve miktar, plaka bazında kalem ve miktar |
| BOM Listesi | Hiyerarşik ürün ağacı, gruplanabilir |
| Sac | Plaka, malzeme, kalınlık; plakaya göre sıralı |
| Boru-Profil, ... | Sınıf bazında toplam miktarlar |
| Kontrol Gereken | Sınıfı ad eşleşmesiyle belirlenen parçalar |
| Eksik PDF | PDF'i olmayan montajlar ve imal parçaları (Sac, Boru/Profil, Freze / Tornalık) |

## Sınıflandırma

Öncelik sırası:

1. Montaj: ürün ağacı var
2. Sac: DXF var
3. Boru/Profil: IGS var veya DXF adı `FE-` ile başlıyor
4. Odoo ürün kategorisi
5. Ad eşleşmesi (kontrol notu eklenir)
6. Freze / Tornalık (kontrol notu eklenir)

Elektrik/Elektronik yalnızca Odoo kategorisinden atanır. Kurallar Ayarlar > Sınıfları Düzenle penceresinden düzenlenir: sınıf ekleme/silme, öncelik sırası, Odoo kategori ifadeleri, kelime listeleri, desenler ve deneme alanı. Kayıt: `%APPDATA%\OdooBomIndirici\kurallar.json`.

## Dosya kaynakları

Dosyalar ürün kartındaki binary alanlardan okunur (`worksheet`, `x_studio_dxf_files`, `x_studio_dxf_dosyas`, `x_studio_step_dosyas`, `worksheet_other`). Yeni eklenen binary alanlar otomatik bulunur. Adı olmayan dosyaların türü içerikten belirlenir.

## Komut satırı

```
python odoo_bom_export.py --kesif <iç referans>
python odoo_bom_export.py --urun <iç referans> --adet 5 --dxf-plaka
```

Bağlantı: `--url --db --user` veya `ODOO_URL`, `ODOO_DB`, `ODOO_USER`, `ODOO_KEY`.

## Test

```
pip install pytest openpyxl pillow
python -m pytest tests
```
