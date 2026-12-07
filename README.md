# Odoo BOM & Teknik Dosya İndirici

Bir montaj kodundan (veya Odoo ürün linkinden) hiyerarşik BOM listesini ve parçaların
PDF / DXF / IGS dosyalarını klasörlere ayırarak indirir.

## Dosyalar
| Dosya | Ne işe yarar |
|---|---|
| `bom_indirici.py` | Arayüz |
| `odoo_bom_export.py` | Çekirdek (arayüz bunu kullanır; tek başına komut satırından da çalışır) |
| `build_exe.bat` | Windows'ta tek dosyalık `BOM_Indirici.exe` üretir |
| `calistir.bat` | .exe yapmadan, Python kurulu bilgisayarda arayüzü açar |

## Kurulum (bir kez, Ege)
1. Windows'ta Python 3.10+ kur ("Add to PATH" işaretli).
2. Klasördeki `build_exe.bat`'a çift tıkla → `dist\BOM_Indirici.exe` oluşur.
3. Bu .exe'yi planlama ekibine ver. Onların bilgisayarında Python gerekmez.

> Windows SmartScreen ilk açılışta "tanınmayan uygulama" diyebilir → *Ek bilgi › Yine de çalıştır*.

## Kullanım (planlama ekibi)
1. İlk açılışta **Ayarlar** penceresi açılır:
   - Odoo adresi: `odoo.firma.com` (link de yapıştırılabilir, sadece domain alınır)
   - Veritabanı: boş bırakılabilir
   - Kullanıcı: Odoo giriş e-postası
   - API anahtarı: Odoo › sağ üst profil › Tercihlerim › Hesap Güvenliği › Yeni API Anahtarı
   - **Bağlantıyı Test Et** → **Kaydet**
2. Ana pencerede montaj kodunu yaz **ya da** Odoo'daki ürün sayfasının linkini yapıştır.
3. İstediklerini işaretle: BOM listesi, PDF, DXF, IGS.
4. Gerekirse kayıt yerini değiştir (varsayılan: `İndirilenler\Odoo_BOM`).
5. **İndir**. Bitince klasör açılabilir:
```
Odoo_BOM\DURAK-001\
├── BOM_DURAK-001.xlsx
├── PDF\
├── DXF\    Dt00027-st37-2mm-12adet.dxf  ← adet montajdan hesaplanır
└── IGS\
```
Aynı montaj tekrar indirilirse eski PDF/DXF/IGS klasörlerinin silinip yenilenmesi sorulur.

## Excel içeriği
- **Hiyerarşik BOM** – Excel'in solundaki +/- ile açılır/kapanır, toplam miktarlar çarpılmış
- **DXF Sac Listesi / IGS Profil Listesi / PDF Listesi** – aynı parça farklı montajlarda geçse de tek satır, toplam adet
- **Eksik Dosya** – dosyası olmayan parçalar
- Turuncu satırlar: isim kalıba uymuyor veya bir parçada birden çok DXF var → kontrol et

## Dosya adları
- **PDF:** sadece parçanın iç referans kodu → `AS-3260.pdf`
- **DXF:** Odoo'daki ad aynen korunur, sadece adet kısmı montaj adediyle değişir:
  `PR-3262-stnpsl304-2mm-2adet.dxf` → `PR-3262-stnpsl304-2mm-12adet.dxf`.
  Kod değişmez, önüne/arkasına bir şey eklenmez.
- **FE-** ile başlayan DXF'ler (profil kesiti) hiç değiştirilmez.
- Adında adet kısmı bulunmayan DXF'ler olduğu gibi iner ve Excel'de turuncu işaretlenir.
- Adet değişimi arayüzdeki kutucukla kapatılabilir.

## Linkler
Kabul edilen Odoo linkleri: ürün (`product.template` / `product.product`) ve BOM (`mrp.bom`) form sayfaları.
BOM linki verilirse tam o BOM kullanılır (ürünün birden çok BOM'u varsa işe yarar).

## Testler
```bash
pip install pytest openpyxl pillow
python -m pytest tests
```

## Komut satırı (isteğe bağlı)
```bash
python odoo_bom_export.py --kesif Dt00027            # dosyaların Odoo'da nerede durduğunu gösterir
python odoo_bom_export.py --urun DURAK-001 --adet 5
```
Bağlantı: `ODOO_URL`, `ODOO_DB`, `ODOO_USER`, `ODOO_KEY` ortam değişkenleri.

## Notlar
- API anahtarı Windows Kimlik Bilgisi Yöneticisi'nde saklanır (keyring), ayarlar `%APPDATA%\OdooBomIndirici\ayarlar.json`.
- Varyant bazlı BOM satır filtreleri ve birim dönüşümleri (kg ↔ adet) dikkate alınmaz.
- Dosyalar ürün kartındaki dosya alanlarından okunur (`worksheet`, `x_studio_dxf_dosyas`, `x_studio_dxf_files`,
  `x_studio_step_dosyas`, varyant için `worksheet_other`). Yeni bir dosya alanı eklenirse otomatik bulunur.
- Dosya adı alanı olmayan dosyaların türü içeriğinden anlaşılır (PDF / DXF / IGS); bu DXF'lerde adet kalıbı
  uygulanamaz, `<kod>-<adet>adet.dxf` olarak iner ve Excel'de turuncu işaretlenir.
- Varyanta özel worksheet doluysa şablonun aynı türdeki dosyası yerine o alınır.
- Ürünün sohbet/ek kayıtlarındaki dosyalar varsayılan olarak alınmaz (komut satırında `--sohbet-ekleri`).
