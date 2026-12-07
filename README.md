# odoo-bom-downloader

Odoo 15'teki bir ürün ağacını (BOM) alt montajlarıyla birlikte açar; parçaların PDF, DXF ve IGS dosyalarını klasörlere ayırarak indirir ve parça listesini Excel olarak oluşturur. DXF dosya adlarındaki adet, montajdaki toplam adede göre güncellenir; sac parçalar plakaya (malzeme-kalınlık) göre gruplanır, parçalar sınıflandırılır ve eksik teknik resimler listelenir.

## Kurulum ve kullanım

1. [Releases](https://github.com/sngzege/odoo-bom-downloader/releases/latest) sayfasından `BOM_Indirici_Setup_<sürüm>.exe` dosyasını indirip çalıştırın.
2. Programı Başlat menüsünden açın. İlk açılışta Ayarlar penceresi açılır:

   | Alan | Değer |
   |---|---|
   | Odoo adresi | Odoo'ya giriş yapılan adres |
   | Kullanıcı | Odoo giriş e-postası |
   | Şifre / API anahtarı | Odoo giriş şifresi |

   **Bağlantıyı Test Et** ve **Kaydet**.
3. İç referansı veya Odoo ürün bağlantısını yazın, miktarı girin, **Listeye Ekle**.
4. **Tümünü İndir**. Dosyalar `İndirilenler\<iç referans>` klasörüne kaydedilir.

Yeni sürüm için: Ayarlar > **Güncelle**.
