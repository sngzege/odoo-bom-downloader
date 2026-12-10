# Değişiklikler

## 0.4.0
- Sekme içinde kategori sayfaları: Ürün Ağacı, Boru/Profil, Sac/Plaka, Bağlantı Elemanları, Sarf Malzemeler, Kategori Yok; diğer sınıflar parça varsa listelenir
- Kategori Yok sayfası: Atanacak Kategori sütunu, toplu atama, Onayla ile parçalar seçilen sayfaya taşınır
- Manuel atamalar iç referansa göre kaydedilir (atamalar.json) ve sonraki ürün ağaçlarında uygulanır
- Sağ tık: Kategori Ata, Manuel Atamayı Kaldır
- Sekmede Excel İndir: Excel atanmış kategorilerle oluşturulur
- Kural ile bulunamayan parçaların varsayılan sınıfı Kategori Yok; Freze / Tornalık atanabilir sınıf
- Sınıf adları: Bağlantı Elemanları, Sarf Malzemeler; eski kurallar dosyası otomatik dönüştürülür

## 0.3.0
- Arayüz: solda giriş, Getir ve seçenekler; sağda her ürün ağacı için sekme
- Sekmede Ürün Ağacı / Parça Listesi görünümü; sınıf, plaka / kesit, ad / kod ve eksik PDF filtresi
- Ek özellikler varsayılan açık
- Ayarlar > İpuçlarını göster: açıklama balonları ve bölüm açıklamaları
- Hiyerarşi renkleri (arayüz ve Excel): montaj seviyesine göre mavi tonlar, parça soluk sarı
- Önek sınıfları: FE- Fitil Kesiti, AE- Alüminyum Profil; DXF adı değiştirilmez, kendi klasörüne iner
- IGS adından kesit: 40x40x3mm L1500 Profil, @60x4_L1500 Boru; Excel'de kesit, boy, toplam boy ve kesit özeti
- Sınıf kuralları penceresi: kaydetme hatası giderildi, kurallar açıklamalı, sekmeli düzen
- Eski sürüm kurallar dosyası yedeklenir (kurallar.yedek.json), güncel kurallar yüklenir
- Bağlantı elemanı kelimeleri genişletildi

## 0.2.0
- Kurulum dosyası (Inno Setup), GitHub Actions ile otomatik sürüm yayınlama
- Ayarlar > Güncelle: uygulama içinden güncelleme
- Sınıf kuralları düzenleme penceresi
- Eksik PDF sayfası: montajlar ve imal parçaları
- Varsayılan kayıt konumu: İndirilenler\<iç referans>
- Plaka (malzeme-kalınlık) ayrıştırma: Excel sütunları, plaka özeti, önizleme filtresi, DXF alt klasörleri
- Varsayılan sınıf adı: Freze / Tornalık
- Sayısal sütunlar ortalı
- İndirme listesi: birden fazla ürün ağacı, ürün ağacı başına miktar
- Önizleme penceresi: ürün ağacı, parça listesi, filtre, Odoo bağlantısı
- Parça sınıflandırma, `kurallar.json`
- Excel: sınıf sayfaları, Kontrol Gereken, Eksik Dosya, ürün bağlantıları
- Toplu liste Excel'i
- İsteğe bağlı ürün görselleri, disk önbelleği, büyük görsel penceresi, görsel boyutu ayarı
- Testler

## 0.1.0
- Ürün ağacı açma, PDF/DXF/IGS indirme, DXF adet güncelleme, `FE-` kuralı
- Arayüz, exe derleme betiği
