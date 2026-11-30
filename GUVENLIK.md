# Veri güvenliği notu (ENH Kontrol)

Bu program kamulaştırma dosyalarındaki kişisel verilerle (ad-soyad, TC kimlik no, IBAN, adres...) çalışır.
Bu verilerin bilgisayar dışına çıkmaması için aşağıdaki önlemler alınmıştır.

## Program internete bağlanmaz
- Bütün okuma, OCR (yazı tanıma), kontrol ve Excel üretimi **bilgisayarınızda** yapılır. Hiçbir belge,
  tablo ya da sonuç bir sunucuya, buluta veya yapay zekâ hizmetine gönderilmez.
- OCR için kullanılan Tesseract programı .exe ile birlikte gelir ve yerel çalışır.
- **Ağ kilidi:** Program açılır açılmaz kendi içinde ağ bağlantısını kapatır (`enh/guvenlik.py`).
  Kullanılan bir kütüphane ileride kendiliğinden bağlantı denese bile bağlantı kurulamaz.
- **Otomatik denetim:** Her derlemede bir test, program kodunda hiçbir ağ kütüphanesi
  (socket, http, urllib, requests, smtp, ftp...) kullanılmadığını ve ağ kilidinin çalıştığını doğrular
  (`tests/test_anonim_guvenlik.py`). Bu test geçmezse .exe üretilmez.
- Program güncelleme kontrolü, kullanım istatistiği, hata raporu gönderimi yapmaz.

## Verileriniz nerede durur
- Belgeler ve tablolar sizin seçtiğiniz klasörlerde kalır. Program yalnızca hat klasörünün içindeki
  `_ENH_Kontrol` klasörüne kontrol raporu, işlem kaydı, tablo yedeği ve ödeme emri yazar.
- Son seçtiğiniz klasör yolları `%APPDATA%\ENH_Kontrol\son_secimler.json` dosyasında tutulur
  (yalnızca klasör yolları, belge içeriği değil).
- Bu klasörlere kimlerin erişebildiği şirketinizin dosya paylaşım yetkilerine bağlıdır. Ortak
  sürücüde çalışıyorsanız `_ENH_Kontrol` klasöründeki raporlar da kişisel veri içerir.

## Belgeleri paylaşmanız gerekirse: Anonimleştir
Açılış ekranındaki **Kişisel Verileri Anonimleştir** düğmesi (veya
`ENH_Kontrol.exe anonim --klasor "D:\Hatlar\Test\4"`) seçilen klasörün karartılmış kopyasını
`<klasör>_ANONIM` klasörüne üretir. Orijinallere dokunmaz.

- Karartılanlar: ad-soyad, TC kimlik no (sağlama hanesiyle doğrulanır), IBAN, telefon, e-posta, adres,
  doğum tarihi/yeri, baba/ana adı, UYAP doğrulama kodu, hesap/müşteri no, metinli PDF'lerdeki küçük
  resimler (QR kod, imza, kaşe), dosya adlarındaki kişi adları, belge bilgileri (yazar vb.).
- Kalanlar: mahkeme, esas/karar no, ada/parsel, mahalle, alanlar, birim fiyat, tutarlar, tarihler.
  Böylece anonim kopyalar programda aynı sonucu verir.
- Aynı kişi bütün belgelerde aynı takma adı alır (KISI-1, KISI-2 ...); tablodaki malik adları da dahil.
- Metinli PDF'lerde karartılan yazı dosyadan gerçekten silinir (yalnızca üstü örtülmez).
  Taranmış sayfalar karartıldıktan sonra yalnızca görüntü olarak kaydedilir, altında gizli metin kalmaz.
- Word, UDF, e-posta gibi desteklenmeyen dosyalar güvenlik için **kopyalanmaz**.
- `_Anonimlestirme_Ozeti.xlsx` hangi dosyada kaç değer karartıldığını gösterir; karartılan
  değerlerin kendisini içermez.

**Sınırlar:** Ad-soyad tanıma %100 olamaz (etiketsiz, alışılmadık adlar; el yazısı; bozuk taramalar;
taranmış sayfadaki QR kod ve imzalar). Kopyaları paylaşmadan önce her sayfayı açıp gözle kontrol edin,
gözden kaçanı paylaşmayın.
