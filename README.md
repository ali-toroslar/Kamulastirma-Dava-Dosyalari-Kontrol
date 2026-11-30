# ENH Bilirkişi Raporu Kontrol Programı (prototip v0.7)

Acele kamulaştırma (2942 s.K. md. 27) ve bedel tespit/tescil (md. 10) davalarında gelen taranmış
**Fen** ve **Bedel Tespit** bilirkişi raporlarını okur, ana parsel listenizle karşılaştırır, bedel
hesaplarını yeniden yapar ve onayladığınız dosyalar için **mahkeme / banka / esas no bazında ödeme emri**
Excel'i hazırlar. Tamamen bilgisayarınızda çalışır, hiçbir veri internete gönderilmez.



## Gerçek rapor düzeni ve toplu taranmış PDF (v0.7)
- Bilirkişi raporlarında irtifak bedeli şöyle kontrol edilir: **parsel değeri × (irtifak alanı / tapu alanı) × değer kaybı oranı**.
  Parsel değeri ağaç/muhdesat bedelini içerebilir; bilirkişinin yüzdeyi 2 haneye yuvarlaması kabul edilir.
- 10. madde hisseli taşınmazlar: davalıların payına düşen bedel (K13), acele bedelinin davalı payı kadar mahsubu (K11),
  davalılara ödenecek fark (K12) ve muhtıradaki tutar (K14) karşılaştırılır. Ödeme emrine mahkemenin istediği tutar yazılır.
- Muhtıradan tutar, yazı tarihi, süre (gün) ve "vadeli hesaba depo" bilgisi okunur.
- **Toplu PDF:** Gelen klasöründeki çok sayfalı bir PDF birden fazla belge içeriyorsa (ör. 20 dosyanın raporu tek taramada)
  "1. Gelen Evrakı Dağıt" adımı sayfa numaralarına ve başlıklara bakarak belgeleri ayırır, her birini kendi ID klasörüne koyar.
  Asıl toplu PDF silinmez, `Gelen\_Bolunmus_Toplu_PDF` klasörüne alınır.
- OCR bir kez yapılır: okunan metin `_ENH_Kontrol\Okuma_Kayitlari\onbellek` içinde saklanır, kontrol adımı aynı dosyayı yeniden OCR'lamaz.

## Veri güvenliği ve anonimleştirme (v0.6)
- Program internete bağlanmaz; açılışta ağ erişimini kendi içinde kapatır. Ayrıntı: [GUVENLIK.md](GUVENLIK.md).
- **Kişisel Verileri Anonimleştir** (açılış ekranı) / `ENH_Kontrol.exe anonim --klasor <klasör>`:
  ad-soyad, TC no, IBAN, telefon, e-posta, adres vb. karartılmış kopyayı `<klasör>_ANONIM` klasörüne yazar.
  Esas no, ada/parsel, alan ve tutarlar korunur; anonim kopyalar programda aynı kontrol sonucunu verir.
  Paylaşmadan önce kopyaları gözle kontrol edin.

## İki ayrı akış

Program açılınca iki seçenek sunar. 27. madde ödemesini yapan ile 10. madde ödemesini yapan farklı
birimler olabileceği için her akış yalnızca kendi dosyalarını görür ve kendi ödeme emrini üretir
(`Odeme_Emri_27_...`, `Odeme_Emri_10_...`). Her akışta üç düğme vardır: **1. Gelen Evrakı Dağıt**,
**2. Kontrol Et**, **3. Onaylananları İşle + Ödeme Emri**.

- **27. Madde Kontrol** (acele kamulaştırma): bilirkişi raporu tablo ile karşılaştırılır, bedel yeniden
  hesaplanır, muhtıradaki tutarla kıyaslanır.
- **10. Madde Kontrol** (bedel tespit ve tescil): iki aşamalıdır.
  1. *Bilirkişi aşaması*: rapor kontrol edilir, acele toplamı mahsup edilerek fark bedel bulunur.
  2. *Karar aşaması*: gerekçeli kararın **HÜKÜM** kısmı okunur; her fıkra "Karar Kalemleri" sayfasında
     ayrı satırdır: fark bedel, **kanuni faiz** (dava tarihi + 4 ay'dan ödeme tarihine kadar, oranlar
     `ayarlar.yaml > faiz` bölümünde), **karşı vekâlet ücreti**, yargılama gideri, harç, tescil (bilgi) ve
     sınıflanamayan fıkralar. Birden fazla tutar ve "veya / ya da" içeren fıkralar **SEÇİN** diye işaretlenir;
     ödenecek seçeneği kullanıcı belirler. Her satırda hüküm fıkrasının kendi metni de yer alır.
  Fark bedel bilirkişi aşamasında ödenecekse karar aşamasında ayrıca onaylanmaz; ikisi aynı anda
  onaylansa da program yalnız birini ödeme emrine alır.

## Kurulum ve klasör düzeni

Program **bir kez** kurulur (ör. `C:\ENH_Kontrol` veya ortak bir ağ klasörü). Her hat klasörüne kopyalanmaz.
Programı açıp **hat klasörünü** ve o hattın **kamulaştırma tablosunu** seçersiniz; son seçimler hatırlanır.

```
<Hat klasörü>\
    Kamulastirma_Tablosu.xlsx      (iki satırlı başlıklı takip tablonuz)
    4\                             (ID NO)
        27.Madde\  1 Bilirkişi Raporu.pdf, 1.1 Muhtıra.pdf, 3 Ödeme Yazısı.pdf, 4 Dekont.pdf ...
        10.Madde\  1 Bilirkişi Raporu.pdf, 1.1 Muhtıra.pdf ...
        8.Madde\   (uzlaşma, program dokunmaz)
    _ENH_Kontrol\                  (program oluşturur)
        Islem_Kaydi.xlsx           hangi dosya hangi rapor sürümüyle ne zaman işlendi
        Kontrol_Raporlari\  Odeme_Emirleri\  Tablo_Yedekleri\  Okuma_Kayitlari\
```

Belge türü dosya adından anlaşılır: adında "Bilirkişi" geçen rapordur, "Muhtıra" veya "Ödeme Yazısı" geçen
mahkemenin ödeme yazısıdır (banka, IBAN ve istenen tutar buradan okunur), "Dekont" ödemenin yapıldığını gösterir.

## 0. adım: Toplu gelen evrakı dağıtma

Mahkemeden toplu gelen raporlar ve evraklar adları ne olursa olsun tek bir "gelen" klasörüne konur.
**Gelen Evrakı Dağıt** her belgeyi okur:
- Türünü içerikten bulur: Bilirkişi Raporu, Muhtıra, Gerekçeli Karar, Ödeme Yazısı, Dekont.
- Belgedeki esas / D.İş numarasını (ve mahkemeyi) tablodaki acele ve md.10 dava bilgileriyle eşleştirip
  ID'yi ve 27/10. maddeyi bulur. Esas numarası yoksa ada/parsel ile dener.
- Önce bir plan gösterir; onaylarsanız belgeyi `<Hat>\<ID>\27.Madde` (veya 10.Madde) klasörüne standart adla
  taşır: `1 Bilirkişi Raporu.pdf`, `1.1 Muhtıra.pdf`, `2 Gerekçeli Karar.pdf`, `3 Ödeme Yazısı.pdf`, `4 Dekont.pdf`.
  Klasör yoksa oluşturur.
- Klasörde aynı türden belge varsa üzerine yazmaz, `(2)` ekiyle koyar (ör. ek rapor); kontrol adımı ek raporu
  önce okur. Birebir aynı dosya zaten klasördeyse `_Mukerrer`, eşleşemeyen belge `_Eslesmeyen` alt klasörüne alınır.
- Her dağıtım `_ENH_Kontrol\Dagitim` altında Excel olarak kaydedilir (hangi dosya nereye gitti).

## Nasıl çalışır (iki adım)

1. **Yeni Raporları Kontrol Et** – Hat klasöründeki tüm ID / 27.Madde / 10.Madde klasörleri taranır. Yalnızca
   **yeni** dosyalar okunur; şunlar atlanır ve kontrol raporunun "Atlananlar" sayfasında nedeniyle listelenir:
   - İşlem kaydında aynı rapor sürümüyle zaten işlenmiş olanlar,
   - Tabloda o davanın bedelleri zaten dolu olanlar (program kurulmadan önce elle işlenmişler).
   Rapor sonradan değişirse (ek rapor) dosya yeniden kontrol edilir ve "rapor değişmiş" uyarısı verilir.
2. Kontrol raporunda yeşil satırlar `E` ile gelir; sarıları inceleyip uygunsa `E` yazın ve kaydedin.
3. **Onaylananları Tabloya İşle + Ödeme Emri** – Tablonun yedeği alınır, bedeller tablonuzdaki ilgili
   sütunlara yazılır (**dolu hücrenin üzerine asla yazılmaz**, formüller korunur), dekontu olmayanlar için
   mahkeme / banka bazında ödeme emri üretilir ve işlem kaydına eklenir. Aynı dosya ikinci kez işlenemez.

"Daha önce tamamlanmış dosyaları da karşılaştır" kutusu işaretlenirse tamamlanmış dosyalar da okunur ve
rapordaki bedel tablodaki kayıtla karşılaştırılır (K16). Bu mod tabloya hiçbir şey yazmaz; programın
doğruluğunu eski dosyalarınızla sınamak içindir.

## Kontroller

| Kod | Kontrol |
|---|---|
| K1 | Rapordaki ada/parsel ana listede var mı |
| K2 | Mahkeme ve esas no listedeki dava ile aynı mı |
| K3 | Fen raporu tapu alanı = liste tapu alanı |
| K4 / K5 | Fen raporu mülkiyet / irtifak alanı = talep edilen alan (±0,5 m² uyarı, üstü uygun değil) |
| K6 | Bedel raporu fen raporundaki alanları mı kullanmış |
| K7 | Mülkiyet bedeli = alan × m² birim değer |
| K8 | İrtifak bedeli = alan × birim değer × irtifak oranı (oran OCR'da okunamazsa bedelden geri hesaplanır ve uyarı verilir) |
| K9 | Toplam = mülkiyet + irtifak + muhdesat |
| K10 | Birim değer / irtifak oranı aynı mahalledeki raporların ortancasından %30'dan fazla sapıyor mu |
| K11 | Md.10: raporda mahsup edilen tutar = acele davasında yatırdığınız tutar |
| K12 | Md.10: fark bedel = toplam − mahsup (sıfır/negatifse "ek ödeme yok") |
| K14 | Mahkemenin muhtıra / ödeme yazısındaki tutar = hesaplanan ödenecek tutar |
| K15 | Daha önce işlenmiş dosyanın bilirkişi raporu değişmiş mi (ek rapor) |
| K16 | Doğrulama modu: rapordaki bedel = tabloda kayıtlı bedel |

Toleranslar, ana liste sütun adları ve rapordan okuma desenleri `ayarlar.yaml` dosyasındadır;
Not Defteri ile değiştirilebilir.

## Tablo sütunları

`ayarlar.yaml > tablo > sutunlar` programın kullandığı sütunları tablonuzdaki başlıklara eşler. Aynı adlı
sütunlar üst satırdaki grup adıyla ayrılır: `ACELE KAMULAŞTIRMA DAVA BİLGİLERİ > DİREK BEDELİ`.
Md.10 mahsubu için acele grubundaki `TOPLAM KAMULAŞTIRMA BEDELİ` kullanılır. Md.10 onaylandığında
`DİREK BEDELİ` ve `İRTİFAK BEDELİ` sütunlarına md.10 raporundaki bedeller, `FARK KAMULAŞTIRMA BEDELİ`
sütununa (toplam − acele toplamı) yazılır.

## Windows'a kurulum

1. Python 3.11 veya üstü (BT biriminden istenebilir; "Add to PATH" seçili olmalı).
2. **Tesseract OCR**: UB Mannheim Windows kurulumu (https://github.com/UB-Mannheim/tesseract/wiki) ile
   kurulurken "Turkish" dil paketi seçilir. Kurulu klasörün (`C:\Program Files\Tesseract-OCR`) içeriğini
   program klasöründeki `tesseract\` klasörüne kopyalamanız yeterli; yönetici yetkisi olmayan
   bilgisayarda da böyle çalışır. `tesseract\tessdata\tur.traineddata` dosyası bulunmalıdır.
3. `Kurulum.bat` çalıştırılır. Şirket bilgisayarında internet yoksa, internetli bir bilgisayarda
   `Paketleri_Indir.bat` çalıştırıp oluşan `paketler` klasörünü buraya kopyalayın.
4. `Baslat.bat` ile program açılır.

Komut satırı kullanımı:
```
ENH_Kontrol.exe kontrol --hat "D:\Hatlar\Test" --tablo "D:\Hatlar\Test\Tablo.xlsx" [--dogrulama]
ENH_Kontrol.exe isle --hat "D:\Hatlar\Test" --tablo "D:\Hatlar\Test\Tablo.xlsx"
```

## Deneme

`ornek\Hat_Ornek` klasörü uydurma bir hattır (5 ID, bazı raporlar taranmış, bazıları bilerek hatalı).
İlk kontrolde beklenen: 1 UYGUN, 2 UYARI, 2 UYGUN DEĞİL, 2 atlanan (tabloda dolu).

## Bilinen sınırlar (prototip)

- Rapordan okuma desenleri uydurma örnek raporlara göre yazıldı. Gerçek bilirkişi şablonları için
  `ayarlar.yaml > desenler` bölümünün gerçek örneklerle güncellenmesi gerekir.
- Bir raporda tek parsel olduğu varsayılır. Birden fazla parsel içeren toplu raporlar sonraki sürümde.
- Kanuni faiz, hisse bazlı dağıtım ve el yazısı notlar henüz ele alınmıyor.
