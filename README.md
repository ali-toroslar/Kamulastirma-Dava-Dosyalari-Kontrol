# ENH Bilirkişi Raporu Kontrol Programı (prototip v0.1)

Acele kamulaştırma (2942 s.K. md. 27) ve bedel tespit/tescil (md. 10) davalarında gelen taranmış
**Fen** ve **Bedel Tespit** bilirkişi raporlarını okur, ana parsel listenizle karşılaştırır, bedel
hesaplarını yeniden yapar ve onayladığınız dosyalar için **mahkeme / banka / esas no bazında ödeme emri**
Excel'i hazırlar. Tamamen bilgisayarınızda çalışır, hiçbir veri internete gönderilmez.

## Nasıl çalışır (iki adım)

1. **Raporları Oku ve Kontrol Et** – Ana listeyi ve rapor klasörünü seçin. Program her raporu okur
   (metinli PDF doğrudan, taranmış PDF/TIFF/JPG Türkçe OCR ile), raporları esas no + ada/parsel ile
   eşleştirir, kontrolleri yapar ve `Kontrol_Raporu_YYYYAAGG.xlsx` üretir.
2. Kontrol raporunu açın. Yeşil (UYGUN) satırlarda **Onay** sütunu `E` gelir. Sarı (UYARI) satırları
   `Kontroller` sayfasından inceleyip uygun bulursanız `E` yazın, kaydedin.
3. **Ödeme Emri Oluştur** – `Odeme_Emri_YYYYAAGG.xlsx` (mahkeme+banka ara toplamlı, genel toplamlı) ve
   `Ana_Liste_guncel_YYYYAAGG.xlsx` (orijinal listenin kopyası, rapor değerleri ve durum eklenmiş) üretilir.
   Orijinal listeniz değiştirilmez.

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
| K13 | Acele: listede bu parsel için daha önce ödeme görünüyor mu (mükerrer ödeme uyarısı) |

Toleranslar, ana liste sütun adları ve rapordan okuma desenleri `ayarlar.yaml` dosyasındadır;
Not Defteri ile değiştirilebilir.

## Ana liste sütunları

`ayarlar.yaml` içindeki `sutunlar` bölümü, programın beklediği bilgileri sizin Excel başlıklarınıza
eşler. Örnek liste: `ornek/Ana_Liste_Ornek.xlsx`. Md.10 mahsubu için **"Acele Yatırılan Toplam Bedel (TL)"**
sütunu gereklidir; program acele ödeme emri ürettiğinde bu sütunu (boşsa) kendisi doldurur.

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
python ana.py kontrol --liste Liste.xlsx --raporlar Raporlar --cikti Cikti
python ana.py odeme --kontrol Cikti\Kontrol_Raporu_....xlsx --liste Liste.xlsx --cikti Cikti
```

## Deneme

`python ornek_veri_uret.py` uydurma 6 parsellik bir liste ve 12 rapor üretir (bazıları taranmış görüntü,
bazıları bilerek hatalı). Beklenen sonuç: 1 UYGUN, 2 UYARI, 3 UYGUN DEĞİL.

## Bilinen sınırlar (prototip)

- Rapordan okuma desenleri uydurma örnek raporlara göre yazıldı. Gerçek bilirkişi şablonları için
  `ayarlar.yaml > desenler` bölümünün gerçek örneklerle güncellenmesi gerekir.
- Bir raporda tek parsel olduğu varsayılır. Birden fazla parsel içeren toplu raporlar sonraki sürümde.
- Kanuni faiz, hisse bazlı dağıtım ve el yazısı notlar henüz ele alınmıyor.
