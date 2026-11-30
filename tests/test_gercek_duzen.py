"""Gerçek bilirkişi raporu düzeni (Kasım 2026 örneklerinden kısaltılmış; adlar ve parsel bilgisi değiştirildi)."""
import sys
from pathlib import Path

KOK = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(KOK))

from enh.ayristirici import rapor_ayristir  # noqa: E402
from enh.bolucu import belge_baslangiclari  # noqa: E402
from enh.islem import ayar_yukle  # noqa: E402
from enh.klasor import odeme_yazisi_ayristir  # noqa: E402
from enh.kontrol import UYGUN, DosyaSonucu, dosyayi_kontrol_et  # noqa: E402

# 27. madde: taranmış, OCR çıktısı (O m2, "( o", "X0,35X100", "“535" gibi OCR hataları dahil)
R27 = """10 ASLİYE HUKUK MAHKEMESİ HAKİMLİĞİNE
GAZİANTEP
(BİLİRKİŞİ HEYET RAPORU )
Dosya No (o 2022/91
Davacı TÜRKİYE ELEKTİRİK DAĞITIM ANONİM ŞİRKETİ
Davalı KISI
DavaKonusu Acele Kamulaştırma Nedeniyle El koyma
Dava Tarihi 05.03.2022
Kuzey Şehir TM -Uğurca Köyü Enerji Nakil Hattı Güzergahına isabet eden taşınmazların
Gaziantep ili, Şehitkamil ilçesi, Örnekköy Mahallesi 210 ada
7 parsel numaralı taşınmaz üzerinde müvekkil kurum lehine O m2 mülkiyet 961,22 m2 alanda irtifak hakkı
İli: Gaziantep İlçesi: Şehitkamil o Mahalle (köy): Örnekköy
Ada/Parsel: 210/7 Alan (m2): (o 9.233,70 Vasfı: Tarla
Direk yer(m2) 0 Daimi irtifak alanı (m2) : 961,22
Sayfa 1
Yargitay 18.Hukuk Dairesi 2005/1210Esas ve2005/1082 karar sayılı kararanda
110/5 Parselin Tarla Değeri o — Alan (m2) X Im2 değeri (TL)
— 9.233,70 Xx 311,85 TL
— 2.879.529,35 TL
dava konusu arazide “535 değer kaybı olacağı görüş ve kanaatindeyiz.
- İrtifak kurulan alan(m2) 961,22
DeğerAzalışı-————— X0,35X100 — 3,643469032
Arazin İrtifak Sonraki Değ- İrtifak öncesi toplam değer X Değer azalış oranı
Arazin İrtifak Sonraki Değ- 2.879.529,35 TL X 96,36
Arazin İrtifak Sonraki Değ- 2.774.614,59 TL
ii Direk yeri(m2) lann) o Heyetimizin takdiri (TL)
210/7 923370 | o» j 96 | | 104.914,76 TL
TOPLAM BEDEL(TL)< 0,00 TL 104.914,76 TL 104.914,76 TL
Sayfa 6"""

# 10. madde: metin katmanlı, hisseli taşınmaz, davalı payı ve acele mahsubu
R10 = """12. ASLİYE HUKUK MAHKEMESİ 2026 / 150 E.
1
12. ASLİYE HUKUK MAHKEMESİ’NE
GAZİANTEP
ESAS NO
2026/150 Esas
DAVA
Kamulaştırma (Bedel Tespiti Ve Tescil)
TAŞINMAZ
ÖRNEKKÖY MAH. 210 ada 7 parsel
Gaziantep 10.Asliye Hukuk Mahkemesinin 2022/91 D.İş esas ve 2022/91 Karar sayılı dosyası
İli: Gaziantep İlçesi: Şehitkamil Mahalle: Örnekköy
Ada/Parsel: 210/7 Alan m²: 9.233,70 m² Niteliği: Tarla
İrtifak kurulmak istenen alan : 961,22 m²
Taşınmazın zemin m² birim fiyatı: 1.762,89 TL/m² ~ 1.765,00 TL/m²
9.233,70 m² x 1.765,00 TL/m² = 16.297.480,50 TL
TAŞINMAZIN TOPLAM BEDELİ
Zemin bedeli + Muhdesat bedeli
16.297.480,50 TL + 892.806,45 TL = 17.190.286,95 TL
olan 961,22 m² irtifak alanının, dava konusu arazide % 45 değer kaybı olacağı görüş ve kanaatindeyiz.
( 961,22 m² x 0,45 x 100) / 9.233,70 m² = 4,68
Değer Azalışı % = 100,00 – 4,68 = % 95,32
İrtifak önceki değeri = 17.190.286,95 TL
İrtifak sonraki değeri 17.190.286,95 TL x 0,9532 = 16.385.781,52 TL
FARK (İrtifak Bedeli) =
804.505,43 TL
Parsel Top.Alan(m2) İrt.Kurulan Alan(m2) Direk yeri (m2) Heyetimizin takdiri (TL)
210/7 9.233,70 961,22 - 804.505,43 TL
7-SONUÇ VE KANAAT
Dava konusu taşınmaz için, davalılar hissesine düşen kamulaştırma bedeli 301.689,54 TL olarak,
acele kamulaştırma bedeli düşüldükten sonra davalılara ödenecek bedel 262.346,50 TL olarak
Davalı hisseleri toplamı
6/16 dır.
DAVALILARA ÖDENMESİ GEREKEN FARK BEDELİ
301.689,54 TL - 39.343,04 TL = 262.346,50 TL"""

MUHTIRA = """T.C.
GAZİANTEP
12. ASLİYE HUKUK MAHKEMESİ
MUHTIRA
ESAS NO
: 2026/150 Esas
KONU
: Kamulaştırma bedelinin depo edilmesi hk.
kamulaştırma bedeli olarak tespit edilen 262.346,50 TL'lik tutarın 3'er aylık vadeli hesaba depo edilmesi
ve buna dair makbuzun dosyaya sunulması için 2942 sayılı kanunun 10 md. Uyarınca tarafınıza 15
GUNLUK SÜRE verildiği hususu IHTAR OLUNUR. 17.08.2026"""

SATIR = {"ada": "210", "parsel": "7", "tapu_alani": 9233.70, "talep_mulkiyet": 0, "talep_irtifak": 961.22,
         "acele_mahkeme": "10.ASHM", "acele_esas": "2022/91 D.İŞ", "acele_toplam": 104914.76,
         "md10_mahkeme": "12. ASHM", "md10_esas": "2026/150"}


def _kontrol(metin, madde, yazi=None):
    ayar = ayar_yukle()
    r = rapor_ayristir(metin, "rapor.pdf", ayar)
    s = DosyaSonucu(dava_turu=madde, esas_no=r.get("esas_no") or "", mahkeme=r.get("mahkeme") or "",
                    ada=r.get("ada") or "", parsel=r.get("parsel") or "", mahalle=r.get("mahalle") or "")
    s.fen = s.bedel = r
    satir = dict(SATIR)
    if yazi:
        satir.update(yazi_tutar=yazi.get("tutar"), yazi_sure_gun=yazi.get("sure_gun"),
                     yazi_tarih=yazi.get("tarih"), yazi_vadeli=yazi.get("vadeli"))
    dosyayi_kontrol_et(s, satir, ayar)
    return r, s


def test_27_madde_taranmis_rapor():
    r, s = _kontrol(R27, "acele")
    assert r.get("esas_no") == "2022/91"            # Yargıtay atfı değil, başlıktaki dosya no
    assert r.get("mahalle") == "Örnekköy"            # proje adındaki "Uğurca Köyü" değil
    assert (r.get("tapu_alani"), r.get("irtifak_alani"), r.get("mulkiyet_alani")) == (9233.70, 961.22, 0.0)
    assert r.get("parsel_degeri") == 2879529.35 and r.get("irtifak_orani") == 35.0
    assert r.get("irtifak_bedeli") == 104914.76
    assert s.durum == UYGUN, [(k.kod, k.sonuc, k.aciklama) for k in s.kontroller]
    assert s.hesap["odenecek"] == 104914.76


def test_10_madde_hisseli_rapor_ve_muhtira():
    yazi = odeme_yazisi_ayristir(MUHTIRA, ayar_yukle())
    assert yazi["tutar"] == 262346.50 and yazi["sure_gun"] == 15 and yazi["tarih"] == "17.08.2026" and yazi["vadeli"]
    r, s = _kontrol(R10, "md10", yazi)
    assert r.dava_turu == "md10" and r.get("esas_no") == "2026/150"
    assert r.get("parsel_degeri") == 17190286.95 and r.get("irtifak_orani") == 45.0
    assert r.get("davali_pay") == 6 / 16 and r.get("fark_bedel") == 262346.50
    assert s.durum == UYGUN, [(k.kod, k.sonuc, k.aciklama) for k in s.kontroller]
    assert s.hesap["odenecek"] == 262346.50          # mahkemenin istediği tutar, kuruşu kuruşuna
    kodlar = {k.kod for k in s.kontroller}
    assert {"K8", "K11", "K12", "K13", "K14"} <= kodlar


def test_10_madde_yanlis_mahsup_yakalanir():
    r, s = _kontrol(R10.replace("39.343,04 TL = 262.346,50", "49.343,04 TL = 252.346,50")
                    .replace("ödenecek bedel 262.346,50", "ödenecek bedel 252.346,50"), "md10")
    sonuc = {k.kod: k.sonuc for k in s.kontroller}
    assert sonuc["K11"] != UYGUN and sonuc["K12"] != UYGUN


def test_toplu_pdf_sayfa_ayirma():
    sayfalar = [
        "10 ASLİYE HUKUK MAHKEMESİ HAKİMLİĞİNE GAZİANTEP (BİLİRKİŞİ HEYET RAPORU) Dosya No 2022/91 ... Sayfa 1",
        "devam eden metin ... Sayfa 2",
        "tablo ve hesap ... Sayfa 3",
        "12. ASLİYE HUKUK MAHKEMESİ'NE GAZİANTEP ESAS NO 2026/150 Esas DAVACI ...",
        "Sayın Mahkemeniz tarafından istenmektedir ...",
        "12. ASLİYE HUKUK MAHKEMESİ 2026 / 150 E. 3 hesaplar",
        "T.C. GAZİANTEP 12. ASLİYE HUKUK MAHKEMESİ MUHTIRA ESAS NO : 2026/150",
        "10 ASLİYE HUKUK MAHKEMESİ HAKİMLİĞİNE GAZİANTEP (BİLİRKİŞİ HEYET RAPORU) Dosya No 2022/92 ... Sayfa 1",
        "son sayfa Sayfa 2",
    ]
    assert belge_baslangiclari(sayfalar) == [0, 3, 6, 7]
