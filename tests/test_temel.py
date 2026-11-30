"""Temel birim testleri:  python -m pytest tests"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from enh.ayristirici import esas_sade, mahkeme_sade, ocr_duzelt, rapor_ayristir, sayi_coz
from enh.islem import ayar_yukle


def test_sayi_coz():
    assert sayi_coz("12.450,50") == 12450.5
    assert sayi_coz("64,00") == 64.0
    assert sayi_coz("1.820") == 1820.0
    assert sayi_coz("231.522.50") == 231522.5
    assert sayi_coz("12 450,50") == 12450.5
    assert sayi_coz("abc") is None


def test_esas_ve_mahkeme():
    assert esas_sade("2026 / 0145 E.") == "2026/145"
    assert mahkeme_sade("T.C. EREĞLI 1. ASLİYE HUKUK MAHKEMESİ") == mahkeme_sade("Ereğli 1. Asliye Hukuk Mahkemesi")


def test_ocr_duzelt():
    assert "TL/m² = 21.760" in ocr_duzelt("340,00 TL/m? - 21.760,00 TL")


def test_bedel_raporu_ayristir():
    metin = """T.C. EREĞLİ 2. ASLİYE HUKUK MAHKEMESİ
    Dosya No: 2027/12 Esas
    BEDEL TESPİT BİLİRKİŞİ RAPORU
    2942 sayılı Kanunun 10. maddesi gereğince bedel tespiti ve tescil davası.
    Konya İli, Ereğli İlçesi, Akçaşehir Mahallesi 112 ada 50 parsel
    m² birim değeri: 340,00 TL/m²
    İrtifak hakkı değer düşüklüğü oranı: %40
    Mülkiyet bedeli: 64,00 m² x 340,00 TL/m² = 21.760,00 TL
    İrtifak hakkı bedeli: 1.200,00 m² x 340,00 TL/m² x %40 = 163.200,00 TL
    Toplam kamulaştırma bedeli: 184.960,00 TL
    Acele kamulaştırma dosyasında depo edilen bedel: 150.000,00 TL
    Ödenecek fark bedel: 34.960,00 TL"""
    r = rapor_ayristir(metin, "x.pdf", ayar_yukle())
    assert (r.rapor_turu, r.dava_turu) == ("bedel", "md10")
    assert r.get("esas_no") == "2027/12" and (r.get("ada"), r.get("parsel")) == ("112", "50")
    assert r.get("birim_deger") == 340 and r.get("irtifak_orani") == 40
    assert r.get("mulkiyet_bedeli") == 21760 and r.get("irtifak_bedeli") == 163200
    assert r.get("toplam_bedel") == 184960 and r.get("mahsup_tutari") == 150000 and r.get("fark_bedel") == 34960


def test_mahkeme_kod():
    from enh.ayristirici import mahkeme_kod
    assert mahkeme_kod("10.ASHM") == mahkeme_kod("T.C. EREĞLİ 10. ASLİYE HUKUK MAHKEMESİ") == "10-ashm"
    assert mahkeme_kod("12. ASHM") != mahkeme_kod("10.ASHM")


def test_yazi():
    from enh.klasor import odeme_yazisi_ayristir
    y = odeme_yazisi_ayristir("Tespit edilen 104.907,55 TL bedelin mahkememiz adına Vakıflar Bankası Ereğli Şubesi "
                              "nezdindeki TR12 0001 5001 5800 7300 0000 01 IBAN numaralı hesaba yatırılması", ayar_yukle())
    assert y == {"iban": "TR120001500158007300000001", "banka": "Vakıflar Bankası Ereğli Şubesi", "tutar": 104907.55}


def test_karar_hukum_ve_faiz():
    import datetime as dt
    from enh.karar import karar_ayristir, kanuni_faiz
    metin = ("ESAS NO: 2026/144 KARAR NO: 2026/388 DAVA TARİHİ: 29/04/2026 KARAR TARİHİ: 15/10/2026 "
             "HÜKÜM: 1- Taşınmazın bedelinin 184.960,00 TL olarak tespitine, depo edilen 150.000,00 TL mahsubu ile "
             "bakiye 34.960,00 TL nin dava tarihinden 4 ay sonra işleyecek kanuni faizi ile birlikte davalıya ödenmesine, "
             "2- Taşınmazın davacı idare adına tesciline, "
             "3- 30.000,00 TL vekalet ücretinin davacıdan alınarak davalıya verilmesine, "
             "4- Davacının yaptığı yargılama giderlerinin davacı üzerinde bırakılmasına, "
             "5- 5.000,00 TL veya 4.000,00 TL bilirkişi ücretinin davacı tarafından mahkeme veznesine yatırılmasına,")
    kb = karar_ayristir(metin, ayar_yukle(), None, dt.date(2026, 12, 1))
    assert kb.karar_no == "2026/388" and kb.tespit_bedeli == 184960 and kb.fark_bedel == 34960
    k = {x.tur: x for x in kb.kalemler}
    assert k["faiz"].tutar == 2160.82 and k["vekalet"].tutar == 30000 and k["vekalet"].odeme_mi
    gider4 = [x for x in kb.kalemler if x.fikra_no == "4"][0]
    assert not k["tescil"].odeme_mi and gider4.tur == "gider" and not gider4.odeme_mi
    assert [x for x in kb.kalemler if x.secenekli][0].fikra_no == "5"
    # oran değişimini kapsayan dilimli faiz: %9 -> %24 (01.06.2024)
    f, dil = kanuni_faiz(100000, dt.date(2024, 5, 1), dt.date(2024, 7, 1),
                         [(dt.date(2006, 1, 1), 9), (dt.date(2024, 6, 1), 24)])
    assert len(dil) == 2 and f == round(100000 * .09 * 31 / 365 + 100000 * .24 * 30 / 365, 2)
