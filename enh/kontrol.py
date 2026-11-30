"""Raporları ana listeyle karşılaştırır ve bedel hesaplarını kontrol eder (K1-K10)."""
from __future__ import annotations

import statistics
from collections import defaultdict
from dataclasses import dataclass, field


from .ayristirici import RaporBilgisi, esas_sade, mahkeme_kod, sayi_coz, tr_kucuk

UYGUN, UYARI, UYGUN_DEGIL, EKSIK = "UYGUN", "UYARI", "UYGUN DEĞİL", "EKSİK"
SIRA = {UYGUN: 0, UYARI: 1, EKSIK: 2, UYGUN_DEGIL: 3}


@dataclass
class Kontrol:
    kod: str
    ad: str
    sonuc: str
    beklenen: object = None
    bulunan: object = None
    aciklama: str = ""


@dataclass
class DosyaSonucu:
    dava_turu: str
    esas_no: str
    mahkeme: str
    ada: str
    parsel: str
    mahalle: str
    fen: RaporBilgisi | None = None
    bedel: RaporBilgisi | None = None
    satir_no: int | None = None  # tablodaki Excel satır numarası
    id_no: str = ""
    klasor: str = ""
    belgeler: dict = field(default_factory=dict)
    atlama: str = ""  # doluysa işlenmedi, nedeni
    kontroller: list[Kontrol] = field(default_factory=list)
    hesap: dict = field(default_factory=dict)

    @property
    def durum(self) -> str:
        if not self.kontroller:
            return EKSIK
        return max((k.sonuc for k in self.kontroller), key=lambda s: SIRA[s])


def _alan_kontrol(kod, ad, talep, bulunan, uyari_esik, kesin_esik=None) -> Kontrol:
    if talep is None or bulunan is None:
        return Kontrol(kod, ad, UYARI, talep, bulunan, "Değer okunamadı, elle kontrol edin")
    fark = round(bulunan - talep, 2)
    if abs(fark) <= (kesin_esik if kesin_esik is not None else 0.0001):
        return Kontrol(kod, ad, UYGUN, talep, bulunan)
    if abs(fark) <= uyari_esik:
        return Kontrol(kod, ad, UYARI, talep, bulunan, f"Fark {fark:+.2f} m²")
    return Kontrol(kod, ad, UYGUN_DEGIL, talep, bulunan, f"Fark {fark:+.2f} m²")


def _bedel_kontrol(kod, ad, hesaplanan, rapordaki, tol) -> Kontrol:
    if hesaplanan is None or rapordaki is None:
        return Kontrol(kod, ad, UYARI, hesaplanan, rapordaki, "Değer okunamadı, elle kontrol edin")
    fark = round(rapordaki - hesaplanan, 2)
    if abs(fark) <= tol:
        return Kontrol(kod, ad, UYGUN, round(hesaplanan, 2), rapordaki)
    return Kontrol(kod, ad, UYGUN_DEGIL, round(hesaplanan, 2), rapordaki, f"Rapordaki tutar {fark:+,.2f} TL farklı")


def dosyayi_kontrol_et(s: DosyaSonucu, satir: dict, ayar: dict) -> None:
    """s: rapordan okunanlar; satir: tablodaki ilgili parsel (iç adlarla) + ödeme yazısı bilgileri."""
    t = ayar.get("toleranslar") or {}
    k = s.kontroller
    on = "md10" if s.dava_turu == "md10" else "acele"

    # K1 parsel: klasör ID ile eşleşen satırın ada/parseli raporla aynı mı
    beklenen = f"{satir.get('ada')}/{satir.get('parsel')}"
    if not (s.ada and s.parsel):
        k.append(Kontrol("K1", "Ada / parsel", UYARI, beklenen, None, "Raporda ada/parsel okunamadı, elle kontrol edin"))
    elif (s.ada, s.parsel) != (satir.get("ada"), satir.get("parsel")):
        k.append(Kontrol("K1", "Ada / parsel", UYGUN_DEGIL, beklenen, f"{s.ada}/{s.parsel}", "Rapor başka bir parsele ait"))
    else:
        k.append(Kontrol("K1", "Ada / parsel", UYGUN, beklenen, f"{s.ada}/{s.parsel}"))

    # K2 mahkeme / esas no
    beklenen_esas = esas_sade(satir.get(f"{on}_esas"))
    beklenen_mah = satir.get(f"{on}_mahkeme") or ""
    if not beklenen_esas:
        k.append(Kontrol("K2", "Mahkeme / esas no", UYARI, None, f"{s.mahkeme} {s.esas_no}", "Tabloda esas no boş"))
    elif s.esas_no == beklenen_esas and (not s.mahkeme or not beklenen_mah or mahkeme_kod(s.mahkeme) == mahkeme_kod(beklenen_mah)):
        k.append(Kontrol("K2", "Mahkeme / esas no", UYGUN, f"{beklenen_mah} {beklenen_esas}", f"{s.mahkeme} {s.esas_no}"))
    else:
        k.append(Kontrol("K2", "Mahkeme / esas no", UYARI if s.esas_no == beklenen_esas else UYGUN_DEGIL,
                         f"{beklenen_mah} {beklenen_esas}", f"{s.mahkeme} {s.esas_no}",
                         "Esas no veya mahkeme tablodakinden farklı"))

    if s.fen is None:
        k.append(Kontrol("K3", "Fen raporu", EKSIK, aciklama="Bu dosya için fen bilirkişi raporu bulunamadı"))
    else:
        f = s.fen
        talep_tapu = sayi_coz(satir["tapu_alani"])
        if f.get("tapu_alani") is not None:
            k.append(_alan_kontrol("K3", "Tapu alanı", talep_tapu, f.get("tapu_alani"), t.get("tapu_alani_m2", 0.01), t.get("tapu_alani_m2", 0.01)))
        for kod, ad, alan, talep_sut in (("K4", "Mülkiyet alanı", "mulkiyet_alani", "talep_mulkiyet"),
                                         ("K5", "İrtifak alanı", "irtifak_alani", "talep_irtifak")):
            talep = sayi_coz(satir[talep_sut]) or 0.0
            bulunan = f.get(alan)
            if bulunan is None and talep == 0:
                bulunan = 0.0  # talep yoksa raporda da olmaması normal
            k.append(_alan_kontrol(kod, ad, talep, bulunan, t.get("alan_uyari_m2", 0.5)))

    if s.bedel is None:
        k.append(Kontrol("K7", "Bedel raporu", EKSIK, aciklama="Bu dosya için bedel tespit raporu bulunamadı"))
        return

    b = s.bedel
    tol = float(t.get("bedel_tl", 1.0))
    # K6 raporlar arası alan tutarlılığı (bedel raporu alanları yazmışsa)
    for alan, ad in (("mulkiyet_alani", "mülkiyet"), ("irtifak_alani", "irtifak")):
        if s.fen and s.fen is not b and b.get(alan) is not None and s.fen.get(alan) is not None:
            if abs(b.get(alan) - s.fen.get(alan)) > t.get("raporlar_arasi_alan_m2", 0.01):
                k.append(Kontrol("K6", f"Raporlar arası {ad} alanı", UYGUN_DEGIL, s.fen.get(alan), b.get(alan),
                                 "Bedel raporu fen raporundan farklı alan kullanmış"))
            else:
                k.append(Kontrol("K6", f"Raporlar arası {ad} alanı", UYGUN, s.fen.get(alan), b.get(alan)))

    m_alan = b.get("mulkiyet_alani", s.fen.get("mulkiyet_alani") if s.fen else None)
    i_alan = b.get("irtifak_alani", s.fen.get("irtifak_alani") if s.fen else None)
    tapu = b.get("tapu_alani") or sayi_coz(satir.get("tapu_alani"))
    parsel_degeri = b.get("parsel_degeri")
    # Gerçek raporlar: irtifak bedeli = parsel değeri x (irtifak alanı / tapu alanı) x değer kaybı oranı.
    # Parsel değeri ağaç/muhdesat bedelini de içerir; birim değer = parsel değeri / tapu alanı.
    birim = round(parsel_degeri / tapu, 4) if parsel_degeri and tapu else b.get("birim_deger")
    oran = b.get("irtifak_orani")
    if (oran is None or not 0 < oran <= 100) and b.get("irtifak_bedeli") and i_alan and birim:
        # OCR '%' işaretini sıklıkla '9' / '5' okur (%35 -> 535). Oranı rapordaki bedelden geri hesapla.
        tahmin = round(b.get("irtifak_bedeli") / (i_alan * birim) * 100, 2)
        k.append(Kontrol("K8", "İrtifak oranı okunması", UYARI, tahmin, oran,
                         f"Oran okunamadı; rapordaki bedelden %{tahmin:g} hesaplandı, raporla karşılaştırın"))
        oran = tahmin
    oran_k = oran / 100 if oran is not None else None

    m_hes = m_alan * birim if None not in (m_alan, birim) else None
    i_hes = None
    if None not in (i_alan, oran_k):
        if parsel_degeri and tapu:
            i_hes = parsel_degeri * i_alan / tapu * oran_k
            # Bilirkişiler değer azalış yüzdesini çoğu zaman 2 haneye yuvarlar (%4,68): o hesap da kabul
            yuvarli = parsel_degeri * round(i_alan * oran_k * 100 / tapu, 2) / 100
            if b.get("irtifak_bedeli") is not None and abs(b.get("irtifak_bedeli") - yuvarli) <= tol < abs(b.get("irtifak_bedeli") - i_hes):
                i_hes = yuvarli
        elif birim is not None:
            i_hes = i_alan * birim * oran_k
    if (m_alan or 0) > 0 or b.get("mulkiyet_bedeli"):
        k.append(_bedel_kontrol("K7", "Mülkiyet bedeli", m_hes, b.get("mulkiyet_bedeli"), tol))
    if (i_alan or 0) > 0 or b.get("irtifak_bedeli"):
        k.append(_bedel_kontrol("K8", "İrtifak bedeli", i_hes, b.get("irtifak_bedeli"), tol))

    muh = 0.0 if parsel_degeri else (b.get("muhdesat_bedeli") or 0.0)
    toplam_hes = (b.get("mulkiyet_bedeli") or 0.0) + (b.get("irtifak_bedeli") or 0.0) + muh
    if b.get("toplam_bedel") is not None:
        k.append(_bedel_kontrol("K9", "Toplam bedel", toplam_hes, b.get("toplam_bedel"), tol))
    toplam = b.get("toplam_bedel") if b.get("toplam_bedel") is not None else toplam_hes

    mahsup = 0.0
    pay = None
    if on == "md10":
        acele_toplam = sayi_coz(satir.get("acele_toplam"))
        davali_bedel = b.get("davali_bedel")
        hak = toplam  # davalılara düşen bedel (hisseli taşınmazda yalnız davalıların payı)
        if davali_bedel is not None and toplam:
            pay = b.get("davali_pay") or round(davali_bedel / toplam, 6)
            hak = davali_bedel
            beklenen = toplam * pay
            k.append(_bedel_kontrol("K13", f"Davalılar payına düşen bedel (pay {b.get('davali_pay_yazi') or f'{pay:.4f}'})",
                                    beklenen, davali_bedel, tol))
        if acele_toplam is None:
            k.append(Kontrol("K11", "Mahsup (acele yatırılan)", UYARI, aciklama="Tabloda acele davasının toplam bedeli boş"))
            mahsup = b.get("mahsup_tutari") or 0.0
        else:
            mahsup = round(acele_toplam * (pay or 1.0), 2)
            acik = f"Acele toplamı {acele_toplam:,.2f} TL x davalı payı" if pay and pay < 0.9999 else ""
            if b.get("mahsup_tutari") is not None and abs(b.get("mahsup_tutari") - mahsup) > tol:
                k.append(Kontrol("K11", "Mahsup (acele yatırılan)", UYGUN_DEGIL, mahsup, b.get("mahsup_tutari"),
                                 "Raporda düşülen acele bedeli sizin yatırdığınızdan farklı" + (f" ({acik})" if acik else "")))
            else:
                k.append(Kontrol("K11", "Mahsup (acele yatırılan)", UYGUN, mahsup, b.get("mahsup_tutari", mahsup), acik))
        fark_hes = round(hak - mahsup, 2)
        if b.get("fark_bedel") is not None:
            k.append(_bedel_kontrol("K12", "Fark bedel (davalılara ödenecek)", fark_hes, b.get("fark_bedel"), tol))
        if fark_hes <= 0:
            k.append(Kontrol("K12", "Fark bedel", UYARI, fark_hes, None, "Ek ödeme yok / iade değerlendirin"))
        toplam_for_odeme = hak
    else:
        toplam_for_odeme = toplam

    odenecek = max(round(toplam_for_odeme - mahsup, 2), 0.0)
    # Kuruş farkları (hisse yuvarlaması): mahkemenin istediği / raporun yazdığı tutar ödenir
    if on == "md10" and b.get("fark_bedel") is not None and abs(b.get("fark_bedel") - odenecek) <= tol:
        odenecek = b.get("fark_bedel")
    # K14 mahkemenin ödeme yazısı / muhtırasındaki tutar ile karşılaştır
    yazi = satir.get("yazi_tutar")
    if yazi is not None:
        ek = []
        if satir.get("yazi_tarih"):
            ek.append(f"yazı tarihi {satir.get('yazi_tarih')}")
        if satir.get("yazi_sure_gun"):
            ek.append(f"{satir.get('yazi_sure_gun')} günlük süre (tebliğden itibaren)")
        if satir.get("yazi_vadeli"):
            ek.append("vadeli hesaba depo istenmiş")
        if abs(yazi - odenecek) <= tol:
            k.append(Kontrol("K14", "Ödeme yazısındaki tutar", UYGUN, odenecek, yazi, "; ".join(ek)))
            odenecek = yazi
        else:
            k.append(Kontrol("K14", "Ödeme yazısındaki tutar", UYGUN_DEGIL, odenecek, yazi,
                             "Mahkemenin istediği tutar hesaplanan tutardan farklı"))

    s.hesap = {
        "mulkiyet_alani": m_alan, "irtifak_alani": i_alan, "birim_deger": birim, "irtifak_orani": oran,
        "mulkiyet_bedeli": b.get("mulkiyet_bedeli"), "irtifak_bedeli": b.get("irtifak_bedeli"),
        "muhdesat_bedeli": muh or None, "toplam_bedel": toplam, "parsel_degeri": parsel_degeri, "davali_pay": pay, "mahsup": mahsup, "odenecek": odenecek,
        "banka": satir.get("yazi_banka"), "hesap_no": satir.get("yazi_iban"),
        "mahkeme": beklenen_mah or s.mahkeme, "esas_no": satir.get(f"{on}_esas") or s.esas_no,
    }


def makul_aralik_kontrolu(sonuclar: list[DosyaSonucu], ayar: dict) -> None:
    """K10: aynı mahalledeki birim değer ve irtifak oranlarını ortancayla kıyaslar (en az 3 rapor)."""
    esik = float((ayar.get("toleranslar") or {}).get("makul_sapma_orani", 0.30))
    gruplar = defaultdict(list)
    for s in sonuclar:
        if s.hesap.get("birim_deger"):
            gruplar[tr_kucuk(s.mahalle)].append(s)
    for liste in gruplar.values():
        if len(liste) < 3:
            continue
        for alan, ad in (("birim_deger", "m² birim değer"), ("irtifak_orani", "irtifak oranı")):
            degerler = [s.hesap[alan] for s in liste if s.hesap.get(alan)]
            if len(degerler) < 3:
                continue
            ortanca = statistics.median(degerler)
            for s in liste:
                v = s.hesap.get(alan)
                if v and ortanca and abs(v - ortanca) / ortanca > esik:
                    s.kontroller.append(Kontrol("K10", f"Makul aralık ({ad})", UYARI, f"ortanca {ortanca:,.2f}", v,
                                                f"Mahalle ortancasından %{abs(v - ortanca) / ortanca * 100:.0f} sapma"))
