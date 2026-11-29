"""Raporları ana listeyle karşılaştırır ve bedel hesaplarını kontrol eder (K1-K10)."""
from __future__ import annotations

import statistics
from collections import defaultdict
from dataclasses import dataclass, field

import pandas as pd

from .ayristirici import RaporBilgisi, esas_sade, mahkeme_sade, sayi_coz, tr_kucuk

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
    satir_no: int | None = None  # ana listedeki satır (0 tabanlı)
    kontroller: list[Kontrol] = field(default_factory=list)
    hesap: dict = field(default_factory=dict)

    @property
    def durum(self) -> str:
        if not self.kontroller:
            return EKSIK
        return max((k.sonuc for k in self.kontroller), key=lambda s: SIRA[s])


def liste_oku(yol, ayar: dict) -> pd.DataFrame:
    """Ana listeyi okur, sütunları iç adlara çevirir. Eksik sütunlar boş eklenir."""
    df = pd.read_excel(yol, dtype=object)
    df.columns = [str(c).strip() for c in df.columns]
    harita = {v: k for k, v in (ayar.get("sutunlar") or {}).items()}
    eksik = [v for k, v in ayar["sutunlar"].items() if v not in df.columns and k != "durum"]
    df = df.rename(columns=harita)
    for k in ayar["sutunlar"]:
        if k not in df.columns:
            df[k] = None
    df.attrs["eksik_sutunlar"] = eksik
    for k in ("ada", "parsel"):
        df[k] = df[k].map(lambda v: "" if pd.isna(v) else str(int(float(v))) if str(v).replace(".", "").isdigit() else str(v).strip())
    return df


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


def _satir_bul(df: pd.DataFrame, s: DosyaSonucu) -> tuple[int | None, str]:
    """Önce esas no, sonra ada/parsel (+mahalle) ile eşleştirir."""
    esas_sutun = "acele_esas" if s.dava_turu == "acele" else "md10_esas" if s.dava_turu == "md10" else None
    adaylar = df[(df["ada"] == s.ada) & (df["parsel"] == s.parsel)] if s.ada and s.parsel else df.iloc[0:0]
    if len(adaylar) > 1 and s.mahalle:
        m = adaylar[adaylar["mahalle"].map(lambda v: tr_kucuk(str(v or ""))) == tr_kucuk(s.mahalle)]
        if len(m):
            adaylar = m
    if len(adaylar) > 1 and esas_sutun and s.esas_no:
        m = adaylar[adaylar[esas_sutun].map(esas_sade) == s.esas_no]
        if len(m):
            adaylar = m
    if len(adaylar) == 1:
        return int(adaylar.index[0]), ""
    if len(adaylar) > 1:
        return int(adaylar.index[0]), "Listede birden fazla eşleşen satır var, ilki alındı"
    # ada/parsel okunamadıysa esas no ile dene
    if s.esas_no:
        for sut in ("acele_esas", "md10_esas"):
            m = df[df[sut].map(esas_sade) == s.esas_no]
            if len(m) == 1:
                return int(m.index[0]), "Parsel rapordan okunamadı, esas no ile eşleştirildi"
    return None, "Parsel ana listede bulunamadı"


def raporlari_grupla(raporlar: list[RaporBilgisi]) -> list[DosyaSonucu]:
    gruplar: dict[tuple, DosyaSonucu] = {}
    for r in raporlar:
        anahtar = (r.get("esas_no") or "", r.get("ada") or "", r.get("parsel") or "")
        if not any(anahtar):
            anahtar = ("?", r.dosya, "")
        s = gruplar.get(anahtar)
        if s is None:
            s = gruplar[anahtar] = DosyaSonucu(
                dava_turu=r.dava_turu, esas_no=anahtar[0], mahkeme=r.get("mahkeme") or "",
                ada=anahtar[1], parsel=anahtar[2], mahalle=r.get("mahalle") or "",
            )
        if s.dava_turu == "bilinmiyor":
            s.dava_turu = r.dava_turu
        s.mahkeme = s.mahkeme or r.get("mahkeme") or ""
        s.mahalle = s.mahalle or r.get("mahalle") or ""
        if r.rapor_turu == "fen":
            s.fen = r
        elif r.rapor_turu == "bedel":
            s.bedel = r
        elif s.fen is None:
            s.fen = r
        else:
            s.bedel = r
    return list(gruplar.values())


def dosyayi_kontrol_et(s: DosyaSonucu, df: pd.DataFrame, ayar: dict) -> None:
    t = ayar.get("toleranslar") or {}
    k = s.kontroller

    idx, not_ = _satir_bul(df, s)
    s.satir_no = idx
    if idx is None:
        k.append(Kontrol("K1", "Parsel eşleşmesi", UYGUN_DEGIL, None, f"{s.mahalle} {s.ada}/{s.parsel}", not_))
        return
    satir = df.loc[idx]
    k.append(Kontrol("K1", "Parsel eşleşmesi", UYARI if not_ else UYGUN, f"{satir['ada']}/{satir['parsel']}", f"{s.ada}/{s.parsel}", not_))

    # Dava türü rapordan anlaşılamadıysa esas no'dan çıkar
    if s.dava_turu == "bilinmiyor":
        if s.esas_no and esas_sade(satir["md10_esas"]) == s.esas_no:
            s.dava_turu = "md10"
        elif s.esas_no and esas_sade(satir["acele_esas"]) == s.esas_no:
            s.dava_turu = "acele"
    on = "md10" if s.dava_turu == "md10" else "acele"

    # K2 dosya eşleşmesi
    beklenen_esas = esas_sade(satir[f"{on}_esas"])
    beklenen_mah = satir[f"{on}_mahkeme"]
    if s.esas_no == beklenen_esas and (not s.mahkeme or mahkeme_sade(s.mahkeme) == mahkeme_sade(beklenen_mah)):
        k.append(Kontrol("K2", "Mahkeme / esas no", UYGUN, f"{beklenen_mah} {beklenen_esas}", f"{s.mahkeme} {s.esas_no}"))
    else:
        k.append(Kontrol("K2", "Mahkeme / esas no", UYARI if s.esas_no == beklenen_esas else UYGUN_DEGIL,
                         f"{beklenen_mah} {beklenen_esas}", f"{s.mahkeme} {s.esas_no}",
                         "Esas no veya mahkeme adı listedekinden farklı"))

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
        if s.fen and b.get(alan) is not None and s.fen.get(alan) is not None:
            if abs(b.get(alan) - s.fen.get(alan)) > t.get("raporlar_arasi_alan_m2", 0.01):
                k.append(Kontrol("K6", f"Raporlar arası {ad} alanı", UYGUN_DEGIL, s.fen.get(alan), b.get(alan),
                                 "Bedel raporu fen raporundan farklı alan kullanmış"))
            else:
                k.append(Kontrol("K6", f"Raporlar arası {ad} alanı", UYGUN, s.fen.get(alan), b.get(alan)))

    m_alan = b.get("mulkiyet_alani", s.fen.get("mulkiyet_alani") if s.fen else None)
    i_alan = b.get("irtifak_alani", s.fen.get("irtifak_alani") if s.fen else None)
    birim = b.get("birim_deger")
    oran = b.get("irtifak_orani")
    if (oran is None or not 0 < oran <= 100) and b.get("irtifak_bedeli") and i_alan and birim:
        # OCR '%' işaretini sıklıkla '9' / '96' okur (%40 -> 940). Oranı rapordaki bedelden geri hesapla.
        tahmin = round(b.get("irtifak_bedeli") / (i_alan * birim) * 100, 2)
        k.append(Kontrol("K8", "İrtifak oranı okunması", UYARI, tahmin, oran,
                         f"Oran okunamadı; rapordaki bedelden %{tahmin:g} hesaplandı, raporla karşılaştırın"))
        oran = tahmin
    oran_k = oran / 100 if oran is not None else None

    m_hes = m_alan * birim if None not in (m_alan, birim) else None
    i_hes = i_alan * birim * oran_k if None not in (i_alan, birim, oran_k) else None
    if (m_alan or 0) > 0 or b.get("mulkiyet_bedeli"):
        k.append(_bedel_kontrol("K7", "Mülkiyet bedeli", m_hes, b.get("mulkiyet_bedeli"), tol))
    if (i_alan or 0) > 0 or b.get("irtifak_bedeli"):
        k.append(_bedel_kontrol("K8", "İrtifak bedeli", i_hes, b.get("irtifak_bedeli"), tol))

    muh = b.get("muhdesat_bedeli") or 0.0
    toplam_hes = (b.get("mulkiyet_bedeli") or 0.0) + (b.get("irtifak_bedeli") or 0.0) + muh
    k.append(_bedel_kontrol("K9", "Toplam bedel", toplam_hes, b.get("toplam_bedel"), tol))
    toplam = b.get("toplam_bedel") if b.get("toplam_bedel") is not None else toplam_hes

    mahsup = 0.0
    if on == "acele" and sayi_coz(satir["acele_yatirilan"]):
        k.append(Kontrol("K13", "Mükerrer ödeme", UYARI, None, sayi_coz(satir["acele_yatirilan"]),
                         "Listede bu parsel için acele bedeli zaten yatırılmış görünüyor"))
    if on == "md10":
        mahsup = sayi_coz(satir["acele_yatirilan"])
        if mahsup is None:
            k.append(Kontrol("K11", "Mahsup (acele yatırılan)", UYARI, aciklama="Listede acele davasında yatırılan bedel yok"))
            mahsup = 0.0
        elif b.get("mahsup_tutari") is not None and abs(b.get("mahsup_tutari") - mahsup) > tol:
            k.append(Kontrol("K11", "Mahsup (acele yatırılan)", UYGUN_DEGIL, mahsup, b.get("mahsup_tutari"),
                             "Raporda mahsup edilen tutar sizin yatırdığınızdan farklı"))
        else:
            k.append(Kontrol("K11", "Mahsup (acele yatırılan)", UYGUN, mahsup, b.get("mahsup_tutari", mahsup)))
        fark_hes = round(toplam - mahsup, 2)
        if b.get("fark_bedel") is not None:
            k.append(_bedel_kontrol("K12", "Fark bedel", fark_hes, b.get("fark_bedel"), tol))
        if fark_hes <= 0:
            k.append(Kontrol("K12", "Fark bedel", UYARI, fark_hes, None, "Ek ödeme yok / iade değerlendirin"))

    s.hesap = {
        "mulkiyet_alani": m_alan, "irtifak_alani": i_alan, "birim_deger": birim, "irtifak_orani": oran,
        "mulkiyet_bedeli": b.get("mulkiyet_bedeli"), "irtifak_bedeli": b.get("irtifak_bedeli"),
        "muhdesat_bedeli": muh, "toplam_bedel": toplam, "mahsup": mahsup,
        "odenecek": max(round(toplam - mahsup, 2), 0.0),
        "banka": satir[f"{on}_banka"], "hesap_no": satir[f"{on}_hesap"],
        "mahkeme": satir[f"{on}_mahkeme"] or s.mahkeme, "esas_no": beklenen_esas or s.esas_no,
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
