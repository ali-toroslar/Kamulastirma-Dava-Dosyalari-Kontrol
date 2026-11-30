"""10. madde gerekçeli kararının HÜKÜM kısmını okur ve yapılması istenenleri kalem kalem çıkarır.

Her hüküm fıkrası sınıflanır: kamulaştırma bedeli, kanuni faiz, karşı vekâlet ücreti, yargılama gideri,
harç, tescil (bilgi), diğer. Birden fazla tutar ve "veya / ya da / seçimlik" içeren fıkralar
"seçenekli" işaretlenir; hangisinin ödeneceğini kullanıcı seçer. Ödeme kalemlerinin yanında hüküm
fıkrasının kendi metni de verilir; program yorumu öneridir, son karar kullanıcınındır.
"""
from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field

from .ayristirici import SAYI, bosluk_sade, ocr_duzelt, sayi_coz, tr_kucuk

TUTAR = SAYI + r"\s*(?:tl|türk lirası|₺)"
TARIH = r"(\d{1,2})[./](\d{1,2})[./](\d{4})"


@dataclass
class Kalem:
    tur: str            # bedel | faiz | vekalet | gider | harc | tescil | diger
    tutar: float | None
    aciklama: str = ""
    odeme_mi: bool = True       # bizim (davacı idarenin) ödeyeceği bir kalem mi
    secenekli: bool = False
    fikra_no: str = ""
    fikra: str = ""             # hüküm fıkrasının metni (kullanıcı okusun diye)
    hesap: dict = field(default_factory=dict)


@dataclass
class KararBilgisi:
    karar_no: str = ""
    karar_tarihi: dt.date | None = None
    dava_tarihi: dt.date | None = None
    tespit_bedeli: float | None = None   # mahkemenin belirlediği toplam bedel
    fark_bedel: float | None = None      # acele mahsubundan sonra kalan
    kalemler: list[Kalem] = field(default_factory=list)
    hukum_bulundu: bool = False


TUR_ADI = {"bedel": "Kamulaştırma bedeli (fark)", "faiz": "Kanuni faiz", "vekalet": "Karşı vekâlet ücreti",
           "gider": "Yargılama gideri", "harc": "Harç", "tescil": "Tescil (bilgi)", "diger": "Diğer (okuyun)"}


def _tarih(s: str) -> dt.date | None:
    m = re.search(TARIH, s)
    if not m:
        return None
    try:
        return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def _etiketli_tarih(k: str, etiket: str) -> dt.date | None:
    m = re.search(etiket + r"\s*[:]?\s*" + TARIH, k)
    return _tarih(m.group(0)) if m else None


def tutarlar(k: str) -> list[float]:
    return [v for v in (sayi_coz(m.group(1)) for m in re.finditer(TUTAR, k)) if v]


def hukum_fikralari(metin: str) -> list[tuple[str, str]]:
    """HÜKÜM başlığından sonraki metni numaralı fıkralara ayırır: [(no, metin)]."""
    duz = bosluk_sade(ocr_duzelt(metin))
    k = tr_kucuk(duz)
    bas = max(k.rfind("hüküm:"), k.rfind("hüküm :"), k.rfind("hüküm;"), k.rfind("gereği düşünüldü"))
    if bas < 0:
        return []
    govde = duz[bas:]
    parcalar = re.split(r"(?:^|\s)(\d{1,2})\s*[-–.)]\s+(?=[A-ZÇĞİÖŞÜa-zçğıöşü0-9])", govde)
    if len(parcalar) < 3:
        return [("1", govde)]
    return [(parcalar[i], parcalar[i + 1].strip()) for i in range(1, len(parcalar) - 1, 2)]


def _odeme_yonu(k: str) -> bool | None:
    """Fıkrada para kimden kime: davacıdan (biz) -> True, davalıdan (karşı taraf) -> False."""
    if re.search(r"davacı(?:\s+idare)?(?:dan|'dan)\s+(?:alınarak|tahsil)", k) or "davacı idareden" in k:
        return True
    if re.search(r"davacı(?:\s+idare)?\s+tarafından\s.{0,80}(?:yatırılmasına|ödenmesine|depo)", k):
        return True
    if re.search(r"davalı(?:lar)?(?:dan|'dan)\s+(?:alınarak|tahsil)", k):
        return False
    if re.search(r"davalı(?:lar)?(?:a|ya|'a|'ya)\s+(?:verilmesine|ödenmesine)", k):
        return True
    return None


def faiz_baslangici(k: str, dava: dt.date | None, karar: dt.date | None) -> tuple[dt.date | None, str]:
    if dava and re.search(r"dava\s+tarihinden\s+(?:itibaren\s+)?(?:dört|4)\s*ay\s+sonra", k):
        return _ay_ekle(dava, 4), "dava tarihi + 4 ay"
    if karar and "karar tarihinden" in k:
        return karar, "karar tarihi"
    if dava and "dava tarihinden" in k:
        return dava, "dava tarihi"
    if dava:
        return _ay_ekle(dava, 4), "dava tarihi + 4 ay (2942 s.K. md.10, kararda açıkça yazmıyor)"
    return None, ""


def _ay_ekle(d: dt.date, ay: int) -> dt.date:
    y, m = divmod(d.month - 1 + ay, 12)
    yil, ayy = d.year + y, m + 1
    gun = min(d.day, [31, 29 if yil % 4 == 0 else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][ayy - 1])
    return dt.date(yil, ayy, gun)


def kanuni_faiz(anapara: float, bas: dt.date, son: dt.date, oranlar: list[tuple[dt.date, float]]) -> tuple[float, list]:
    """Basit kanuni faiz, oran değişim tarihlerine göre dilimlenir (gün/365). Dönen: tutar, dilimler."""
    if not anapara or not bas or not son or son <= bas:
        return 0.0, []
    oranlar = sorted(oranlar)
    dilimler, toplam = [], 0.0
    for i, (d0, oran) in enumerate(oranlar):
        d1 = oranlar[i + 1][0] if i + 1 < len(oranlar) else dt.date(9999, 1, 1)
        a, b = max(bas, d0), min(son, d1)
        if b > a:
            gun = (b - a).days
            f = anapara * oran / 100 * gun / 365
            dilimler.append((a, b, gun, oran, round(f, 2)))
            toplam += f
    return round(toplam, 2), dilimler


def karar_ayristir(metin: str, ayar: dict, dava_tarihi_tablo: dt.date | None, odeme_tarihi: dt.date) -> KararBilgisi:
    duz = bosluk_sade(ocr_duzelt(metin))
    k_tum = tr_kucuk(duz)
    kb = KararBilgisi()
    m = re.search(r"karar\s+no\s*[:]?\s*(\d{4}\s*/\s*\d+)", k_tum)
    kb.karar_no = re.sub(r"\s", "", m.group(1)) if m else ""
    kb.karar_tarihi = _etiketli_tarih(k_tum, r"karar\s+tarihi")
    kb.dava_tarihi = _etiketli_tarih(k_tum, r"dava\s+tarihi") or dava_tarihi_tablo
    oranlar = [(_tarih(str(t)) if isinstance(t, str) else t, float(o))
               for t, o in ((ayar.get("faiz") or {}).get("kanuni_faiz_oranlari") or {}).items()]

    fikralar = hukum_fikralari(metin)
    kb.hukum_bulundu = bool(fikralar)
    for no, fikra in fikralar:
        k = tr_kucuk(fikra)
        t = tutarlar(k)
        yon = _odeme_yonu(k)
        secenekli = len(t) >= 2 and bool(re.search(r"\b(?:veya|ya\s+da|seçimlik|dilerse)\b", k))
        kisa = fikra if len(fikra) <= 400 else fikra[:400] + "…"

        if re.search(r"bedel", k) and re.search(r"tespitine|belirlenmesine|ödenmesine|depo|bloke|mahsub", k) and t:
            if "tespitine" in k or "belirlenmesine" in k:
                kb.tespit_bedeli = kb.tespit_bedeli or t[0]
            fark = None
            mf = re.search(r"(?:bakiye|artan|fark|kalan|mahsubu\s+ile)\D{0,40}" + TUTAR, k)
            if mf:
                fark = sayi_coz(mf.group(1))
            elif len(t) >= 3:
                fark = t[-1]
            if fark is not None:
                kb.fark_bedel = fark
            if fark or "ödenmesine" in k or "depo" in k or "bloke" in k:
                kb.kalemler.append(Kalem("bedel", fark if fark is not None else t[-1], "Hükümdeki bedel",
                                         True, secenekli, no, kisa))
            else:
                kb.kalemler.append(Kalem("diger", t[0], "Bedel tespiti (bilgi)", False, False, no, kisa))
            if "faiz" in k:
                kb.kalemler.append(_faiz_kalemi(k, kb, kb.kalemler[-1].tutar, oranlar, odeme_tarihi, no, kisa))
        elif "faiz" in k:
            kb.kalemler.append(_faiz_kalemi(k, kb, t[0] if t else kb.fark_bedel, oranlar, odeme_tarihi, no, kisa))
        elif "vekalet ücreti" in k or "vekâlet ücreti" in k:
            kb.kalemler.append(Kalem("vekalet", t[0] if t else None, "Karşı taraf vekâlet ücreti",
                                     yon is True, secenekli, no, kisa))
        elif "yargılama gider" in k or "bilirkişi ücreti" in k or "masraf" in k:
            kb.kalemler.append(Kalem("gider", t[0] if t else None, "Yargılama gideri",
                                     yon is True, secenekli, no, kisa))
        elif "harç" in k or "harc" in k:
            kb.kalemler.append(Kalem("harc", t[0] if t else None, "Harç", yon is True, secenekli, no, kisa))
        elif "tescil" in k:
            kb.kalemler.append(Kalem("tescil", None, "Tescil hükmü (ödeme değil)", False, False, no, kisa))
        else:
            kb.kalemler.append(Kalem("diger", t[0] if t else None, "Sınıflanamadı, okuyun",
                                     bool(t) and yon is True, secenekli, no, kisa))
    return kb


def _tl(x: float) -> str:
    return f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _faiz_kalemi(k, kb, anapara, oranlar, odeme_tarihi, no, kisa) -> Kalem:
    bas, neden = faiz_baslangici(k, kb.dava_tarihi, kb.karar_tarihi)
    tutar, dilim = kanuni_faiz(anapara or 0, bas, odeme_tarihi, oranlar)
    acik = (f"{_tl(anapara)} TL üzerinden {bas:%d.%m.%Y} ({neden}) - {odeme_tarihi:%d.%m.%Y}"
            if bas and anapara else "Faiz başlangıcı veya anapara bulunamadı, elle hesaplayın")
    if dilim:
        acik += "; " + ", ".join(f"{g} gün %{o:g}" for _, _, g, o, _ in dilim)
    return Kalem("faiz", tutar if bas and anapara else None, acik, True, False, no, kisa,
                 {"anapara": anapara, "baslangic": bas, "bitis": odeme_tarihi, "dilimler": dilim})
