"""Rapor metninden alanları, bedelleri ve dosya bilgilerini çıkarır.

Desenler ayarlar.yaml içindedir; yeni bir bilirkişi şablonu geldiğinde oraya
desen eklemek yeterlidir.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

SAYI = r"([0-9]{1,3}(?:[.\s]{1,2}[0-9]{3})+(?:[,.][0-9]{1,2}(?![0-9]))?|[0-9]+(?:[.,][0-9]+)?)"

# Bu alanlar küçük harfe çevrilmiş metinde aranır (büyük/küçük harf ve İ/ı farkı ortadan kalkar)
KUCUK_HARF_ALANLAR = {
    "esas_no", "ada", "parsel", "tapu_alani", "mulkiyet_alani", "irtifak_alani",
    "birim_deger", "irtifak_orani", "mulkiyet_bedeli", "irtifak_bedeli",
    "muhdesat_bedeli", "toplam_bedel", "mahsup_tutari", "fark_bedel",
}
SAYISAL_ALANLAR = KUCUK_HARF_ALANLAR - {"esas_no", "ada", "parsel"}


def tr_kucuk(s: str) -> str:
    return s.replace("İ", "i").replace("I", "ı").lower()


def bosluk_sade(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def sayi_coz(s: str | float | int | None) -> float | None:
    """'12.450,50' / '12450,5' / '12 450,50' / '12450.50' -> 12450.5"""
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return None if s != s else float(s)  # NaN (boş Excel hücresi) -> None
    s = str(s).strip().replace(" ", "").replace(" ", "").replace("TL", "").replace("₺", "")
    if not s:
        return None
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+\.\d{1,2}", s):  # OCR: 231.522.50
        bas, _, son = s.rpartition(".")
        s = bas.replace(".", "") + "." + son
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        return float(s)
    except ValueError:
        return None


def ocr_duzelt(metin: str) -> str:
    """Taranmış evrakta sık görülen OCR hatalarını düzeltir."""
    m = metin
    m = re.sub(r"\bm\s?[?2³]", "m²", m)                  # m? / m2 / m 2 -> m²
    m = re.sub(r"\bT[Il1|]\s*/", "TL/", m)                 # TI/m² -> TL/m²
    m = re.sub(r"\s[—–]\s", " = ", m)                     # uzun tire -> eşittir
    m = re.sub(r"(m²|\d)\s+-\s+(?=\d)", r"\1 = ", m)        # "TL/m² - 21.760" -> "TL/m² = 21.760"
    m = re.sub(r"(\d)\s+\.(\d{3})", r"\1.\2", m)            # 231 .522 -> 231.522
    m = re.sub(r"(\d)\s+,(\d)", r"\1,\2", m)                # 12 ,50 -> 12,50
    return m


def esas_sade(s: str | None) -> str:
    if not s:
        return ""
    m = re.search(r"(\d{4})\s*/\s*(\d+)", str(s))
    return f"{m.group(1)}/{int(m.group(2))}" if m else bosluk_sade(str(s))


def mahkeme_kod(s: str | None) -> str:
    """'10.ASHM' ile 'EREĞLİ 10. ASLİYE HUKUK MAHKEMESİ' aynı koda iner: '10-ashm'."""
    s = mahkeme_sade(s)
    for uzun, kisa in (("asliye hukuk mahkemesi", "ashm"), ("asliye hukuk", "ashm"), ("sulh hukuk mahkemesi", "shm"),
                       ("kadastro mahkemesi", "km"), ("a.h.m.", "ashm"), ("ahm", "ashm")):
        s = s.replace(uzun, kisa)
    m = re.search(r"(\d+)\s*\.?\s*(ashm|shm|km)\b", s)
    if m:
        return f"{int(m.group(1))}-{m.group(2)}"
    m = re.search(r"\b(ashm|shm|km)\b", s)
    return f"1-{m.group(1)}" if m else s


def mahkeme_sade(s: str | None) -> str:
    """Karşılaştırma için: küçük harf, ı/i farkı ve 'T.C.' öneki yok sayılır."""
    s = bosluk_sade(tr_kucuk(str(s or ""))).replace("ı", "i").replace("i̇", "i")
    return re.sub(r"^t\.?\s*c\.?\s*", "", s)


@dataclass
class RaporBilgisi:
    dosya: str
    rapor_turu: str  # "fen" | "bedel" | "bilinmiyor"
    dava_turu: str   # "acele" | "md10" | "bilinmiyor"
    degerler: dict = field(default_factory=dict)
    kanitlar: dict = field(default_factory=dict)  # alan -> metindeki ilgili parça
    okuma_yontemi: str = ""
    ocr_guven: float | None = None

    def get(self, alan, varsayilan=None):
        return self.degerler.get(alan, varsayilan)


def _tur_bul(kucuk_metin: str, anahtarlar: dict, a: str, b: str) -> str:
    sayac_a = sum(kucuk_metin.count(k) for k in anahtarlar.get(a, []))
    sayac_b = sum(kucuk_metin.count(k) for k in anahtarlar.get(b, []))
    if sayac_a == sayac_b == 0:
        return "bilinmiyor"
    return a if sayac_a >= sayac_b else b


def rapor_ayristir(metin: str, dosya_adi: str, ayar: dict) -> RaporBilgisi:
    desenler: dict = ayar.get("desenler") or {}
    anahtarlar: dict = ayar.get("anahtarlar") or {}
    duz = bosluk_sade(ocr_duzelt(metin))
    kucuk = tr_kucuk(duz)

    rapor_turu = _tur_bul(kucuk, anahtarlar, "fen_raporu", "bedel_raporu")
    rapor_turu = {"fen_raporu": "fen", "bedel_raporu": "bedel"}.get(rapor_turu, rapor_turu)
    dava_turu = _tur_bul(kucuk, anahtarlar, "acele_dava", "md10_dava")
    dava_turu = {"acele_dava": "acele", "md10_dava": "md10"}.get(dava_turu, dava_turu)

    bilgi = RaporBilgisi(dosya=dosya_adi, rapor_turu=rapor_turu, dava_turu=dava_turu)
    for alan, liste in desenler.items():
        hedef = kucuk if alan in KUCUK_HARF_ALANLAR else duz
        for desen in liste:
            d = desen.replace("{SAYI}", SAYI)
            if alan in KUCUK_HARF_ALANLAR:
                d = tr_kucuk(d)
            m = re.search(d, hedef)
            if not m:
                continue
            ham = m.group(1)
            bas, son = max(0, m.start() - 30), min(len(duz), m.end() + 30)
            bilgi.kanitlar[alan] = duz[bas:son]
            if alan in SAYISAL_ALANLAR:
                bilgi.degerler[alan] = sayi_coz(ham)
            elif alan == "esas_no":
                bilgi.degerler[alan] = esas_sade(ham)
            elif alan in ("ada", "parsel"):
                bilgi.degerler[alan] = str(int(ham))
            else:
                bilgi.degerler[alan] = bosluk_sade(ham)
            break
    return bilgi
