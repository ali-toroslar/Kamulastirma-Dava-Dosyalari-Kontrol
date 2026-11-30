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
    "muhdesat_bedeli", "toplam_bedel", "mahsup_tutari", "fark_bedel", "parsel_degeri", "davali_bedel",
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
    m = re.sub(r"\b[Oo]\s*(?=m²)", "0 ", m)                  # "O m² mülkiyet" -> "0 m²"
    m = re.sub(r"(\d)\s*[xX×]\s*", r"\1 x ", m)               # "X0,35X100" -> "0,35 x 100"
    m = re.sub(r"\s[xX×]\s*(?=\d)", " x ", m)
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
    _gercek_duzen(duz, kucuk, bilgi)
    return bilgi


# ------------------------------------------------------------------ gerçek rapor düzeni
_TL = SAYI + r"\s*tl"
_KESIR = re.compile(r"(\d{1,4})\s*/\s*(\d{1,4})")


def _yaz(bilgi: RaporBilgisi, alan: str, deger, duz: str, m: re.Match | None):
    if deger is None:
        return
    bilgi.degerler[alan] = deger
    if m is not None:
        bilgi.kanitlar[alan] = duz[max(0, m.start() - 30):min(len(duz), m.end() + 30)]


def _gercek_duzen(duz: str, kucuk: str, bilgi: RaporBilgisi) -> None:
    """Gerçek bilirkişi raporlarının düzeni (2026 Kasım örnekleri):
    başlıkta mahkeme + dosya/esas no; parselin toplam değeri; irtifak bedeli =
    parsel değeri x (irtifak alanı / tapu alanı) x değer kaybı oranı; "Heyetimizin takdiri" tablosu;
    10. maddede davalı hisseleri, acele bedelinin davalı payı ve ödenecek fark."""
    bas = kucuk[:1500]
    # Başlıktaki mahkeme ve dosya no (metnin içindeki Yargıtay / D.İş atıfları yerine)
    m = re.search(r"(\d+)\s*\.?\s*asl[iı]ye\s+hukuk\s+mahkemes[iı](?:['’]?ne|\s+hak[iı]ml[iı]ğ[iı]ne)?\s+([a-zçğıöşü]{3,})", bas)
    if m:
        sehir = m.group(2).replace("i", "İ").upper()
        _yaz(bilgi, "mahkeme", f"{sehir} {m.group(1)}. ASLİYE HUKUK MAHKEMESİ", duz, m)
    m = re.search(r"(?:dosya|esas)\s*(?:no|numarası)?[^0-9]{0,5}(\d{4})\s*/\s*(\d+)", bas) or \
        re.search(r"(\d{4})\s*/\s*(\d+)\s*(?:e\.|esas|d\.?\s*iş)", bas)
    if m:
        _yaz(bilgi, "esas_no", f"{m.group(1)}/{int(m.group(2))}", duz, m)
    m = re.search(r"mahalle\s*(?:\(köy\))?\s*:\s*([a-zçğıöşü]{3,})", kucuk)
    if m:
        _yaz(bilgi, "mahalle", duz[m.start(1):m.end(1)].capitalize(), duz, m)
    # Dava türü: başlıktaki "Dava (Konusu)" satırı
    m = re.search(r"dava\s*(?:konusu)?\s*[:]?\s*(kamulaştırma\s*\(?bedel\s+tespit|acele\s+kamulaştırma)", bas)
    if m:
        bilgi.dava_turu = "acele" if m.group(1).startswith("acele") else "md10"
    elif re.search(r"d\.?\s*iş", bas[:400]):
        bilgi.dava_turu = "acele"

    # Alanlar: bütün adaylar toplanır, en çok tekrarlanan değer seçilir (OCR'ın bozduğu tek bir
    # tablo hücresi, ör. "923370", doğru yazılmış diğer geçişleri ezmesin)
    for alan, desenler in {
        "tapu_alani": [r"alan[ıi]?\s*\(?(?:m²|m2|m)?\)?\s*[:(\so]*{S}\s*(?:m²|vasf|nitel)",
                       r"alanı\s+{S}\s*m²", r"tapu\s+alanı\s*:?\s*{S}", r"toplam\s+alan\s*\(?m²\)?\s*:?\s*{S}",
                       r"(?:yüzölçümü|tapu\s+(?:kaydındaki\s+)?alanı)\s*:?\s*{S}"],
        "irtifak_alani": [r"(?:daimi\s+)?irtifak\s+alanı\s*\(?m²\)?\s*:?\s*{S}",
                          r"irtifak\s+kurulmak\s+istenen\s+alan\s*:?\s*{S}", r"{S}\s*m²\s*(?:alanda\s+irtifak|irtifak\s+hakk[ıi]\s+(?:tesis|bedel|kısm))",
                          r"irtifak\s+kurulan\s+alan\s*\(?m²\)?\s*:?\s*{S}\s*(?:m²|x)"],
        "mulkiyet_alani": [r"direk\s*yer[i]?\s*\(?m²\)?\s*:?\s*{S}", r"{S}\s*m²\s*mülkiyet(?!\s+(?:alanı|kamulaştırma))"],
    }.items():
        adaylar = []
        for d in desenler:
            for m in re.finditer(d.replace("{S}", SAYI), kucuk):
                v = sayi_coz(m.group(1))
                if v is not None:
                    adaylar.append((v, "," in m.group(1), m))
        if bilgi.degerler.get(alan) is not None:
            adaylar.append((bilgi.degerler[alan], True, None))
        if not adaylar:
            continue
        sayi = {}
        for v, ondalik, _ in adaylar:
            sayi[v] = sayi.get(v, 0) + 1 + (0.5 if ondalik else 0)
        en = max(sayi, key=sayi.get)
        m = next((m for v, _, m in adaylar if v == en and m is not None), None)
        if m is not None or bilgi.degerler.get(alan) != en:
            _yaz(bilgi, alan, en, duz, m)

    # Parselin irtifak öncesi toplam değeri
    for d in (r"irtifak\s+önce(?:ki|si)\s+(?:toplam\s+)?değer[i]?[^0-9]{0,80}?" + SAYI + r"\s*tl",
              r"tarla\s+değeri[^0-9]{0,60}?(?:[0-9.,]+\s*x\s*[0-9.,]+\s*tl[^0-9]{0,10})?=\s*" + SAYI + r"\s*tl",
              r"toplam\s+bedeli[^=]{0,80}=\s*" + SAYI + r"\s*tl"):
        m = re.search(d, kucuk)
        if m:
            _yaz(bilgi, "parsel_degeri", sayi_coz(m.group(1)), duz, m)
            break

    # Değer kaybı (irtifak) oranı: "x 0,35 x 100" en güvenilir kaynak
    m = re.search(r"x\s*0[,.](\d{1,2})\s*x\s*100", kucuk)
    if m:
        _yaz(bilgi, "irtifak_orani", float(m.group(1).ljust(2, "0")), duz, m)
    else:
        m = re.search(r"%\s*" + SAYI + r"\s*değer\s+(?:kaybı|düşüklüğü)", kucuk)
        if m:
            _yaz(bilgi, "irtifak_orani", sayi_coz(m.group(1)), duz, m)

    # Heyetimizin takdiri tablosu: ilk TL tutarı parselin bedelidir
    for m in re.finditer(r"heyetimizin\s+takdiri", kucuk):
        t = re.search(_TL, kucuk[m.end():m.end() + 300])
        if t and (sayi_coz(t.group(1)) or 0) > 0:
            mm = re.search(re.escape(t.group(0)), kucuk[m.end():])
            _yaz(bilgi, "irtifak_bedeli", sayi_coz(t.group(1)), duz, m)
            break
    m = re.search(r"fark\s*\(irtifak\s+bedeli\)\s*=?\s*" + _TL, kucuk)
    if m:
        _yaz(bilgi, "irtifak_bedeli", sayi_coz(m.group(1)), duz, m)
    m = re.search(r"toplam\s+bedel\s*\(tl\)\W*" + _TL + r"\s*" + _TL + r"\s*" + _TL, kucuk)
    if m:  # TOPLAM BEDEL(TL) | direk | irtifak | toplam
        _yaz(bilgi, "mulkiyet_bedeli", sayi_coz(m.group(1)), duz, m)
        _yaz(bilgi, "irtifak_bedeli", sayi_coz(m.group(2)), duz, m)
        _yaz(bilgi, "toplam_bedel", sayi_coz(m.group(3)), duz, m)

    # 10. madde: davalı hisseleri, acele bedelinin davalı payı, ödenecek fark
    m = re.search(r"davalılar(?:ın)?\s+hissesine\s+düşen\s+(?:kamulaştırma\s+)?bedel[i]?\s*" + _TL, kucuk)
    if m:
        _yaz(bilgi, "davali_bedel", sayi_coz(m.group(1)), duz, m)
    m = re.search(r"ödenmesi\s+gereken\s+fark\s+bedeli\s*" + _TL + r"\s*-\s*" + _TL + r"\s*=\s*" + _TL, kucuk)
    if m:
        _yaz(bilgi, "davali_bedel", sayi_coz(m.group(1)), duz, m)
        _yaz(bilgi, "mahsup_tutari", sayi_coz(m.group(2)), duz, m)
        _yaz(bilgi, "fark_bedel", sayi_coz(m.group(3)), duz, m)
    else:
        m = re.search(r"acele\s+kamulaştırma\s+bedeli\s+düşüldükten\s+sonra[^0-9]{0,60}" + _TL, kucuk)
        if m:
            _yaz(bilgi, "fark_bedel", sayi_coz(m.group(1)), duz, m)
    m = re.search(r"davalı\s+hisseleri\s+toplamı\s*" + _KESIR.pattern, kucuk)
    if m and int(m.group(2)):
        _yaz(bilgi, "davali_pay", int(m.group(1)) / int(m.group(2)), duz, m)
        bilgi.degerler["davali_pay_yazi"] = f"{m.group(1)}/{m.group(2)}"
