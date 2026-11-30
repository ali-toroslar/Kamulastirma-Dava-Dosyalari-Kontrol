"""Kişisel verileri karartarak belgelerin anonim kopyasını çıkarır.

Tamamen bilgisayarda çalışır, internete bağlanmaz. Orijinal dosyalara dokunmaz; kopyalar
seçilen klasörün yanında "<klasör>_ANONIM" klasörüne aynı alt klasör düzeniyle yazılır.

Neler karartılır:
  TC kimlik no (sağlama hanesiyle doğrulanır), IBAN, telefon, e-posta, ad-soyad (etiketten sonra
  gelenler: Davalı, Malik, Vekili, Av., Adı Soyadı ... ve yaygın Türkçe adla başlayan ad-soyadlar),
  adres, doğum tarihi/yeri, baba/ana adı, UYAP doğrulama kodları; metinli PDF'lerdeki küçük resimler
  (QR kod, imza, kaşe). Bir belgede bulunan ad-soyad, klasördeki bütün belgelerde aranıp karartılır
  ve aynı kişi her yerde aynı takma adı alır (KISI-1, KISI-2 ...).
Neler kalır: esas/karar no, mahkeme, ada/parsel, mahalle, alanlar, birim fiyat, tutarlar, tarihler.

Metinli PDF'lerde karartılan metin dosyadan gerçekten silinir (PyMuPDF redaksiyon).
Taranmış sayfalar OCR ile okunur, kişisel veri olan kelimeler siyah kutuyla kapatılır ve sayfa
yalnızca görüntü olarak kaydedilir (altında gizli metin kalmaz). Belge bilgileri (yazar vb.) silinir.
Desteklenmeyen dosya türleri kopyalanmaz.
"""
from __future__ import annotations

import io
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path

from .ayristirici import tr_kucuk

PDF_UZ = {".pdf"}
GORUNTU_UZ = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp"}
EXCEL_UZ = {".xlsx", ".xlsm"}

ETIKET = {"TCKN": "TC-NO", "IBAN": "IBAN", "TEL": "TEL", "EPOSTA": "E-POSTA", "ADRES": "ADRES",
          "KIMLIK": "GIZLI", "KOD": "KOD", "AD": "KISI"}

# ---------------------------------------------------------------- sözlükler
# Ad-soyad etiketleri (küçük harf, Türkçe katlanmış). Sonrasındaki büyük harfle başlayan kelimeler ad sayılır.
AD_ETIKETLERI = [
    "davacı", "davacılar", "davalı", "davalılar", "malik", "malikler", "maliki", "malikleri", "hissedar",
    "hissedarlar", "hissedarı", "vekili", "vekilleri", "vekil", "av", "av.", "avukat", "avukatı", "mirasçı",
    "mirasçılar", "mirasçıları", "muris", "murisi", "bilirkişi", "bilirkişiler", "hakim", "hâkim", "başkan",
    "üye", "katip", "kâtip", "alıcı", "lehtar", "müdahil", "tanık", "sayın", "adı soyadı", "ad soyad",
    "adı-soyadı", "ad-soyad", "adı ve soyadı", "hesap sahibi", "zabıt katibi", "zabıt kâtibi", "ihbar olunan",
    "mirasçısı", "ölü", "müteveffa", "yazı işleri müdürü", "veli", "vasi", "kayyum",
]
ADRES_ETIKETLERI = ["adres", "adresi", "ikametgah", "ikametgâh", "ikamet", "tebligat adresi", "yerleşim yeri",
                    "ikametgah adresi", "nüfusa kayıtlı", "nüfusa kayıtlı olduğu yer"]
TEK_ETIKETLER = ["baba adı", "ana adı", "anne adı", "doğum tarihi", "d.tarihi", "d. tarihi", "doğum yeri",
                 "d.yeri", "d. yeri", "kızlık soyadı", "doğum yeri ve tarihi"]
TEL_ETIKETLERI = ["tel", "tel.", "telefon", "gsm", "cep", "cep tel", "faks", "fax"]
KOD_ETIKETLERI = ["doğrulama kodu", "belge doğrulama", "hesap no", "müşteri no",
                  "sicil no", "seri no", "vergi no", "vkn", "pasaport no", "müşteri numarası", "hesap numarası"]

# Ad dizisini bitiren kelimeler (kurum, yer, hukuk terimi). Ad bu kelimelerden birine gelince durur;
# etiket sonrası ilk kelime bunlardan biriyse (ör. "Davacı: TEİAŞ Genel Müdürlüğü") hiç karartılmaz.
DUR_KELIMELERI = set("""
vekili vekilleri vekil tarafından adına adına: hazine hazinesi maliye türkiye elektrik iletim dağıtım genel müdürlüğü
müdürlük a.ş a.ş. aş ltd şti şti. ltd. belediye belediyesi başkanlığı bakanlığı tc t.c t.c. kimlik no nolu numaralı
adres adresi mahallesi mah mah. köyü köy ili ilçesi ada parsel esas karar dosya mahkemesi asliye hukuk enerji
teiaş tedaş epdk ve ile veya dava davacı davalı davalılar konu bedel bedeli tarih tarihi sayı tapu sicil müdürlüğü
kadastro sokak sok sok. cadde caddesi cad cad. bulvar bulvarı apt apt. apartmanı daire kat no: sitesi blok
yönetimi idaresi kurumu kurum genel şirketi anonim limited holding banka bankası şubesi şube vakıf vakıflar
ziraat halk iş garanti akbank yapı kredi denizbank finansbank teb kuveyt türk albaraka emlak hesabı hesap iban
mühendisi mühendis harita ziraat inşaat jeoloji orman uzmanı teknikeri tekniker emlak değerleme sm smm müşavir
raporu rapor heyeti kurulu üyesi başkanı hakimi hâkimi katibi kâtibi mübaşir yazı işleri müdürü cumhuriyet
savcılığı icra dairesi ilamı tutanağı tutanak muhtırası muhtıra ödeme emri tebliğ tebligat dilekçe dilekçesi
kamulaştırma acele irtifak mülkiyet direk enh hat hattı kv projesi proje istimlak gereği gibi olarak hakkında
kararı hükmü hüküm gerekçeli doğum tarihi yeri baba ana anne adı soyadı uyruğu nüfus duruşma celse keşif bilirkişi bilirkişiler bilirkişisi fen değer tespit tescil
""".split())

# Yaygın Türkçe adlar (katlanmış). Bu adla başlayan ve ardından büyük harfli kelime gelen diziler ad-soyad sayılır.
ADLAR = set("""
abdullah abdulkadir adem adil adnan ahmet akif ali alper alp arda arif aslan atilla aydın ayhan aykut aziz
bahattin baki barış bayram bekir berk berkay bilal birol bora bülent burak burhan bünyamin cafer can celal
cem cemal cemil cengiz cevdet cihan cuma cüneyt davut demir deniz derviş doğan dursun ebubekir ecevit efe
egemen emin emre emrah enes engin enver erdal erdem erdoğan eren ergün erhan erkan ersin ertan ertuğrul
ercan erol ersoy eyüp fahri faruk fatih fehmi ferhat ferit fevzi fikret furkan gökhan güven halil halit
hakan hamdi hamza harun hasan haşim hayati haydar hikmet hilmi hulusi hüseyin hüsnü ibrahim ilhan ilker
ilyas irfan ismail ismet izzet kadir kamil kazım kemal kenan kerem kerim koray kudret kurtuluş levent
lütfi mahmut mazhar mehmet melih memduh mert mesut metin mevlüt mithat muammer muharrem murat musa mustafa
muzaffer muhammed muhammet necati necmettin necmi nedim nejat nevzat nihat nuri nurettin nusret oğuz oğuzhan
okan oktay onur orhan osman ozan ömer önder özcan özgür polat ramazan rasim recep remzi reşat rıdvan rıza
rifat sabri sadık sadettin salih sami sedat selahattin selçuk selim semih serdar serhat serkan sezai sinan
soner suat sadi süleyman şaban şahin şakir şemsettin şenol şevket şükrü tahir talat tamer tarık taner tayfun
tayyip tekin tolga tuncay tuncer turan turgay turgut tülin uğur umut ümit vahit vedat veli volkan yakup
yasin yaşar yavuz yıldırım yılmaz yunus yusuf yüksel zafer zeki ziya zülfikar
adile ayfer ayla aylin ayşe ayşegül aysel aysun aynur bahar belgin berna betül bilge birsen büşra canan
cemile ceren cennet çiğdem damla derya didem dilek dilara döndü duygu dudu ebru ece eda elif elmas emel
emine esra esin esma eylem ezgi fadime fatma fatoş feride filiz fulya funda gamze gizem gönül gül gülay
gülcan güler gülsüm gülşen gülten hacer hafize hale halime hanife hatice hava havva hayriye hülya ilknur
ipek işıl kader kadriye kevser kezban kübra lale latife leyla makbule melek meliha melike meltem meral
merve meryem mine münevver müzeyyen naciye nazife nazlı nermin neslihan nesrin nevin nihal nilay nilgün
nimet nur nuran nuray nurcan nurhan nursel nurten oya özlem pakize pembe perihan rabia rahime raziye
rukiye sabriye saadet sacide safiye sakine selma semra serap sevda sevgi sevim sevil seyhan sibel sinem
songül sultan sümeyye şahika şenay şerife şeyma şükran tuba tuğba türkan ülkü ümmü ümran yasemin yeter
yıldız zehra zeliha zeynep zübeyde zuhal aslı cansu memik serpil zarife ökkeş şerif nazmiye hamide
mehmet emin ahmet hacı halil hamit hanım hediye hilal hümeyra irem kamile kıymet mukaddes naime necla nefise
nergis nesibe saniye semiha senem sevgül sultan şengül şeyda ümran vesile yurdagül zahide zekiye zennure
""".split())

# Tek başına geçtiğinde ad olmayabilecek kelimeler: yalnız başına karartılmaz (ad + soyad olarak karartılır)
BELIRSIZ_ADLAR = set("""
yeter deniz bahar yıldız doğan demir aslan sultan nur umut ümit barış onur kader güven şahin polat yavuz yılmaz
kaya cuma ozan efe can cem ilker erdem okan özgür yaşar zafer bayram ramazan kurtuluş kudret hikmet nimet
saadet sevgi sevda sevim gül lale pembe elmas cennet hava tekin turan yüksel aydın uğur gönül ümran veli kamil
nuri sabri sami salih halit hamdi baki arif adil aziz emin kerim kemal metin murat mesut rıza ülkü fatih selim
""".split())

_HARF_B = "A-ZÇĞİÖŞÜÂÎÛ"
_HARF_K = "a-zçğıöşüâîû"
AD_KELIME = re.compile(rf"^[{_HARF_B}][{_HARF_B}{_HARF_K}]+$|^[{_HARF_B}]\.$")
_EK = re.compile(r"['’][\w]+$")
_NOKTALAMA = ",.;:()[]\"“”«»"

TCKN_RE = re.compile(r"(?<!\d)([1-9]\d{10})(?!\d)")
IBAN_RE = re.compile(r"\bTR\s?\d{2}(?:\s?[0-9A-Z]){22}\b", re.I)
EPOSTA_RE = re.compile(r"[\w.+-]+[@©®][\w-]+(?:\.[\w-]+)+")
TEL_RE = re.compile(r"(?<![\d.,/])(?:\+?90[\s-]?|0)\s?\(?[2-5]\d{2}\)?[\s.-]?\d{3}[\s.-]?\d{2}[\s.-]?\d{2}(?![\d.,])"
                    r"|(?<![\d.,/])\(?5\d{2}\)?[\s-]?\d{3}[\s-]?\d{2}[\s-]?\d{2}(?![\d.,])")
# UYAP doğrulama kodu: tire ile ayrılmış 3+ harf-rakam grubu, ör. "AbC1d2E - FgH3i4J - kL5mN6o - pQ7r8S"
_TIRE = "-\u00ad\u2010\u2011\u2012\u2013\u2014\u2212"  # PDF'lerde tire farklı karakterlerle gelebilir
KOD_RE = re.compile(rf"\b[A-Za-z0-9+/=]{{5,}}(?:\s?[{_TIRE}]\s?[A-Za-z0-9+/=]{{4,}}){{2,}}")
SOKAK_RE = re.compile(
    rf"(?:[{_HARF_B}0-9][\w.]*\s){{1,4}}(?:Sokak|Sokağı|Sok\.|Sk\.|Cadde(?:si)?|Cad\.|Bulvar(?:ı)?|Blv\.)"
    r"(?:\s*(?:No|Numara)\s*[:.]?\s*\d+[/\w-]*)?(?:\s*(?:D|Daire|Kat)\s*[:.]?\s*\d+)*")


def tckn_gecerli(s: str) -> bool:
    if len(s) != 11 or not s.isdigit() or s[0] == "0":
        return False
    d = [int(c) for c in s]
    if (sum(d[0:9:2]) * 7 - sum(d[1:8:2])) % 10 != d[9]:
        return False
    return sum(d[:10]) % 10 == d[10]


# ---------------------------------------------------------------- tanıyıcı
@dataclass
class Bulgu:
    bas: int
    son: int
    tur: str
    anahtar: str = ""  # ad-soyad için katlanmış tam ad (tutarlı takma ad için)


@dataclass
class Tanima:
    """Bir klasör boyunca biriken bilgi: bulunan adlar ve takma adları."""
    adlar: dict[str, str] = field(default_factory=dict)     # "ahmet yılmaz" -> "KISI-1"
    soyadlar: set[str] = field(default_factory=set)
    ilk_adlar: set[str] = field(default_factory=set)

    def takma(self, anahtar: str) -> str:
        if anahtar not in self.adlar:
            self.adlar[anahtar] = f"KISI-{len(self.adlar) + 1}"
        return self.adlar[anahtar]

    def ad_ekle(self, kelimeler: list[str]):
        kel = [tr_kucuk(k) for k in kelimeler if len(k) > 1]
        if not kel:
            return ""
        anahtar = " ".join(kel)
        if len(kel) == 1:  # yalnız soyadı: bilinen bir kişiye aitse onun takma adını kullan
            for a in self.adlar:
                if a.endswith(" " + anahtar):
                    return a
        self.takma(anahtar)
        if len(kel) >= 2 and len(kel[-1]) >= 3 and kel[-1] not in DUR_KELIMELERI:
            self.soyadlar.add(kel[-1])
        if len(kel) >= 2 and len(kel[0]) >= 3 and kel[0] not in DUR_KELIMELERI:
            self.ilk_adlar.add(kel[0])  # belgelerde ad-soyad olarak geçmiş: tek başına geçtiği yer de karartılır
        return anahtar


@dataclass
class _Belirtec:
    bas: int
    son: int
    ham: str
    cekirdek: str      # noktalama ve ek atılmış
    kucuk: str
    satir: int


def _belirtecler(metin: str) -> list[_Belirtec]:
    out, satir, onceki = [], 0, 0
    for m in re.finditer(r"\S+", metin):
        satir += metin.count("\n", onceki, m.start())
        onceki = m.start()
        ham = m.group()
        c = ham.strip(_NOKTALAMA)
        c = _EK.sub("", c)
        out.append(_Belirtec(m.start(), m.end(), ham, c, tr_kucuk(c), satir))
    return out


def _ad_kelimesi(b: _Belirtec) -> bool:
    return bool(AD_KELIME.match(b.cekirdek)) and b.kucuk not in DUR_KELIMELERI and not b.ham.endswith(":")


def _etiket_eslesir(bl: list[_Belirtec], i: int, etiketler: list[str]) -> int:
    """i'den başlayan etiketin kelime sayısını döndürür (yoksa 0). En uzun eşleşme seçilir."""
    en = 0
    for e in etiketler:
        parca = e.split()
        n = len(parca)
        if i + n > len(bl):
            continue
        if all(tr_kucuk(bl[i + j].ham.strip(_NOKTALAMA.replace(".", ""))).rstrip(":") == parca[j] or
               bl[i + j].kucuk == parca[j].strip(".") for j in range(n)):
            en = max(en, n)
    return en


def _ad_dizisi(bl: list[_Belirtec], j: int, en_fazla: int = 5) -> int:
    """j'den itibaren ad sayılan kelime sayısı (aynı satırda)."""
    n = 0
    while j + n < len(bl) and n < en_fazla and _ad_kelimesi(bl[j + n]):
        if n and bl[j + n].satir != bl[j + n - 1].satir:
            # "Yeter\nKARALAR": satır sonunda kalan ada alt satırdaki BÜYÜK HARF soyadı eklenir
            if not (n == 1 and bl[j + n].satir - bl[j].satir == 1 and bl[j + n].cekirdek.isupper()
                    and len(bl[j + n].cekirdek) >= 3):
                break
        n += 1
        if bl[j + n - 1].ham.endswith((",", ";", ")")):
            break
    return n


def tani(metin: str, tanima: Tanima) -> list[Bulgu]:
    bulgular: list[Bulgu] = []

    for m in TCKN_RE.finditer(metin):
        if tckn_gecerli(m.group(1)):
            bulgular.append(Bulgu(m.start(1), m.end(1), "TCKN"))
    for rx, tur in ((IBAN_RE, "IBAN"), (EPOSTA_RE, "EPOSTA"), (TEL_RE, "TEL"), (KOD_RE, "KOD"),
                    (SOKAK_RE, "ADRES")):
        for m in rx.finditer(metin):
            bulgular.append(Bulgu(m.start(), m.end(), tur))

    bl = _belirtecler(metin)

    def ad_bulgu(j, n):
        anahtar = tanima.ad_ekle([b.cekirdek for b in bl[j:j + n]])
        son = bl[j + n - 1]
        bulgular.append(Bulgu(bl[j].bas, son.bas + len(son.ham.rstrip(_NOKTALAMA)), "AD", anahtar))

    def satir_sonuna(j, tur, en_fazla=40):
        k = j
        while k < len(bl) and bl[k].satir == bl[j].satir and k - j < en_fazla:
            k += 1
        if k > j:
            bulgular.append(Bulgu(bl[j].bas, bl[k - 1].son, tur))

    i = 0
    while i < len(bl):
        n = _etiket_eslesir(bl, i, ADRES_ETIKETLERI)
        if n:
            j = i + n
            if j < len(bl) and bl[j].satir != bl[i].satir and bl[j - 1].ham.endswith(":"):
                pass  # etiket satır sonunda: bir sonraki satır adrestir
            elif j < len(bl) and bl[j].satir != bl[i].satir:
                i += n
                continue
            if j < len(bl):
                satir_sonuna(j, "ADRES")
            i += n
            continue
        n = _etiket_eslesir(bl, i, TEK_ETIKETLER)
        if n:
            j = i + n
            if j < len(bl) and bl[j].satir - bl[i + n - 1].satir <= 1:
                k = j + 1
                while k < len(bl) and k - j < 3 and bl[k].satir == bl[j].satir and not bl[k].ham.endswith(":") \
                        and (_ad_kelimesi(bl[k]) or re.match(r"\d", bl[k].ham)):
                    k += 1
                bulgular.append(Bulgu(bl[j].bas, bl[k - 1].son, "KIMLIK"))
            i += n
            continue
        n = _etiket_eslesir(bl, i, KOD_ETIKETLERI)
        if n:
            j = i + n
            if j < len(bl) and (bl[j].satir == bl[j - 1].satir or bl[j - 1].ham.endswith(":")):
                satir_sonuna(j, "KOD", 8)
            i += n
            continue
        n = _etiket_eslesir(bl, i, TEL_ETIKETLERI)
        if n and i + n < len(bl) and re.match(r"[\d(+]", bl[i + n].ham):
            k = i + n
            while k < len(bl) and re.fullmatch(r"[\d()+\s./-]+", bl[k].ham) and bl[k].satir == bl[i + n].satir:
                k += 1
            bulgular.append(Bulgu(bl[i + n].bas, bl[k - 1].son, "TEL"))
            i = k
            continue
        n = _etiket_eslesir(bl, i, AD_ETIKETLERI)
        if n:
            j = i + n
            while j < len(bl) and bl[j].ham in (":", "-", "–", ":-") and bl[j].satir - bl[j - 1].satir <= 1:
                j += 1
            # etiket satır sonundaysa ad bir alt satırda olabilir
            ilk = True
            while j < len(bl):
                if ilk and bl[j].satir - bl[j - 1].satir > 1:
                    break
                if not ilk and bl[j].satir != bl[j - 1].satir:
                    break
                k = _ad_dizisi(bl, j)
                if not k:
                    break
                ad_bulgu(j, k)
                j += k
                ilk = False
                # "Ahmet Yılmaz, Mehmet Kaya ve Ayşe Demir" listeleri
                if j < len(bl) and bl[j - 1].ham.endswith(","):
                    continue
                if j < len(bl) and bl[j].kucuk == "ve" and j + 1 < len(bl):
                    j += 1
                    continue
                break
            i = max(j, i + n)
            continue
        # etiketsiz: yaygın bir adla başlayan ve ardından büyük harfli kelime gelen dizi
        if bl[i].kucuk in ADLAR and _ad_kelimesi(bl[i]):
            k = _ad_dizisi(bl, i)
            if k >= 2 or bl[i].kucuk not in BELIRSIZ_ADLAR:
                ad_bulgu(i, k)  # ad + soyad ya da tek başına yaygın bir ad (ör. hisse tablosundaki "Cansu")
                i += k
                continue
        i += 1
    return bulgular


def tani_bilinen(metin: str, tanima: Tanima, bulgular: list[Bulgu]) -> list[Bulgu]:
    """İkinci tur: klasörde daha önce bulunmuş adları (ve soyadlarını) her yerde arar."""
    bl = _belirtecler(metin)
    tam = {tuple(a.split()): a for a in tanima.adlar}
    uzunluklar = sorted({len(t) for t in tam}, reverse=True)
    ek: list[Bulgu] = []
    i = 0
    while i < len(bl):
        bulundu = False
        for n in uzunluklar:
            if i + n <= len(bl) and tuple(b.kucuk for b in bl[i:i + n]) in tam:
                son = bl[i + n - 1]
                ek.append(Bulgu(bl[i].bas, son.bas + len(son.ham.rstrip(_NOKTALAMA)), "AD",
                                tam[tuple(b.kucuk for b in bl[i:i + n])]))
                i += n
                bulundu = True
                break
        if bulundu:
            continue
        if (bl[i].kucuk in tanima.soyadlar or bl[i].kucuk in tanima.ilk_adlar) and AD_KELIME.match(bl[i].cekirdek):
            ek.append(Bulgu(bl[i].bas, bl[i].bas + len(bl[i].ham.rstrip(_NOKTALAMA)), "AD", ""))
        i += 1
    return bulgular + ek


def metin_anonimlestir(metin: str, tanima: Tanima, bulgular: list[Bulgu] | None = None) -> tuple[str, list[Bulgu]]:
    if bulgular is None:
        bulgular = tani_bilinen(metin, tanima, tani(metin, tanima))
    sirali = _birlestir(bulgular)
    out, son = [], 0
    for b in sirali:
        out.append(metin[son:b.bas])
        out.append(_etiket(b, tanima))
        son = b.son
    out.append(metin[son:])
    return "".join(out), sirali


def _etiket(b: Bulgu, tanima: Tanima) -> str:
    if b.tur == "AD":
        return tanima.adlar.get(b.anahtar, "KISI") if b.anahtar else "KISI"
    return f"[{ETIKET.get(b.tur, 'GIZLI')}]"


def _birlestir(bulgular: list[Bulgu]) -> list[Bulgu]:
    sirali = sorted(bulgular, key=lambda b: (b.bas, -b.son))
    out: list[Bulgu] = []
    for b in sirali:
        if out and b.bas < out[-1].son:
            if b.son > out[-1].son:
                out[-1] = Bulgu(out[-1].bas, b.son, out[-1].tur, out[-1].anahtar)
            continue
        out.append(b)
    return out


# ---------------------------------------------------------------- kelime kutuları
@dataclass
class Kelime:
    metin: str
    kutu: tuple[float, float, float, float]
    satir: tuple


def _kelimelerden_metin(kelimeler: list[Kelime]) -> tuple[str, list[tuple[int, int]]]:
    parcalar, konumlar, poz, onceki = [], [], 0, None
    for k in kelimeler:
        if onceki is not None:
            ayrac = " " if k.satir == onceki else "\n"
            parcalar.append(ayrac)
            poz += 1
        konumlar.append((poz, poz + len(k.metin)))
        parcalar.append(k.metin)
        poz += len(k.metin)
        onceki = k.satir
    return "".join(parcalar), konumlar


def _karartilacak_kutular(kelimeler: list[Kelime], tanima: Tanima, ilk_tur: bool, sayac: dict):
    """(kutu, etiket) listesi. Aynı satırdaki ardışık kelimeler tek kutuda birleşir."""
    metin, konumlar = _kelimelerden_metin(kelimeler)
    bulgular = tani(metin, tanima)
    if ilk_tur:
        return []
    bulgular = _birlestir(tani_bilinen(metin, tanima, bulgular))
    kutular = []
    for b in bulgular:
        sayac[b.tur] = sayac.get(b.tur, 0) + 1
        grup, grup_satir = None, None
        for k, (s, e) in zip(kelimeler, konumlar):
            if s < b.son and e > b.bas:
                if grup is not None and k.satir == grup_satir:
                    grup = (min(grup[0], k.kutu[0]), min(grup[1], k.kutu[1]),
                            max(grup[2], k.kutu[2]), max(grup[3], k.kutu[3]))
                else:
                    if grup is not None:
                        kutular.append((grup, _etiket(b, tanima)))
                    grup, grup_satir = k.kutu, k.satir
        if grup is not None:
            kutular.append((grup, _etiket(b, tanima)))
    return kutular


def _ocr_kelimeler(img, ayar: dict, kok: Path) -> tuple[list[Kelime], float]:
    import pytesseract

    from .okuyucu import _tesseract_ayarla

    _tesseract_ayarla(ayar, kok)
    dil = (ayar.get("ocr") or {}).get("dil", "tur")
    v = pytesseract.image_to_data(img.convert("L"), lang=dil, config="--psm 6",
                                  output_type=pytesseract.Output.DICT)
    out, guv = [], []
    for i, w in enumerate(v["text"]):
        if not str(w).strip():
            continue
        x, y, g, h = v["left"][i], v["top"][i], v["width"][i], v["height"][i]
        out.append(Kelime(str(w), (x, y, x + g, y + h), (v["block_num"][i], v["par_num"][i], v["line_num"][i])))
        if float(v["conf"][i]) >= 0:
            guv.append(float(v["conf"][i]))
    return out, (sum(guv) / len(guv) if guv else 0.0)


def _goruntu_kararti(img, kutular, pay: int = 3):
    from PIL import ImageDraw, ImageFont

    img = img.convert("RGB")
    d = ImageDraw.Draw(img)
    for (x0, y0, x1, y1), etiket in kutular:
        d.rectangle([x0 - pay, y0 - pay, x1 + pay, y1 + pay], fill=(0, 0, 0))
        try:
            yazi = ImageFont.load_default(size=max(8, int((y1 - y0) * 0.8)))
        except TypeError:  # eski Pillow
            yazi = ImageFont.load_default()
        d.text((x0 + 2, y0), etiket, fill=(255, 255, 255), font=yazi)
    return img


# ---------------------------------------------------------------- dosya türleri
@dataclass
class DosyaRaporu:
    kaynak: str
    hedef: str
    yontem: str
    sayac: dict = field(default_factory=dict)
    uyarilar: list[str] = field(default_factory=list)


def _pdf_islemi(dosya: Path, hedef: Path | None, ayar: dict, kok: Path, tanima: Tanima, ilk_tur: bool,
                rapor: DosyaRaporu | None):
    import pymupdf
    from PIL import Image

    dpi = int((ayar.get("ocr") or {}).get("dpi", 300))
    olcek = dpi / 72
    yontemler, guvenler = set(), []
    with pymupdf.open(dosya) as pdf:
        esik = int((ayar.get("ocr") or {}).get("min_metin_karakter", 200))
        for sayfa in pdf:
            alan = abs(sayfa.rect)
            resimler = sayfa.get_image_info()
            buyuk_resim = any(abs(pymupdf.Rect(r["bbox"]) & sayfa.rect) > 0.5 * alan for r in resimler)
            metin_kel = [Kelime(w[4], tuple(w[:4]), (w[5], w[6])) for w in sayfa.get_text("words")]
            metinli = sum(len(k.metin) for k in metin_kel) >= esik and not buyuk_resim
            sayac = rapor.sayac if rapor else {}
            if metinli:
                yontemler.add("metin")
                kutular = _karartilacak_kutular(metin_kel, tanima, ilk_tur, sayac)
                if ilk_tur:
                    continue
                for a in list(sayfa.annots() or []):
                    sayfa.delete_annot(a)
                for (x0, y0, x1, y1), etiket in kutular:
                    sayfa.add_redact_annot(pymupdf.Rect(x0, y0, x1, y1), text=etiket, fontsize=6,
                                           fill=(0, 0, 0), text_color=(1, 1, 1))
                kucuk = 0
                for r in resimler:  # QR kod, imza, kaşe, barkod gibi küçük resimler
                    sayfa.add_redact_annot(pymupdf.Rect(r["bbox"]), fill=(0, 0, 0))
                    kucuk += 1
                if kucuk:
                    sayac["RESIM"] = sayac.get("RESIM", 0) + kucuk
                sayfa.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS)
                continue
            # taranmış sayfa: görüntüye çevir, OCR'la, kararta, yalnızca görüntü olarak geri koy
            yontemler.add("ocr")
            pix = sayfa.get_pixmap(dpi=dpi)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            ocr_kel, guven = _ocr_kelimeler(img, ayar, kok)
            guvenler.append(guven)
            # taranmış ama altında gizli metin olan PDF'lerde o metni de tanıma kat
            gizli = [Kelime(k.metin, tuple(c * olcek for c in k.kutu), ("g",) + k.satir) for k in metin_kel]
            kutular = _karartilacak_kutular(ocr_kel, tanima, ilk_tur, sayac)
            if gizli:
                kutular += _karartilacak_kutular(gizli, tanima, ilk_tur, {})
            if ilk_tur:
                continue
            img = _goruntu_kararti(img, kutular)
            tampon = io.BytesIO()
            img.convert("L").save(tampon, format="JPEG", quality=82)
            for a in list(sayfa.annots() or []):
                sayfa.delete_annot(a)
            sayfa.add_redact_annot(sayfa.rect, fill=(1, 1, 1))
            sayfa.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_REMOVE,
                                   graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED,
                                   text=pymupdf.PDF_REDACT_TEXT_REMOVE)
            sayfa.insert_image(sayfa.rect, stream=tampon.getvalue())
        if ilk_tur:
            return
        pdf.scrub(attached_files=True, clean_pages=True, embedded_files=True, hidden_text=True,
                  javascript=True, metadata=True, redactions=True, redact_images=0, remove_links=True,
                  reset_fields=True, reset_responses=True, thumbnails=True, xml_metadata=True)
        pdf.set_metadata({})
        hedef.parent.mkdir(parents=True, exist_ok=True)
        pdf.save(hedef, garbage=4, deflate=True, clean=True)
    if rapor:
        rapor.yontem = "+".join(sorted(yontemler)) or "-"
        if guvenler and min(guvenler) < 70:
            rapor.uyarilar.append(f"OCR güveni düşük (%{min(guvenler):.0f}): karartmaları gözle kontrol edin")
        if "ocr" in yontemler:
            rapor.uyarilar.append("Taranmış sayfa: el yazısı, imza, kaşe ve QR kodları ayrıca kontrol edin")


def _goruntu_islemi(dosya: Path, hedef: Path | None, ayar: dict, kok: Path, tanima: Tanima, ilk_tur: bool,
                    rapor: DosyaRaporu | None):
    from PIL import Image, ImageSequence

    sayfalar, guvenler = [], []
    with Image.open(dosya) as im:
        for s in ImageSequence.Iterator(im):
            img = s.copy()
            kel, g = _ocr_kelimeler(img, ayar, kok)
            guvenler.append(g)
            kutular = _karartilacak_kutular(kel, tanima, ilk_tur, rapor.sayac if rapor else {})
            if not ilk_tur:
                sayfalar.append(_goruntu_kararti(img, kutular).convert("L"))
    if ilk_tur:
        return
    hedef.parent.mkdir(parents=True, exist_ok=True)
    # Görüntüler PDF olarak kaydedilir: EXIF/konum bilgisi taşımaz
    sayfalar[0].save(hedef, format="PDF", save_all=True, append_images=sayfalar[1:], resolution=300)
    if rapor:
        rapor.yontem = "ocr"
        rapor.uyarilar.append("Taranmış görüntü: el yazısı, imza, kaşe ve QR kodları ayrıca kontrol edin")
        if guvenler and min(guvenler) < 70:
            rapor.uyarilar.append(f"OCR güveni düşük (%{min(guvenler):.0f})")


EXCEL_HASSAS_BASLIK = [
    (re.compile(r"ad[ıi]?\s*[-/]?\s*soyad|isim|malik|hissedar|mirasç|vekil|avukat|ilgili kişi|alıcı ad|"
                r"hesap sahibi|baba ad|ana ad|anne ad"), "AD"),
    (re.compile(r"(?<![a-zçğıöşü])(t\.?\s?c\.?|tckn|kimlik)(?![a-zçğıöşü])|vergi no|vkn"), "TCKN"),
    (re.compile(r"adres|ikamet"), "ADRES"),
    (re.compile(r"telefon|(?<![a-zçğıöşü])tel(?![a-zçğıöşü])|gsm|cep"), "TEL"),
    (re.compile(r"e-?posta|e-?mail|mail"), "EPOSTA"),
    (re.compile(r"iban|hesap no"), "IBAN"),
    (re.compile(r"doğum"), "KIMLIK"),
]


def _excel_hassas_sutunlar(ws) -> dict[int, str]:
    out = {}
    for satir in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 10)):
        for h in satir:
            if isinstance(h.value, str) and len(h.value) <= 60:
                b = tr_kucuk(h.value)
                for rx, tur in EXCEL_HASSAS_BASLIK:
                    if rx.search(b):
                        out.setdefault(h.column, tur)
                        break
    return out


def _excel_islemi(dosya: Path, hedef: Path | None, tanima: Tanima, ilk_tur: bool, rapor: DosyaRaporu | None):
    from openpyxl import load_workbook

    wb = load_workbook(dosya, keep_vba=dosya.suffix.lower() == ".xlsm")
    sayac = rapor.sayac if rapor else {}
    for ws in wb.worksheets:
        hassas = _excel_hassas_sutunlar(ws)
        baslik_sonu = 0
        for satir in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 10)):
            if any(c.column in hassas and isinstance(c.value, str) and tr_kucuk(c.value) and
                   any(rx.search(tr_kucuk(c.value)) for rx, _ in EXCEL_HASSAS_BASLIK) for c in satir):
                baslik_sonu = satir[0].row
        for satir in ws.iter_rows():
            for c in satir:
                v = c.value
                if v is None or (isinstance(v, str) and v.startswith("=")):
                    continue
                tur = hassas.get(c.column) if c.row > baslik_sonu else None
                if tur and isinstance(v, (str, int)) and str(v).strip():
                    if tur == "AD" and isinstance(v, str):
                        parcalar = [p.strip() for p in re.split(r"[,;\n]|\s+ve\s+", v) if p.strip()]
                        anahtarlar = [tanima.ad_ekle(p.split()) for p in parcalar if not str(p).isdigit()]
                        yeni = ", ".join(tanima.adlar[a] for a in anahtarlar if a) or "KISI"
                    elif tur == "AD":
                        continue
                    else:
                        yeni = f"[{ETIKET.get(tur, 'GIZLI')}]"
                    if not ilk_tur:
                        c.value = yeni
                        sayac[tur] = sayac.get(tur, 0) + 1
                    continue
                if isinstance(v, int) and tckn_gecerli(str(v)):
                    if not ilk_tur:
                        c.value = "[TC-NO]"
                        sayac["TCKN"] = sayac.get("TCKN", 0) + 1
                    continue
                if isinstance(v, str):
                    bulgular = tani(v, tanima)
                    if ilk_tur:
                        continue
                    yeni, bul = metin_anonimlestir(v, tanima, tani_bilinen(v, tanima, bulgular))
                    if bul:
                        c.value = yeni
                        for b in bul:
                            sayac[b.tur] = sayac.get(b.tur, 0) + 1
                if c.comment is not None and not ilk_tur:
                    c.comment = None
    if ilk_tur:
        wb.close()
        return
    p = wb.properties
    p.creator = p.lastModifiedBy = p.title = p.subject = p.description = p.keywords = None
    hedef.parent.mkdir(parents=True, exist_ok=True)
    wb.save(hedef)
    if rapor:
        rapor.yontem = "excel"


# ---------------------------------------------------------------- klasör
def hedef_klasor(kaynak: Path) -> Path:
    return kaynak.parent / f"{kaynak.name}_ANONIM"


def _guvenli_ad(goreli: Path, tanima: Tanima, yeni_uz: str | None = None) -> Path:
    parcalar = []
    for n, p in enumerate(goreli.parts):
        son = n == len(goreli.parts) - 1
        govde, uz = (Path(p).stem, Path(p).suffix) if son else (p, "")
        yeni, _ = metin_anonimlestir(govde, tanima)
        parcalar.append(re.sub(r'[<>:"/\\|?*\[\]]', "", yeni) + uz)
    out = Path(*parcalar)
    return out.with_suffix(yeni_uz) if yeni_uz else out


def anonimlestir(kaynak: Path, ayar: dict, kok: Path, bildir=print, hedef: Path | None = None) -> Path:
    kaynak = Path(kaynak)
    hedef = Path(hedef) if hedef else hedef_klasor(kaynak)
    if hedef.exists() and any(hedef.iterdir()):
        raise RuntimeError(f"Hedef klasör boş değil: {hedef}\nEski kopyayı silin veya başka bir yere taşıyın.")
    dosyalar = sorted(p for p in kaynak.rglob("*") if p.is_file() and hedef not in p.parents
                      and not p.name.startswith("~$"))
    tanima = Tanima()
    destekli = [p for p in dosyalar if p.suffix.lower() in PDF_UZ | GORUNTU_UZ | EXCEL_UZ]
    atlanan = [p for p in dosyalar if p not in destekli]

    def isle(p: Path, ilk_tur: bool, rapor=None, hedef_yol=None):
        uz = p.suffix.lower()
        if uz in PDF_UZ:
            _pdf_islemi(p, hedef_yol, ayar, kok, tanima, ilk_tur, rapor)
        elif uz in GORUNTU_UZ:
            _goruntu_islemi(p, hedef_yol, ayar, kok, tanima, ilk_tur, rapor)
        else:
            _excel_islemi(p, hedef_yol, tanima, ilk_tur, rapor)

    # 1. tur: tüm belgelerdeki adları topla (Excel önce: tablolardaki ad sütunları en güvenilir kaynak)
    sira = sorted(destekli, key=lambda p: (p.suffix.lower() not in EXCEL_UZ, str(p)))
    for n, p in enumerate(sira, 1):
        bildir(f"[1/2] Taranıyor ({n}/{len(sira)}): {p.relative_to(kaynak)}")
        try:
            isle(p, True)
        except Exception as e:
            bildir(f"   UYARI: okunamadı: {e}")
    # 2. tur: kararta ve kaydet
    raporlar: list[DosyaRaporu] = []
    for n, p in enumerate(sira, 1):
        goreli = p.relative_to(kaynak)
        yeni_uz = ".pdf" if p.suffix.lower() in GORUNTU_UZ else None
        h = hedef / _guvenli_ad(goreli, tanima, yeni_uz)
        r = DosyaRaporu(str(goreli), str(h.relative_to(hedef)), "")
        bildir(f"[2/2] Karartılıyor ({n}/{len(sira)}): {goreli}")
        try:
            isle(p, False, r, h)
        except Exception as e:
            r.yontem = "HATA"
            r.uyarilar.append(f"Kopya oluşturulamadı: {e}")
            if h.exists():
                h.unlink()
        raporlar.append(r)
    for p in atlanan:
        raporlar.append(DosyaRaporu(str(p.relative_to(kaynak)), "", "kopyalanmadı",
                                    uyarilar=["Desteklenmeyen dosya türü, güvenlik için kopyalanmadı"]))
    yol = _rapor_yaz(raporlar, hedef, len(tanima.adlar))
    bildir(f"Bitti. {sum(1 for r in raporlar if r.hedef and r.yontem != 'HATA')} dosyanın anonim kopyası: {hedef}")
    bildir(f"Özet: {yol.name}. Paylaşmadan önce kopyaları açıp gözle kontrol edin.")
    return hedef


def _rapor_yaz(raporlar: list[DosyaRaporu], hedef: Path, kisi_sayisi: int) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Font

    hedef.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Anonimleştirme"
    turler = ["AD", "TCKN", "IBAN", "TEL", "EPOSTA", "ADRES", "KIMLIK", "KOD", "RESIM"]
    adlar = {"AD": "Ad-soyad", "TCKN": "TC/Vergi no", "IBAN": "IBAN", "TEL": "Telefon", "EPOSTA": "E-posta",
             "ADRES": "Adres", "KIMLIK": "Doğum/baba adı vb.", "KOD": "Doğrulama/hesap kodu", "RESIM": "Resim (QR/imza)"}
    ws.append(["Kaynak dosya", "Anonim kopya", "Yöntem"] + [adlar[t] for t in turler] + ["Uyarı"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for r in raporlar:
        ws.append([r.kaynak, r.hedef, r.yontem] + [r.sayac.get(t, 0) for t in turler] + ["; ".join(r.uyarilar)])
    ws.append([])
    ws.append([f"Bulunan farklı kişi sayısı: {kisi_sayisi}. Bu dosyada karartılan değerlerin kendisi yazılmaz."])
    ws.append(["Ad-soyad tanıma %100 değildir. Kopyaları paylaşmadan önce her sayfayı gözle kontrol edin."])
    for col, gen in zip("ABCDEFGHIJKLM", [45, 45, 12] + [11] * 9 + [70]):
        ws.column_dimensions[col].width = gen
    yol = hedef / "_Anonimlestirme_Ozeti.xlsx"
    wb.save(yol)
    return yol
