"""Hat klasörünü tarar: <Hat>\\<ID NO>\\<27.Madde|10.Madde>\\<belgeler>.

Her (ID, madde) bir "dava dosyası"dır. Belgelerin türü dosya adından anlaşılır
(Bilirkişi Raporu, Muhtıra / Ödeme Yazısı, Dekont, Gerekçeli Karar).
"""
from __future__ import annotations

import hashlib
import re
from dataclasses import dataclass, field
from pathlib import Path

from .ayristirici import SAYI, bosluk_sade, ocr_duzelt, sayi_coz, tr_kucuk
from .okuyucu import GORUNTU_UZANTILARI

BELGE_UZANTILARI = GORUNTU_UZANTILARI | {".pdf"}


@dataclass
class DavaKlasoru:
    id_no: str
    madde: str  # "acele" | "md10"
    yol: Path
    belgeler: dict = field(default_factory=dict)  # tür -> [Path]

    @property
    def rapor_ozeti(self) -> str:
        """Bilirkişi raporu dosyalarının içerik özeti: rapor değişirse (ek rapor) değişir."""
        h = hashlib.sha1()
        for p in sorted(self.belgeler.get("rapor", [])):
            h.update(p.name.encode("utf-8"))
            h.update(p.read_bytes())
        return h.hexdigest()[:16]

    @property
    def karar_ozeti(self) -> str:
        h = hashlib.sha1()
        for p in sorted(self.belgeler.get("karar", [])):
            h.update(p.read_bytes())
        return h.hexdigest()[:16]

    @property
    def dekont_var(self) -> bool:
        return bool(self.belgeler.get("dekont"))


def _madde_bul(ad: str, ayar: dict) -> str | None:
    a = tr_kucuk(ad).replace(" ", "")
    for madde, adlar in ayar["klasor"]["madde_klasorleri"].items():
        if any(a == x.replace(" ", "") or a.startswith(x.replace(" ", "") + ".") for x in adlar):
            return madde
    m = re.match(r"(\d+)", a)
    if m:
        return {"27": "acele", "10": "md10"}.get(m.group(1))
    return None


def belge_turu(ad: str, ayar: dict) -> str | None:
    a = tr_kucuk(ad)
    for tur, kelimeler in ayar["klasor"]["belge_turleri"].items():
        if any(k in a for k in kelimeler):
            return tur
    return None


def _ek_no(p: Path) -> int:
    m = re.search(r"\((\d+)\)\s*$", p.stem)
    return int(m.group(1)) if m else 1


def hat_tara(hat: Path, ayar: dict) -> tuple[list[DavaKlasoru], list[str]]:
    """Dönen: dava klasörleri ve kullanıcıya gösterilecek notlar."""
    calisma = ayar["klasor"].get("calisma_klasoru", "_ENH_Kontrol")
    davalar, notlar = [], []
    for id_kl in sorted(p for p in Path(hat).iterdir() if p.is_dir() and p.name != calisma):
        id_no = id_kl.name.strip()
        for madde_kl in sorted(p for p in id_kl.iterdir() if p.is_dir()):
            madde = _madde_bul(madde_kl.name, ayar)
            if madde is None:
                continue  # 8.Madde (uzlaşma) vb. kapsam dışı
            d = DavaKlasoru(id_no, madde, madde_kl)
            for f in sorted(madde_kl.rglob("*")):
                if f.is_file() and f.suffix.lower() in BELGE_UZANTILARI:
                    tur = belge_turu(f.name, ayar)
                    if tur:
                        d.belgeler.setdefault(tur, []).append(f)
            # Ek rapor ("1 Bilirkişi Raporu (2).pdf") önce okunur ki güncel değerler esas alınsın
            d.belgeler.get("rapor", []).sort(key=_ek_no, reverse=True)
            if not d.belgeler.get("rapor") and not d.belgeler.get("karar"):
                notlar.append(f"ID {id_no} / {madde_kl.name}: bilirkişi raporu veya karar yok, atlandı")
                continue
            davalar.append(d)
    return davalar, notlar


def odeme_yazisi_ayristir(metin: str, ayar: dict) -> dict:
    """Muhtıra / ödeme yazısından banka, IBAN ve istenen tutarı okur."""
    duz = bosluk_sade(ocr_duzelt(metin))
    kucuk = tr_kucuk(duz)
    sonuc = {}
    for alan, desenler in (ayar.get("yazi_desenleri") or {}).items():
        for d in desenler:
            d = d.replace("{SAYI}", SAYI)
            hedef = kucuk if alan == "tutar" else duz
            m = re.search(tr_kucuk(d) if alan == "tutar" else d, hedef)
            if m:
                v = m.group(1)
                sonuc[alan] = sayi_coz(v) if alan == "tutar" else re.sub(r"\s+", " ", v).strip()
                break
    m = re.search(r"(\d+)\s*g[üu]nl[üu]k\s+s[üu]re", kucuk)
    if m:
        sonuc["sure_gun"] = int(m.group(1))
    tarihler = re.findall(r"\b(\d{2}[./]\d{2}[./]\d{4})\b", duz)
    if tarihler:
        sonuc["tarih"] = tarihler[-1].replace("/", ".")
    if re.search(r"vadeli\s+hesab", kucuk):
        sonuc["vadeli"] = True
    if "iban" in sonuc:
        sonuc["iban"] = re.sub(r"\s", "", sonuc["iban"]).upper()
    return sonuc
