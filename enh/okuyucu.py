"""Rapor dosyalarını metne çevirir.

Önce PDF'in metin katmanı denenir; metin yoksa (taranmış evrak) sayfa görüntüye
çevrilip Tesseract ile Türkçe OCR yapılır. JPG/PNG/TIFF dosyaları doğrudan OCR'a gider.
Hiçbir veri bilgisayar dışına gönderilmez.
"""
from __future__ import annotations

import io
import os
import shutil
from dataclasses import dataclass, field
from pathlib import Path

GORUNTU_UZANTILARI = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp"}

# OCR yavaştır (sayfa başına birkaç saniye). Okunan metin, hat klasörünün _ENH_Kontrol klasöründe
# dosyanın içerik özetiyle saklanır; aynı dosya (ör. dağıtımda okunup taşınan) tekrar OCR'lanmaz.
ONBELLEK: dict = {"klasor": None}


def onbellek_ayarla(klasor: Path | None) -> None:
    ONBELLEK["klasor"] = Path(klasor) if klasor else None


def _onbellek_yolu(dosya: Path, ayar: dict) -> Path | None:
    import hashlib
    import json

    kl = ONBELLEK.get("klasor")
    if not kl:
        return None
    ocr = ayar.get("ocr") or {}
    h = hashlib.sha1(Path(dosya).read_bytes())
    h.update(json.dumps([ocr.get("dil"), ocr.get("dpi"), ocr.get("min_metin_karakter")]).encode())
    return kl / f"{h.hexdigest()}.json"


def onbellege_yaz(dosya: Path, ayar: dict, metin: str, yontem: str, guven: float | None) -> None:
    import json

    y = _onbellek_yolu(dosya, ayar)
    if y:
        y.parent.mkdir(parents=True, exist_ok=True)
        y.write_text(json.dumps({"metin": metin, "yontem": yontem, "guven": guven}, ensure_ascii=False), encoding="utf-8")


@dataclass
class OkunanBelge:
    dosya: Path
    metin: str
    yontem: str  # "metin-katmani" | "ocr" | "karma"
    ocr_guven: float | None = None  # 0-100 arası ortalama kelime güveni
    uyarilar: list[str] = field(default_factory=list)


def _tesseract_ayarla(ayar: dict, kok: Path) -> None:
    import pytesseract

    yol = (ayar.get("ocr") or {}).get("tesseract_yolu") or ""
    aday = (kok / yol) if yol and not os.path.isabs(yol) else Path(yol) if yol else None
    if aday and aday.exists():
        pytesseract.pytesseract.tesseract_cmd = str(aday)
        tessdata = aday.parent / "tessdata"
        if tessdata.exists():
            os.environ.setdefault("TESSDATA_PREFIX", str(tessdata))
    elif not shutil.which("tesseract"):
        raise RuntimeError(
            "Tesseract bulunamadı. ayarlar.yaml içindeki 'tesseract_yolu' ayarını kontrol edin."
        )


def _ocr_goruntu(img, dil: str) -> tuple[str, float]:
    import pytesseract

    img = img.convert("L")  # gri ton, OCR için daha kararlı
    veri = pytesseract.image_to_data(
        img, lang=dil, config="--psm 6", output_type=pytesseract.Output.DICT
    )
    guvenler = [float(c) for c, w in zip(veri["conf"], veri["text"]) if w.strip() and float(c) >= 0]
    metin = pytesseract.image_to_string(img, lang=dil, config="--psm 6")
    return metin, (sum(guvenler) / len(guvenler) if guvenler else 0.0)


def belge_oku(dosya: Path, ayar: dict, kok: Path) -> OkunanBelge:
    import json

    y = _onbellek_yolu(dosya, ayar)
    if y and y.exists():
        try:
            v = json.loads(y.read_text(encoding="utf-8"))
            return OkunanBelge(dosya, v["metin"], v["yontem"], v.get("guven"))
        except Exception:
            pass
    b = _belge_oku(dosya, ayar, kok)
    if y:
        onbellege_yaz(dosya, ayar, b.metin, b.yontem, b.ocr_guven)
    return b


def _belge_oku(dosya: Path, ayar: dict, kok: Path) -> OkunanBelge:
    ocr = ayar.get("ocr") or {}
    dil = ocr.get("dil", "tur")
    dpi = int(ocr.get("dpi", 300))
    esik = int(ocr.get("min_metin_karakter", 200))
    uz = dosya.suffix.lower()

    if uz in GORUNTU_UZANTILARI:
        from PIL import Image, ImageSequence

        _tesseract_ayarla(ayar, kok)
        parcalar, guvenler = [], []
        with Image.open(dosya) as im:
            for sayfa in ImageSequence.Iterator(im):  # çok sayfalı TIFF desteği
                m, g = _ocr_goruntu(sayfa.copy(), dil)
                parcalar.append(m)
                guvenler.append(g)
        return OkunanBelge(dosya, "\n".join(parcalar), "ocr", sum(guvenler) / len(guvenler))

    if uz != ".pdf":
        raise ValueError(f"Desteklenmeyen dosya türü: {dosya.name}")

    import pymupdf
    from PIL import Image

    parcalar, guvenler, yontemler = [], [], set()
    with pymupdf.open(dosya) as pdf:
        for sayfa in pdf:
            metin = sayfa.get_text("text") or ""
            if len(metin.strip()) >= esik:
                parcalar.append(metin)
                yontemler.add("metin-katmani")
                continue
            _tesseract_ayarla(ayar, kok)
            pix = sayfa.get_pixmap(dpi=dpi)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            m, g = _ocr_goruntu(img, dil)
            parcalar.append(m)
            guvenler.append(g)
            yontemler.add("ocr")
    yontem = "karma" if len(yontemler) > 1 else (yontemler.pop() if yontemler else "metin-katmani")
    guven = sum(guvenler) / len(guvenler) if guvenler else None
    return OkunanBelge(dosya, "\n".join(parcalar), yontem, guven)
