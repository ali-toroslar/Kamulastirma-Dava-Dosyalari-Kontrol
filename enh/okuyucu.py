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
