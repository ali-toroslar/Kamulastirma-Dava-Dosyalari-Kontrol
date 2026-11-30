"""Tek PDF içinde toplu taranmış belgeleri (ör. 20 davanın bilirkişi raporu) belge belge ayırır.

Her sayfa okunur (metin katmanı ya da OCR) ve yeni bir belgenin başlayıp başlamadığına bakılır:
  - sayfa numarası 1 ise ("Sayfa 1", "2026 / 144 E. 1") yeni belge,
  - sayfa numarası 1'den büyükse önceki belgenin devamı,
  - numara yoksa: sayfanın başında belge başlığı (Hakimliğine, Bilirkişi Raporu, Muhtıra,
    Gerekçeli Karar, Dekont...) varsa ya da başlıktaki esas no önceki sayfadan farklıysa yeni belge.
Parçalar ayrı PDF olarak kaydedilir; orijinal dosya silinmez.
"""
from __future__ import annotations

import io
import re
from pathlib import Path

from .ayristirici import bosluk_sade, tr_kucuk

BASLIKLAR = ["hakimliğine", "hâkimliğine", "mahkemesi'ne", "mahkemesi’ne", "mahkemesine", "bilirkişi raporu",
             "bilirkişi heyet raporu", "bilirkişi heyeti raporu", "muhtıra", "gerekçeli karar", "dekont",
             "ödeme yazısı", "müzekkere"]


def sayfa_metinleri(dosya: Path, ayar: dict, kok: Path, bildir=None) -> tuple[list[str], list[float]]:
    """PDF'in her sayfasının metni (metin katmanı yetersizse OCR) ve OCR güvenleri."""
    import pymupdf
    from PIL import Image

    from .okuyucu import _ocr_goruntu, _tesseract_ayarla

    ocr = ayar.get("ocr") or {}
    esik = int(ocr.get("min_metin_karakter", 200))
    out, guvenler = [], []
    with pymupdf.open(dosya) as pdf:
        for sayfa in pdf:
            if bildir and len(pdf) > 3:
                bildir(f"      sayfa {sayfa.number + 1}/{len(pdf)}")
            metin = sayfa.get_text("text") or ""
            if len(metin.strip()) >= esik:
                out.append(metin)
                continue
            _tesseract_ayarla(ayar, kok)
            img = Image.open(io.BytesIO(sayfa.get_pixmap(dpi=int(ocr.get("dpi", 300))).tobytes("png")))
            m, g = _ocr_goruntu(img, ocr.get("dil", "tur"))
            out.append(m if len(m.strip()) > len(metin.strip()) else metin)
            guvenler.append(g)
    return out, guvenler


def _sayfa_no(kucuk: str) -> int | None:
    bul = re.findall(r"sayfa\s*:?\s*(\d{1,3})(?:\s*/\s*\d{1,3})?\b", kucuk)
    if bul:
        return int(bul[-1])
    m = re.search(r"\d{4}\s*/\s*\d+\s*e\.?\s+(\d{1,3})\b", kucuk[:250])
    return int(m.group(1)) if m else None


def _baslik_esas(kucuk: str) -> str:
    m = re.search(r"(\d{4})\s*/\s*(\d+)", kucuk[:300])
    return f"{m.group(1)}/{int(m.group(2))}" if m else ""


def belge_baslangiclari(metinler: list[str]) -> list[int]:
    """Yeni belgenin başladığı sayfa indeksleri (0 her zaman başlangıçtır)."""
    starts = [0] if metinler else []
    onceki_esas = None
    for i, metin in enumerate(metinler):
        k = tr_kucuk(bosluk_sade(metin))
        esas = _baslik_esas(k)
        if i:
            no = _sayfa_no(k)
            if no == 1:
                starts.append(i)
            elif no is None:
                bas = k[:500]
                if any(b in bas for b in BASLIKLAR) or (esas and onceki_esas and esas != onceki_esas):
                    starts.append(i)
        onceki_esas = esas or onceki_esas
    return starts


def bol(dosya: Path, metinler: list[str], hedef_klasor: Path) -> list[tuple[Path, str]]:
    """Belgeleri ayrı PDF'lere yazar. Tek belgeyse boş liste döner. [(parça yolu, parça metni)]"""
    import pymupdf

    starts = belge_baslangiclari(metinler)
    if len(starts) < 2:
        return []
    hedef_klasor.mkdir(parents=True, exist_ok=True)
    sinirlar = starts + [len(metinler)]
    out = []
    with pymupdf.open(dosya) as pdf:
        for n, (a, b) in enumerate(zip(sinirlar, sinirlar[1:]), 1):
            yeni = pymupdf.open()
            yeni.insert_pdf(pdf, from_page=a, to_page=b - 1)
            yol = hedef_klasor / f"{dosya.stem} - parça {n:02d} (s.{a + 1}-{b}).pdf"
            yeni.save(yol, garbage=3, deflate=True)
            yeni.close()
            out.append((yol, "\n".join(metinler[a:b])))
    return out
