"""Uçtan uca akış: raporları oku -> ayrıştır -> eşleştir -> kontrol et -> Excel yaz."""
from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path
from typing import Callable

import yaml

from .ayristirici import rapor_ayristir
from .excel_cikti import kontrol_raporu_yaz, odeme_emri_yaz
from .kontrol import dosyayi_kontrol_et, liste_oku, makul_aralik_kontrolu, raporlari_grupla
from .okuyucu import GORUNTU_UZANTILARI, belge_oku

# .exe olarak çalışırken ayarlar.yaml ve tesseract\ klasörü .exe'nin yanında aranır
KOK = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent.parent


def ayar_yukle(yol: Path | None = None) -> dict:
    with open(yol or KOK / "ayarlar.yaml", encoding="utf-8") as f:
        return yaml.safe_load(f)


def kontrol_calistir(liste: Path, rapor_klasoru: Path, cikti: Path, ayar: dict,
                     bildir: Callable[[str], None] = print) -> Path:
    df = liste_oku(liste, ayar)
    if df.attrs.get("eksik_sutunlar"):
        bildir("UYARI: Listede bulunamayan sütunlar: " + ", ".join(df.attrs["eksik_sutunlar"]))
    dosyalar = sorted(p for p in Path(rapor_klasoru).rglob("*")
                      if p.suffix.lower() in GORUNTU_UZANTILARI | {".pdf"})
    if not dosyalar:
        raise FileNotFoundError(f"{rapor_klasoru} içinde PDF/görüntü rapor bulunamadı")
    kayit = cikti / "Okuma_Kayitlari"
    kayit.mkdir(parents=True, exist_ok=True)
    raporlar = []
    for i, p in enumerate(dosyalar, 1):
        bildir(f"[{i}/{len(dosyalar)}] Okunuyor: {p.name}")
        try:
            belge = belge_oku(p, ayar, KOK)
        except Exception as e:  # tek rapor hatası tüm işi durdurmasın
            bildir(f"   HATA: {e}")
            continue
        (kayit / f"{p.stem}.txt").write_text(belge.metin, encoding="utf-8")
        r = rapor_ayristir(belge.metin, p.name, ayar)
        r.okuma_yontemi, r.ocr_guven = belge.yontem, belge.ocr_guven
        bildir(f"   {r.rapor_turu} raporu, {r.dava_turu}, esas {r.get('esas_no')}, "
               f"{r.get('ada')}/{r.get('parsel')}, okuma: {belge.yontem}"
               + (f" (güven %{belge.ocr_guven:.0f})" if belge.ocr_guven is not None else ""))
        raporlar.append(r)
    sonuclar = raporlari_grupla(raporlar)
    for s in sonuclar:
        dosyayi_kontrol_et(s, df, ayar)
    makul_aralik_kontrolu(sonuclar, ayar)
    yol = kontrol_raporu_yaz(sonuclar, df, cikti / f"Kontrol_Raporu_{dt.date.today():%Y%m%d}.xlsx")
    sayac = {}
    for s in sonuclar:
        sayac[s.durum] = sayac.get(s.durum, 0) + 1
    bildir("Sonuç: " + ", ".join(f"{k}: {v}" for k, v in sayac.items()))
    bildir(f"Kontrol raporu: {yol}")
    return yol


def odeme_emri_calistir(kontrol_raporu: Path, liste: Path, cikti: Path, ayar: dict,
                        bildir: Callable[[str], None] = print):
    odeme, guncel, n = odeme_emri_yaz(kontrol_raporu, liste, ayar, cikti)
    bildir(f"{n} onaylı dosya işlendi.")
    bildir(f"Ödeme emri: {odeme}")
    bildir(f"Güncel ana liste: {guncel}")
    return odeme, guncel
