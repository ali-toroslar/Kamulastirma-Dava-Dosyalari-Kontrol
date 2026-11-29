"""Uçtan uca akış.

1. kontrol_calistir: hat klasörünü tarar, YALNIZCA yeni (veya raporu değişmiş) dava dosyalarını okur,
   tablo ile karşılaştırır, Kontrol_Raporu üretir. Daha önce işlenenler "Atlananlar" sayfasında listelenir.
2. isle_calistir: kontrol raporunda "E" ile onaylananları tabloya yazar (yedek alarak), ödeme emri üretir
   ve işlem kaydına ekler. Aynı dosya ikinci kez işlenemez.
"""
from __future__ import annotations

import datetime as dt
import sys
from pathlib import Path
from typing import Callable

import yaml

from .ayristirici import RaporBilgisi, rapor_ayristir, sayi_coz
from .excel_cikti import kontrol_raporu_yaz, odeme_emri_yaz, ozet_oku
from .kayit import IslemKaydi
from .klasor import DavaKlasoru, hat_tara, odeme_yazisi_ayristir
from .kontrol import UYARI, UYGUN, UYGUN_DEGIL, DosyaSonucu, Kontrol, dosyayi_kontrol_et, makul_aralik_kontrolu
from .okuyucu import belge_oku
from .tablo import tablo_oku, tabloya_yaz

# .exe olarak çalışırken ayarlar.yaml ve tesseract\ klasörü .exe'nin yanında aranır
KOK = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent.parent
MADDE_AD = {"acele": "27 (Acele)", "md10": "10 (Bedel)"}


def ayar_yukle(yol: Path | None = None) -> dict:
    with open(yol or KOK / "ayarlar.yaml", encoding="utf-8") as f:
        return yaml.safe_load(f)


def calisma_klasoru(hat: Path, ayar: dict) -> Path:
    return Path(hat) / ayar["klasor"].get("calisma_klasoru", "_ENH_Kontrol")


def son_kontrol_raporu(hat: Path, ayar: dict) -> Path:
    raporlar = sorted((calisma_klasoru(hat, ayar) / "Kontrol_Raporlari").glob("Kontrol_Raporu_*.xlsx"))
    if not raporlar:
        raise FileNotFoundError("Önce kontrol adımını çalıştırın; kontrol raporu bulunamadı.")
    return raporlar[-1]


def _dolu(v) -> bool:
    return v not in (None, "")


def tabloda_bedel_var(satir: dict, madde: str) -> bool:
    if madde == "acele":
        return any(_dolu(satir.get(k)) for k in ("acele_direk_bedeli", "acele_irtifak_bedeli"))
    return any(_dolu(satir.get(k)) for k in ("md10_direk_bedeli", "md10_irtifak_bedeli", "md10_fark"))


def _metin(dosyalar: list[Path], ayar: dict, kayit_kl: Path, onek: str, bildir) -> tuple[str, list]:
    parcalar, guvenler = [], []
    for p in dosyalar:
        b = belge_oku(p, ayar, KOK)
        parcalar.append(b.metin)
        if b.ocr_guven is not None:
            guvenler.append(b.ocr_guven)
        (kayit_kl / f"{onek}_{p.stem}.txt").write_text(b.metin, encoding="utf-8")
        bildir(f"   {p.name}: {b.yontem}" + (f" (OCR güveni %{b.ocr_guven:.0f})" if b.ocr_guven is not None else ""))
    return "\n".join(parcalar), guvenler


def _satir_sec(satirlar: list[dict], r: RaporBilgisi) -> tuple[dict | None, str]:
    if not satirlar:
        return None, ""
    if len(satirlar) == 1:
        return satirlar[0], ""
    uygun = [s for s in satirlar if (s.get("ada"), s.get("parsel")) == (r.get("ada"), r.get("parsel"))]
    if len(uygun) == 1:
        return uygun[0], ""
    return satirlar[0], "Bu ID için tabloda birden fazla satır var, rapordaki ada/parsel ile seçilemedi"


def kontrol_calistir(hat: Path, tablo_yolu: Path, ayar: dict, bildir: Callable[[str], None] = print,
                     dogrulama: bool = False) -> Path:
    hat = Path(hat)
    ck = calisma_klasoru(hat, ayar)
    damga = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    okuma_kl = ck / "Okuma_Kayitlari"
    okuma_kl.mkdir(parents=True, exist_ok=True)

    tablo = tablo_oku(tablo_yolu, ayar)
    if getattr(tablo, "eksik", None):
        bildir("UYARI: Tabloda bulunamayan sütunlar: " + ", ".join(tablo.eksik))
    kayit = IslemKaydi(ck / "Islem_Kaydi.xlsx")
    davalar, notlar = hat_tara(hat, ayar)
    for n in notlar:
        bildir(n)
    bildir(f"{len(davalar)} dava klasörü bulundu.")

    sonuclar, atlananlar = [], []
    for d in davalar:
        madde_ad = MADDE_AD[d.madde]
        satirlar = tablo.id_satirlari(d.id_no)
        if not satirlar:
            atlananlar.append((d.id_no, madde_ad, "Bu ID tabloda yok", str(d.yol)))
            continue
        ozet = d.rapor_ozeti
        kd, onceki = kayit.durum(d.id_no, d.madde, ozet)
        dolu = any(tabloda_bedel_var(s, d.madde) for s in satirlar)
        if kd == "islendi" and not dogrulama:
            atlananlar.append((d.id_no, madde_ad, f"Daha önce işlendi ({onceki.get('İşlem Tarihi')}), rapor değişmemiş", str(d.yol)))
            continue
        if dolu and kd == "yeni" and not dogrulama:
            atlananlar.append((d.id_no, madde_ad, "Tabloda bu davanın bedelleri zaten dolu (önceden işlenmiş)", str(d.yol)))
            continue

        bildir(f"ID {d.id_no} / {d.yol.name} okunuyor...")
        try:
            metin, guvenler = _metin(d.belgeler["rapor"], ayar, okuma_kl, f"{d.id_no}_{d.madde}", bildir)
            yazi = {}
            if d.belgeler.get("odeme_yazisi"):
                ym, _ = _metin(d.belgeler["odeme_yazisi"], ayar, okuma_kl, f"{d.id_no}_{d.madde}_yazi", bildir)
                yazi = odeme_yazisi_ayristir(ym, ayar)
        except Exception as e:  # tek dosyanın hatası tüm işi durdurmasın
            bildir(f"   HATA: {e}")
            atlananlar.append((d.id_no, madde_ad, f"Okunamadı: {e}", str(d.yol)))
            continue

        r = rapor_ayristir(metin, d.yol.name, ayar)
        r.okuma_yontemi = "ocr" if guvenler else "metin"
        r.ocr_guven = min(guvenler) if guvenler else None
        satir, not_ = _satir_sec(satirlar, r)
        s = DosyaSonucu(dava_turu=d.madde, esas_no=r.get("esas_no") or "", mahkeme=r.get("mahkeme") or "",
                        ada=r.get("ada") or "", parsel=r.get("parsel") or "", mahalle=r.get("mahalle") or "")
        s.fen = s.bedel = r  # fen ve bedel raporu aynı PDF'te ya da klasörde birlikte
        s.id_no, s.klasor, s.satir_no = d.id_no, str(d.yol), satir["_satir"]
        s.mod = "doğrulama" if dolu else "yeni"
        satir = dict(satir, yazi_tutar=yazi.get("tutar"), yazi_banka=yazi.get("banka"), yazi_iban=yazi.get("iban"))
        s.belgeler = {"ozet": ozet, "satir": satir, "dekont_var": d.dekont_var}
        dosyayi_kontrol_et(s, satir, ayar)
        if not_:
            s.kontroller.append(Kontrol("K1", "Tablo satırı seçimi", UYARI, aciklama=not_))
        if kd == "rapor_degisti":
            s.kontroller.append(Kontrol("K15", "Önceki işlem", UYARI, onceki.get("Rapor Özeti"), ozet,
                                        f"{onceki.get('İşlem Tarihi')} tarihinde işlenmişti; bilirkişi raporu değişmiş (ek rapor?)"))
        if s.mod == "doğrulama":
            _tabloyla_karsilastir(s, satir, ayar)
        sonuclar.append(s)
        bildir(f"   Sonuç: {s.durum}" + (" (doğrulama, tabloya yazılmayacak)" if s.mod == "doğrulama" else ""))

    makul_aralik_kontrolu(sonuclar, ayar)
    yol = kontrol_raporu_yaz(sonuclar, atlananlar, ck / "Kontrol_Raporlari" / f"Kontrol_Raporu_{damga}.xlsx")
    sayac = {}
    for s in sonuclar:
        sayac[s.durum] = sayac.get(s.durum, 0) + 1
    bildir(f"Kontrol edilen: {len(sonuclar)} ({', '.join(f'{k}: {v}' for k, v in sayac.items()) or '-'}), "
           f"atlanan: {len(atlananlar)}")
    bildir(f"Kontrol raporu: {yol}")
    return yol


def _tabloyla_karsilastir(s: DosyaSonucu, satir: dict, ayar: dict) -> None:
    """K16 (doğrulama modu): tamamlanmış dosyada rapordan okunan bedel = tabloda kayıtlı bedel mi."""
    tol = float((ayar.get("toleranslar") or {}).get("bedel_tl", 1.0))
    on = s.dava_turu
    h = s.hesap
    ciftler = [("direk bedeli", f"{on}_direk_bedeli", h.get("mulkiyet_bedeli") or 0.0),
               ("irtifak bedeli", f"{on}_irtifak_bedeli", (h.get("irtifak_bedeli") or 0.0))]
    if on == "md10":
        ciftler.append(("fark bedeli", "md10_fark", h.get("odenecek")))
    for ad, sut, rapor in ciftler:
        tablodaki = sayi_coz(satir.get(sut))
        if tablodaki is None or rapor is None:
            continue
        ok = abs(tablodaki - rapor) <= tol
        s.kontroller.append(Kontrol("K16", f"Tablodaki {ad}", UYGUN if ok else UYGUN_DEGIL, tablodaki, rapor,
                                    "" if ok else "Rapordan okunan bedel tablodaki kayıttan farklı"))


def isle_calistir(hat: Path, tablo_yolu: Path, kontrol_raporu: Path, ayar: dict,
                  bildir: Callable[[str], None] = print) -> Path | None:
    hat = Path(hat)
    ck = calisma_klasoru(hat, ayar)
    kayit = IslemKaydi(ck / "Islem_Kaydi.xlsx")
    tablo = tablo_oku(tablo_yolu, ayar)
    satirlar = [s for s in ozet_oku(kontrol_raporu)
                if str(s.get("Onay (E/H)") or "").strip().upper() == "E" and s.get("Mod") != "Doğrulama"]
    bugun = dt.date.today().strftime("%d.%m.%Y")
    damga = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    odeme_yol = ck / "Odeme_Emirleri" / f"Odeme_Emri_{damga}.xlsx"

    islenecek, yazilacaklar = [], []
    for s in satirlar:
        madde = "md10" if str(s.get("Madde", "")).startswith("10") else "acele"
        kd, onceki = kayit.durum(str(s.get("ID NO")), madde, s.get("Rapor Özeti"))
        if kd == "islendi":
            bildir(f"ID {s.get('ID NO')} / {s.get('Madde')}: {onceki.get('İşlem Tarihi')} tarihinde zaten işlenmiş, ATLANDI")
            continue
        satir = next((t for t in tablo.satirlar if t["_satir"] == s.get("Tablo Satır No")), None)
        if satir is None or satir.get("id") != str(s.get("ID NO")):
            bildir(f"ID {s.get('ID NO')}: tablo satırı değişmiş (satır eklenmiş/silinmiş olabilir). Kontrolü yeniden çalıştırın.")
            continue
        not_ = f"ENH_Kontrol {bugun}"
        if s.get("Muhdesat Bedeli"):
            not_ += f", muhdesat {s.get('Muhdesat Bedeli'):,.2f} TL"
        if madde == "acele":
            deg = {"acele_direk_bedeli": float(s.get("Mülkiyet (Direk) Bedeli") or 0),
                   "acele_irtifak_bedeli": float(s.get("İrtifak Bedeli") or 0),
                   "acele_toplam": float(s.get("Toplam Bedel") or 0), "acele_aciklama": not_}
        else:
            deg = {"md10_direk_bedeli": float(s.get("Mülkiyet (Direk) Bedeli") or 0),
                   "md10_irtifak_bedeli": float(s.get("İrtifak Bedeli") or 0),
                   "md10_fark": float(s.get("Ödenecek Tutar") or 0), "md10_aciklama": not_}
        yazilacaklar.append((satir["_satir"], deg))
        islenecek.append((s, madde))

    if not islenecek:
        bildir("İşlenecek yeni onaylı dosya yok.")
        return None

    cakismalar = tabloya_yaz(tablo, yazilacaklar, ck / "Tablo_Yedekleri")
    for c in cakismalar:
        bildir("ÇAKIŞMA: " + c)
    odenecekler = [s for s, _ in islenecek if s.get("Dekont") != "Var"]
    odeme_emri_yaz(odenecekler, odeme_yol)
    for s, madde in islenecek:
        kayit.ekle(**{"ID NO": str(s.get("ID NO")), "Madde": madde, "Rapor Özeti": s.get("Rapor Özeti"),
                      "Durum": "Tabloya işlendi" + (", ödeme emrinde" if s in odenecekler else ", dekont mevcut"),
                      "Esas No": s.get("Esas No"), "Toplam Bedel": s.get("Toplam Bedel"),
                      "Ödenecek Tutar": s.get("Ödenecek Tutar"), "Ödeme Emri Dosyası": odeme_yol.name,
                      "Klasör": s.get("Klasör")})
    kayit.kaydet()
    bildir(f"{len(islenecek)} dosya tabloya işlendi (yedek: {ck / 'Tablo_Yedekleri'}).")
    bildir(f"Ödeme emri ({len(odenecekler)} dosya): {odeme_yol}")
    return odeme_yol
