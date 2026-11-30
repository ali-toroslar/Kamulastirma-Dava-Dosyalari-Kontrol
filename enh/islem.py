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
from .excel_cikti import kalem_oku, kontrol_raporu_yaz, odeme_emri_yaz, ozet_oku
from .karar import _tl, karar_ayristir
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
    from .okuyucu import onbellek_ayarla

    ck = Path(hat) / ayar["klasor"].get("calisma_klasoru", "_ENH_Kontrol")
    onbellek_ayarla(ck / "Okuma_Kayitlari" / "onbellek")
    return ck


def _ek(madde: str | None) -> str:
    return {"acele": "27_", "md10": "10_"}.get(madde or "", "")


def son_kontrol_raporu(hat: Path, ayar: dict, madde: str | None = None) -> Path:
    raporlar = sorted((calisma_klasoru(hat, ayar) / "Kontrol_Raporlari").glob(f"Kontrol_Raporu_{_ek(madde)}*.xlsx"),
                      key=lambda p: p.stat().st_mtime)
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


def _rapor_asamasi(d: DavaKlasoru, satirlar, kayit, ayar, okuma_kl, bildir, dogrulama, sonuclar, atlananlar):
    madde_ad = MADDE_AD[d.madde]
    ozet = d.rapor_ozeti
    kd, onceki = kayit.durum(d.id_no, d.madde, ozet)
    dolu = any(tabloda_bedel_var(s, d.madde) for s in satirlar)
    if kd == "islendi" and not dogrulama:
        atlananlar.append((d.id_no, madde_ad, f"Daha önce işlendi ({onceki.get('İşlem Tarihi')}), rapor değişmemiş", str(d.yol)))
        return
    if dolu and kd == "yeni" and not dogrulama:
        atlananlar.append((d.id_no, madde_ad, "Tabloda bu davanın bedelleri zaten dolu (önceden işlenmiş)", str(d.yol)))
        return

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
        return

    r = rapor_ayristir(metin, d.yol.name, ayar)
    r.okuma_yontemi = "ocr" if guvenler else "metin"
    r.ocr_guven = min(guvenler) if guvenler else None
    satir, not_ = _satir_sec(satirlar, r)
    s = DosyaSonucu(dava_turu=d.madde, esas_no=r.get("esas_no") or "", mahkeme=r.get("mahkeme") or "",
                    ada=r.get("ada") or "", parsel=r.get("parsel") or "", mahalle=r.get("mahalle") or "")
    s.fen = s.bedel = r  # fen ve bedel raporu aynı PDF'te ya da klasörde birlikte
    s.id_no, s.klasor, s.satir_no = d.id_no, str(d.yol), satir["_satir"]
    s.mod = "doğrulama" if dolu else "yeni"
    satir = dict(satir, yazi_tutar=yazi.get("tutar"), yazi_banka=yazi.get("banka"), yazi_iban=yazi.get("iban"),
                 yazi_tarih=yazi.get("tarih"), yazi_sure_gun=yazi.get("sure_gun"), yazi_vadeli=yazi.get("vadeli"))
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


def _karar_asamasi(d: DavaKlasoru, satirlar, kayit, ayar, okuma_kl, bildir, odeme_tarihi, karar_sonuclari, atlananlar):
    """10. madde gerekçeli kararı: hüküm kalemleri (fark bedel, faiz, vekâlet ücreti, giderler...)."""
    ozet = d.karar_ozeti
    kd, onceki = kayit.durum(d.id_no, d.madde, ozet, asama="karar")
    if kd == "islendi":
        atlananlar.append((d.id_no, "10 (Karar)", f"Karar daha önce işlendi ({onceki.get('İşlem Tarihi')})", str(d.yol)))
        return
    bildir(f"ID {d.id_no} / {d.yol.name} gerekçeli karar okunuyor...")
    try:
        metin, _ = _metin(d.belgeler["karar"], ayar, okuma_kl, f"{d.id_no}_md10_karar", bildir)
    except Exception as e:
        atlananlar.append((d.id_no, "10 (Karar)", f"Karar okunamadı: {e}", str(d.yol)))
        return
    satir = satirlar[0]
    dava_t = satir.get("md10_tarih")
    dava_t = dava_t.date() if isinstance(dava_t, dt.datetime) else dava_t if isinstance(dava_t, dt.date) else None
    kb = karar_ayristir(metin, ayar, dava_t, odeme_tarihi)
    tol = float((ayar.get("toleranslar") or {}).get("bedel_tl", 1.0))
    uyarilar = []
    if not kb.hukum_bulundu:
        uyarilar.append("Kararda HÜKÜM bölümü bulunamadı; kararı elle okuyun")
    # Bilirkişi aşamasında tabloya işlenmiş md.10 bedeli ile karşılaştır
    tablo_toplam = (sayi_coz(satir.get("md10_direk_bedeli")) or 0) + (sayi_coz(satir.get("md10_irtifak_bedeli")) or 0)
    odenmis_fark = sayi_coz(satir.get("md10_fark"))
    if kb.tespit_bedeli and tablo_toplam and abs(kb.tespit_bedeli - tablo_toplam) > tol:
        uyarilar.append(f"Mahkemenin tespit ettiği bedel ({_tl(kb.tespit_bedeli)}) bilirkişi bedelinden "
                        f"({_tl(tablo_toplam)}) farklı; karar esas alınır")
    for k in kb.kalemler:
        if k.tur == "bedel" and k.tutar is not None and odenmis_fark:
            kalan = round(k.tutar - odenmis_fark, 2)
            k.hesap["hukumdeki"] = k.tutar
            k.aciklama = f"Hükümde {_tl(k.tutar)} TL; bilirkişi aşamasında {_tl(odenmis_fark)} TL ödenmiş"
            k.tutar = max(kalan, 0.0)
            k.odeme_mi = kalan > tol
        if k.tur == "bedel" and not odenmis_fark and d.belgeler.get("rapor"):
            # Bilirkişi aşaması henüz tabloya işlenmemiş: fark bedel orada ödenecek, iki kez ödenmesin
            k.odeme_mi = False
            k.aciklama = ("Fark bedel bilirkişi aşamasında (Özet sayfası) ödenecek; burada onaylamayın. "
                          "Mahkeme farklı bedel belirlediyse farkı elle girin")
        if k.tur == "faiz" and odenmis_fark:
            k.aciklama += ". Fark bedel karardan önce ödendiyse faizi o ödeme tarihine kadar hesaplayın"
    karar_sonuclari.append({"id": d.id_no, "kb": kb, "ozet": ozet, "satir_no": satir["_satir"], "uyarilar": uyarilar,
                            "mahkeme": satir.get("md10_mahkeme"), "esas": satir.get("md10_esas"),
                            "mahalle": satir.get("mahalle"), "ada": satir.get("ada"), "parsel": satir.get("parsel"),
                            "klasor": str(d.yol), "dekont_var": d.dekont_var, "odeme_tarihi": odeme_tarihi})
    n = sum(1 for k in kb.kalemler if k.odeme_mi)
    bildir(f"   Hüküm: {len(kb.kalemler)} fıkra, {n} ödeme kalemi" + (f"; {'; '.join(uyarilar)}" if uyarilar else ""))


def kontrol_calistir(hat: Path, tablo_yolu: Path, ayar: dict, bildir: Callable[[str], None] = print,
                     dogrulama: bool = False, madde: str | None = None,
                     odeme_tarihi: dt.date | None = None) -> Path:
    """madde: "acele" (27. madde akışı) veya "md10" (10. madde akışı); None ise ikisi birden."""
    odeme_tarihi = odeme_tarihi or dt.date.today()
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
    if madde:
        davalar = [d for d in davalar if d.madde == madde]
    for n in notlar:
        bildir(n)
    bildir(f"{len(davalar)} dava klasörü bulundu.")

    sonuclar, atlananlar, karar_sonuclari = [], [], []
    for d in davalar:
        madde_ad = MADDE_AD[d.madde]
        satirlar = tablo.id_satirlari(d.id_no)
        if not satirlar:
            atlananlar.append((d.id_no, madde_ad, "Bu ID tabloda yok", str(d.yol)))
            continue
        if d.belgeler.get("rapor"):
            _rapor_asamasi(d, satirlar, kayit, ayar, okuma_kl, bildir, dogrulama, sonuclar, atlananlar)
        if d.madde == "md10" and d.belgeler.get("karar"):
            _karar_asamasi(d, satirlar, kayit, ayar, okuma_kl, bildir, odeme_tarihi, karar_sonuclari, atlananlar)

    makul_aralik_kontrolu(sonuclar, ayar)
    yol = kontrol_raporu_yaz(sonuclar, atlananlar, ck / "Kontrol_Raporlari" / f"Kontrol_Raporu_{_ek(madde)}{damga}.xlsx",
                             karar_sonuclari)
    sayac = {}
    for s in sonuclar:
        sayac[s.durum] = sayac.get(s.durum, 0) + 1
    if karar_sonuclari:
        bildir(f"Gerekçeli karar okunan dosya: {len(karar_sonuclari)} (bkz. 'Karar Kalemleri' sayfası)")
    bildir(f"Bilirkişi raporu kontrol edilen: {len(sonuclar)} ({', '.join(f'{k}: {v}' for k, v in sayac.items()) or '-'}), "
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
                  bildir: Callable[[str], None] = print, madde_filtre: str | None = None) -> Path | None:
    hat = Path(hat)
    ck = calisma_klasoru(hat, ayar)
    kayit = IslemKaydi(ck / "Islem_Kaydi.xlsx")
    tablo = tablo_oku(tablo_yolu, ayar)
    satirlar = [s for s in ozet_oku(kontrol_raporu)
                if str(s.get("Onay (E/H)") or "").strip().upper() == "E" and s.get("Mod") != "Doğrulama"]
    bugun = dt.date.today().strftime("%d.%m.%Y")
    damga = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    odeme_yol = ck / "Odeme_Emirleri" / f"Odeme_Emri_{_ek(madde_filtre)}{damga}.xlsx"

    islenecek, yazilacaklar = [], []
    for s in satirlar:
        madde = "md10" if str(s.get("Madde", "")).startswith("10") else "acele"
        if madde_filtre and madde != madde_filtre:
            continue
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

    # 10. madde: gerekçeli karardaki onaylı kalemler (dosya başına bir kez)
    karar_isleri = {}
    if madde_filtre in (None, "md10"):
        for k in kalem_oku(kontrol_raporu):
            if str(k.get("Onay (E/H)") or "").strip().upper() != "E":
                continue
            anahtar = (str(k.get("ID NO")), k.get("Karar Özeti"))
            if anahtar not in karar_isleri:
                kd, onceki = kayit.durum(anahtar[0], "md10", anahtar[1], asama="karar")
                if kd == "islendi":
                    bildir(f"ID {anahtar[0]} karar kalemleri {onceki.get('İşlem Tarihi')} tarihinde zaten işlenmiş, ATLANDI")
                    karar_isleri[anahtar] = None
                    continue
                karar_isleri[anahtar] = []
            if karar_isleri[anahtar] is not None:
                karar_isleri[anahtar].append(k)
        karar_isleri = {a: v for a, v in karar_isleri.items() if v}
        rapor_idleri = {str(s.get("ID NO")) for s, m in islenecek if m == "md10"}
        for (id_no, _), kalemler in karar_isleri.items():
            if id_no in rapor_idleri:
                for k in [k for k in kalemler if str(k.get("Kalem", "")).startswith("Kamulaştırma bedeli")]:
                    kalemler.remove(k)
                    bildir(f"ID {id_no}: fark bedel hem bilirkişi hem karar aşamasında onaylı; mükerrer olmasın diye "
                           "yalnız bilirkişi aşamasındaki alındı")
        karar_isleri = {a: v for a, v in karar_isleri.items() if v}
        for (id_no, _), kalemler in karar_isleri.items():
            k0 = kalemler[0]
            ozetce = ", ".join(f"{x.get('Kalem')} {_tl(float(x.get('Tutar') or 0))} TL" for x in kalemler)
            yazilacaklar.append((k0.get("Tablo Satır No"), {"md10_karar_no": k0.get("Karar No"),
                                                             "md10_karar_tarihi": k0.get("Karar Tarihi"),
                                                             "md10_aciklama": f"Karar {bugun}: {ozetce}"}))

    if not islenecek and not karar_isleri:
        bildir("İşlenecek yeni onaylı dosya yok.")
        return None

    cakismalar = tabloya_yaz(tablo, yazilacaklar, ck / "Tablo_Yedekleri")
    for c in cakismalar:
        bildir("ÇAKIŞMA: " + c)
    odenecekler = [s for s, _ in islenecek if s.get("Dekont") != "Var"]
    satirlar_emir = [dict(s, Kalem="Kamulaştırma bedeli") for s in odenecekler]
    for (id_no, _), kalemler in karar_isleri.items():
        for k in kalemler:
            satirlar_emir.append({"Mahkeme": k.get("Mahkeme"), "Esas No": k.get("Esas No"), "ID NO": id_no,
                                  "Madde": "10 (Karar)", "Mahalle/Köy": k.get("Mahalle/Köy"), "Ada": k.get("Ada"),
                                  "Parsel": k.get("Parsel"), "Kalem": k.get("Kalem"), "Ödenecek Tutar": k.get("Tutar"),
                                  "Açıklama": k.get("Hesap / Açıklama")})
    odeme_emri_yaz(satirlar_emir, odeme_yol)
    for s, madde in islenecek:
        kayit.ekle(**{"ID NO": str(s.get("ID NO")), "Madde": madde, "Aşama": "rapor", "Rapor Özeti": s.get("Rapor Özeti"),
                      "Durum": "Tabloya işlendi" + (", ödeme emrinde" if s in odenecekler else ", dekont mevcut"),
                      "Esas No": s.get("Esas No"), "Toplam Bedel": s.get("Toplam Bedel"),
                      "Ödenecek Tutar": s.get("Ödenecek Tutar"), "Ödeme Emri Dosyası": odeme_yol.name,
                      "Klasör": s.get("Klasör")})
    for (id_no, ozet), kalemler in karar_isleri.items():
        kayit.ekle(**{"ID NO": id_no, "Madde": "md10", "Aşama": "karar", "Rapor Özeti": ozet,
                      "Durum": "Karar kalemleri ödeme emrinde", "Esas No": kalemler[0].get("Esas No"),
                      "Ödenecek Tutar": round(sum(float(k.get("Tutar") or 0) for k in kalemler), 2),
                      "Ödeme Emri Dosyası": odeme_yol.name, "Klasör": kalemler[0].get("Klasör")})
    kayit.kaydet()
    if islenecek:
        bildir(f"{len(islenecek)} bilirkişi dosyası tabloya işlendi (yedek: {ck / 'Tablo_Yedekleri'}).")
    if karar_isleri:
        bildir(f"{len(karar_isleri)} dosyanın karar kalemleri işlendi.")
    bildir(f"Ödeme emri ({len(satirlar_emir)} kalem): {odeme_yol}")
    return odeme_yol
