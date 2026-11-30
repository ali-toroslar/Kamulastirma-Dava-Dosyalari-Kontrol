"""0. adım: tek bir klasöre toplu gelen evrakı okuyup hat klasör düzenine dağıtır.

Her belge için:
  1. Türü içerikten bulunur (bilirkişi raporu, muhtıra, gerekçeli karar, ödeme yazısı, dekont).
  2. Metindeki esas / D.İş numaraları (ve mahkeme) tablodaki acele / md.10 dava bilgileriyle eşleştirilir;
     bulunamazsa ada/parsel ile ID bulunur.
  3. <Hat>\\<ID>\\<27.Madde|10.Madde>\\<standart ad>.pdf olarak taşınır.
Önce plan hazırlanır ve kullanıcıya gösterilir; taşıma yalnızca onaydan sonra yapılır.
Eşleşmeyenler "_Eslesmeyen", aynısı klasörde zaten olanlar "_Mukerrer" alt klasörüne alınır.
"""
from __future__ import annotations

import datetime as dt
import hashlib
import re
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from .ayristirici import bosluk_sade, esas_sade, mahkeme_kod, ocr_duzelt, rapor_ayristir, tr_kucuk
from .klasor import BELGE_UZANTILARI
from .okuyucu import belge_oku

ESLESMEYEN, MUKERRER = "_Eslesmeyen", "_Mukerrer"
TUR_ADI = {"rapor": "Bilirkişi Raporu", "muhtira": "Muhtıra", "karar": "Gerekçeli Karar",
           "odeme_yazisi": "Ödeme Yazısı", "dekont": "Dekont"}


@dataclass
class PlanSatiri:
    kaynak: Path
    tur: str = ""
    id_no: str = ""
    madde: str = ""
    hedef: Path | None = None
    durum: str = ""   # "Taşınacak" | "Mükerrer" | "Eşleşmedi" | "Okunamadı"
    neden: str = ""
    esas: str = ""
    ada_parsel: str = ""


def _ozet(p: Path) -> str:
    return hashlib.sha1(p.read_bytes()).hexdigest()


def belge_turu_icerik(metin: str, ayar: dict) -> str:
    d = ayar["dagitim"]
    kucuk = tr_kucuk(bosluk_sade(metin))
    bas = kucuk[: int(d.get("baslik_uzunlugu", 600))]
    for alan in (bas, kucuk):
        puan = {t: sum(alan.count(k) for k in kel) for t, kel in d["belge_icerik"].items()}
        en = max(puan, key=puan.get)
        if puan[en] > 0:
            # Başlıkta birden fazla tür geçiyorsa listedeki sıra önceliklidir (dekont > muhtıra > karar > rapor)
            if alan is bas:
                for t in d["belge_icerik"]:
                    if puan[t] > 0:
                        return t
            return en
    return ""


def _esas_adaylari(metin: str) -> list[str]:
    gorulen, liste = set(), []
    for m in re.finditer(r"(\d{4})\s*/\s*(\d{1,6})\b", metin):
        e = f"{m.group(1)}/{int(m.group(2))}"
        if 1990 <= int(m.group(1)) <= 2100 and e not in gorulen:
            gorulen.add(e)
            liste.append(e)
    return liste


def _madde_anahtar(metin: str, ayar: dict) -> str:
    k = tr_kucuk(metin)
    a = sum(k.count(x) for x in ayar["anahtarlar"]["acele_dava"])
    b = sum(k.count(x) for x in ayar["anahtarlar"]["md10_dava"])
    return "acele" if a > b else "md10" if b > a else ""


def eslestir(metin: str, tablo, ayar: dict) -> tuple[str, str, str, str]:
    """Dönen: (id, madde, esas, neden). Eşleşmezse id boş, neden dolu."""
    duz = bosluk_sade(ocr_duzelt(metin))
    mah_metin = re.search(r"([A-ZÇĞİÖŞÜa-zçğıöşü]+\s+)?\d+\s*\.\s*(?:ASL[İI]YE|Asliye)\s+(?:HUKUK|Hukuk)", duz)
    mkod = mahkeme_kod(mah_metin.group(0) + " mahkemesi") if mah_metin else ""
    for esas in _esas_adaylari(duz):
        bulunan = []
        for s in tablo.satirlar:
            for madde in ("acele", "md10"):
                if esas_sade(s.get(f"{madde}_esas")) == esas:
                    bulunan.append((s, madde))
        if len(bulunan) > 1 and mkod:
            bulunan = [(s, m) for s, m in bulunan if mahkeme_kod(s.get(f"{m}_mahkeme")) == mkod] or bulunan
        idler = {(s["id"], m) for s, m in bulunan}
        if len(idler) == 1:
            id_no, madde = idler.pop()
            return id_no, madde, esas, ""
        if len(idler) > 1:
            return "", "", esas, f"{esas} birden fazla dosyayla eşleşti ({', '.join(f'ID {i}' for i, _ in sorted(idler))})"
    # Esas ile bulunamadı: ada/parsel dene
    r = rapor_ayristir(metin, "", ayar)
    ada, parsel = r.get("ada"), r.get("parsel")
    if ada and parsel:
        satirlar = [s for s in tablo.satirlar if (s.get("ada"), s.get("parsel")) == (ada, parsel)]
        if r.get("mahalle") and len(satirlar) > 1:
            satirlar = [s for s in satirlar if tr_kucuk(str(s.get("mahalle") or "")) == tr_kucuk(r.get("mahalle"))] or satirlar
        idler = {s["id"] for s in satirlar}
        madde = _madde_anahtar(duz, ayar)
        if len(idler) == 1 and madde:
            return idler.pop(), madde, "", ""
        if len(idler) == 1:
            return "", "", "", f"ID {idler.pop()} bulundu ({ada}/{parsel}) ama 27/10. madde anlaşılamadı"
        if len(idler) > 1:
            return "", "", "", f"{ada}/{parsel} tabloda birden fazla ID'de var"
        return "", "", "", f"{ada} ada {parsel} parsel tabloda yok"
    adaylar = _esas_adaylari(duz)
    if adaylar:
        return "", "", "", f"Esas no {', '.join(adaylar[:3])} tabloda yok, ada/parsel de okunamadı"
    return "", "", "", "Belgede esas no veya ada/parsel bulunamadı"


def plan_olustur(gelen: Path, hat: Path, tablo, ayar: dict, bildir: Callable[[str], None] = print,
                 okuma_klasoru: Path | None = None, madde: str | None = None) -> list[PlanSatiri]:
    """madde verilirse yalnızca o maddenin belgeleri taşınır; diğerleri gelen klasöründe bırakılır."""
    d = ayar["dagitim"]
    dosyalar = sorted(p for p in Path(gelen).iterdir()
                      if p.is_file() and p.suffix.lower() in BELGE_UZANTILARI)
    plan, ayrilan = [], set()
    for i, p in enumerate(dosyalar, 1):
        bildir(f"[{i}/{len(dosyalar)}] {p.name}")
        ps = PlanSatiri(kaynak=p)
        try:
            b = belge_oku(p, ayar, _kok())
        except Exception as e:
            ps.durum, ps.neden = "Okunamadı", str(e)
            plan.append(ps)
            continue
        if okuma_klasoru:
            okuma_klasoru.mkdir(parents=True, exist_ok=True)
            (okuma_klasoru / f"gelen_{p.stem}.txt").write_text(b.metin, encoding="utf-8")
        ps.tur = belge_turu_icerik(b.metin, ayar)
        ps.id_no, ps.madde, ps.esas, ps.neden = eslestir(b.metin, tablo, ayar)
        if madde and ps.madde and ps.madde != madde:
            ps.durum, ps.neden = "Diğer madde", f"{'27' if ps.madde == 'acele' else '10'}. madde belgesi, diğer akış dağıtacak"
        elif not ps.tur:
            ps.durum, ps.neden = "Eşleşmedi", (ps.neden + "; " if ps.neden else "") + "belge türü anlaşılamadı"
        elif not ps.id_no:
            ps.durum = "Eşleşmedi"
        else:
            kl = Path(hat) / ps.id_no / d["madde_klasor_adi"][ps.madde]
            ad = d["dosya_adlari"][ps.tur]
            ozet = _ozet(p)
            ayni = [x for x in kl.glob("*") if x.is_file() and x.stat().st_size == p.stat().st_size and _ozet(x) == ozet] if kl.exists() else []
            if ayni:
                ps.durum, ps.neden, ps.hedef = "Mükerrer", f"Aynı dosya klasörde zaten var: {ayni[0].name}", ayni[0]
            else:
                hedef, n = kl / f"{ad}{p.suffix.lower()}", 2
                while hedef.exists() or str(hedef).lower() in ayrilan:
                    hedef, n = kl / f"{ad} ({n}){p.suffix.lower()}", n + 1
                ayrilan.add(str(hedef).lower())
                ps.hedef, ps.durum = hedef, "Taşınacak"
                if n > 2:
                    ps.neden = "Bu türden belge klasörde zaten var; ek belge olarak numaralandı"
        bildir(f"   {TUR_ADI.get(ps.tur, '?')} → " + (f"ID {ps.id_no} / {d['madde_klasor_adi'].get(ps.madde, '')}"
                                                     if ps.id_no else "eşleşmedi") + (f" ({ps.neden})" if ps.neden else ""))
        plan.append(ps)
    return plan


def _kok():
    from .islem import KOK
    return KOK


def plan_yaz(plan: list[PlanSatiri], yol: Path, uygulandi: bool = False) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Dağıtım"
    bas = ["Durum", "Gelen Dosya", "Belge Türü", "ID NO", "Madde", "Esas No", "Yeni Konum", "Açıklama"]
    ws.append(bas)
    for c in ws[1]:
        c.font = Font(bold=True)
    renk = {"Diğer madde": "DDEBF7", "Taşınacak": "E2EFDA", "Taşındı": "E2EFDA", "Mükerrer": "D9D9D9", "Eşleşmedi": "FFF2CC", "Okunamadı": "F8CBAD"}
    for p in plan:
        ws.append([p.durum, p.kaynak.name, TUR_ADI.get(p.tur, ""), p.id_no, {"acele": "27", "md10": "10"}.get(p.madde, ""),
                   p.esas, str(p.hedef) if p.hedef else "", p.neden])
        ws.cell(row=ws.max_row, column=1).fill = PatternFill("solid", fgColor=renk.get(p.durum, "FFFFFF"))
    for i, g in enumerate([12, 40, 18, 8, 7, 14, 70, 60], 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = g
    yol.parent.mkdir(parents=True, exist_ok=True)
    wb.save(yol)
    return yol


def plan_uygula(plan: list[PlanSatiri], gelen: Path, bildir: Callable[[str], None] = print) -> dict:
    sayac = {"Taşındı": 0, "Mükerrer": 0, "Eşleşmedi": 0}
    for p in plan:
        if not p.kaynak.exists():
            continue
        if p.durum == "Diğer madde":
            continue  # gelen klasöründe kalır
        if p.durum == "Taşınacak":
            p.hedef.parent.mkdir(parents=True, exist_ok=True)
            if p.hedef.exists():  # plan ile uygulama arasında oluşmuşsa üzerine yazma
                p.durum, p.neden = "Eşleşmedi", f"Hedefte {p.hedef.name} oluşmuş, taşınmadı"
                continue
            shutil.move(str(p.kaynak), str(p.hedef))
            p.durum = "Taşındı"
        elif p.durum == "Mükerrer":
            (Path(gelen) / MUKERRER).mkdir(exist_ok=True)
            shutil.move(str(p.kaynak), str(Path(gelen) / MUKERRER / p.kaynak.name))
        else:
            (Path(gelen) / ESLESMEYEN).mkdir(exist_ok=True)
            shutil.move(str(p.kaynak), str(Path(gelen) / ESLESMEYEN / p.kaynak.name))
            p.durum = "Eşleşmedi"
        sayac[p.durum if p.durum in sayac else "Eşleşmedi"] += 1
    bildir(f"Taşınan: {sayac['Taşındı']}, mükerrer: {sayac['Mükerrer']}, eşleşmeyen: {sayac['Eşleşmedi']}")
    return sayac


def dagit(gelen: Path, hat: Path, tablo_yolu: Path, ayar: dict, bildir: Callable[[str], None] = print,
          uygula: bool = False, onay: Callable[[list[PlanSatiri]], bool] | None = None,
          madde: str | None = None) -> Path:
    """Plan hazırlar; uygula=True ise (veya onay fonksiyonu True dönerse) taşır. Plan/kayıt Excel'i döner."""
    from .islem import calisma_klasoru
    from .tablo import tablo_oku

    ck = calisma_klasoru(hat, ayar)
    tablo = tablo_oku(tablo_yolu, ayar)
    plan = plan_olustur(gelen, hat, tablo, ayar, bildir, ck / "Okuma_Kayitlari", madde)
    damga = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    if not plan:
        bildir("Gelen klasöründe PDF/görüntü yok.")
        return None
    if uygula or (onay and onay(plan)):
        plan_uygula(plan, gelen, bildir)
        yol = plan_yaz(plan, ck / "Dagitim" / f"Dagitim_Kaydi_{damga}.xlsx", True)
        bildir(f"Dağıtım kaydı: {yol}")
    else:
        yol = plan_yaz(plan, ck / "Dagitim" / f"Dagitim_Plani_{damga}.xlsx")
        bildir(f"Dağıtım planı (henüz hiçbir dosya taşınmadı): {yol}")
    return yol
