"""Kamulaştırma takip tablosunu (iki satırlı başlık) okur ve onaylanan bedelleri geri yazar.

- Başlıklar ayarlar.yaml > tablo > sutunlar ile eşlenir. Aynı adlı sütunlar (ör. "MAHKEME ADI")
  üst satırdaki grup adıyla ayrılır: "ACELE KAMULAŞTIRMA DAVA BİLGİLERİ > MAHKEME ADI".
- Yazmadan önce tablonun yedeği alınır. Dolu bir hücrenin üzerine asla yazılmaz.
"""
from __future__ import annotations

import datetime as dt
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from .ayristirici import sayi_coz


def _norm(s) -> str:
    s = str(s or "").replace("i", "İ").replace("ı", "I").upper()
    return re.sub(r"\s+", " ", s).strip()


def id_sade(v) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    try:
        return str(int(float(s)))
    except ValueError:
        return s


@dataclass
class Tablo:
    yol: Path
    sayfa: str
    baslik_satiri: int
    kolonlar: dict  # iç ad -> sütun numarası (1 tabanlı)
    satirlar: list = field(default_factory=list)  # her biri: {"_satir": excel satır no, iç ad: değer}

    def id_satirlari(self, id_no: str) -> list[dict]:
        return [s for s in self.satirlar if s.get("id") == id_no]


def tablo_oku(yol: Path, ayar: dict) -> Tablo:
    t = ayar["tablo"]
    bas = int(t.get("baslik_satiri", 2))
    grup_sat = t.get("grup_satiri", bas - 1)
    wb_f = load_workbook(yol)  # birleştirilmiş hücreler ve formüller
    wb_v = load_workbook(yol, data_only=True)  # formüllerin hesaplanmış değerleri
    ws = wb_f[t["sayfa"]] if t.get("sayfa") else wb_f.worksheets[0]
    wv = wb_v[ws.title]

    # Grup adlarını sağa doğru taşı (birleştirilmiş veya tek hücre başlıklar)
    gruplar, son = {}, ""
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=grup_sat, column=c).value if grup_sat else None
        if v not in (None, ""):
            son = _norm(v)
        gruplar[c] = son
    basliklar = {c: _norm(ws.cell(row=bas, column=c).value) for c in range(1, ws.max_column + 1)}

    kolonlar, eksik = {}, []
    for ic, tanim in t["sutunlar"].items():
        if " > " in tanim:
            g, b = (_norm(x) for x in tanim.split(" > ", 1))
            aday = [c for c in basliklar if basliklar[c] == b and gruplar[c] == g]
        else:
            aday = [c for c in basliklar if basliklar[c] == _norm(tanim)]
        if len(aday) == 1:
            kolonlar[ic] = aday[0]
        elif len(aday) > 1:
            raise ValueError(f"'{tanim}' başlığı tabloda birden fazla; ayarlar.yaml'da 'GRUP > BAŞLIK' yazın")
        else:
            eksik.append(tanim)

    tablo = Tablo(Path(yol), ws.title, bas, kolonlar)
    tablo.eksik = eksik
    for r in range(bas + 1, ws.max_row + 1):
        satir = {"_satir": r}
        for ic, c in kolonlar.items():
            satir[ic] = wv.cell(row=r, column=c).value
            satir[f"_formul_{ic}"] = isinstance(ws.cell(row=r, column=c).value, str) and str(ws.cell(row=r, column=c).value).startswith("=")
        satir["id"] = id_sade(satir.get("id"))
        if not satir["id"]:
            continue
        for k in ("ada", "parsel"):
            satir[k] = id_sade(satir.get(k))
        # Formül hücresinin değeri hiç hesaplanmamışsa (Excel'de açılmamış dosya) toplamı kendimiz bulalım
        if satir.get("acele_toplam") is None and (satir.get("acele_direk_bedeli") or satir.get("acele_irtifak_bedeli")):
            satir["acele_toplam"] = (sayi_coz(satir.get("acele_direk_bedeli")) or 0) + (sayi_coz(satir.get("acele_irtifak_bedeli")) or 0)
        tablo.satirlar.append(satir)
    return tablo


class TabloAcikHatasi(RuntimeError):
    pass


def tabloya_yaz(tablo: Tablo, yazilacaklar: list[tuple[int, dict]], yedek_klasoru: Path) -> list[str]:
    """yazilacaklar: [(excel satır no, {iç ad: değer})]. Dolu hücreler değiştirilmez, çakışmalar döner."""
    yedek_klasoru.mkdir(parents=True, exist_ok=True)
    damga = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(tablo.yol, yedek_klasoru / f"{tablo.yol.stem}_{damga}{tablo.yol.suffix}")
    wb = load_workbook(tablo.yol)
    ws = wb[tablo.sayfa]
    cakismalar = []
    for r, degerler in yazilacaklar:
        for ic, v in degerler.items():
            c = tablo.kolonlar.get(ic)
            if c is None or v is None:
                continue
            hucre = ws.cell(row=r, column=c)
            mevcut = hucre.value
            if ic.endswith("aciklama"):
                hucre.value = f"{mevcut} | {v}" if mevcut not in (None, "") else v
            elif mevcut in (None, ""):
                hucre.value = v
                if isinstance(v, float):
                    hucre.number_format = "#,##0.00"
            elif isinstance(mevcut, str) and mevcut.startswith("="):
                continue  # formül (ör. toplam) korunur
            elif sayi_coz(mevcut) is not None and isinstance(v, (int, float)) and abs(sayi_coz(mevcut) - v) <= 1:
                continue  # aynı değer zaten var
            else:
                cakismalar.append(f"Satır {r}, {ic}: tabloda '{mevcut}', rapordan '{v}' (değiştirilmedi)")
    try:
        wb.save(tablo.yol)
    except PermissionError as e:
        raise TabloAcikHatasi("Tablo Excel'de açık. Kapatıp tekrar deneyin.") from e
    return cakismalar
