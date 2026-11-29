"""Kontrol raporu, güncel ana liste ve ödeme emri Excel dosyalarını yazar."""
from __future__ import annotations

import datetime as dt
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .kontrol import EKSIK, UYARI, UYGUN, UYGUN_DEGIL, DosyaSonucu

RENK = {
    UYGUN: PatternFill("solid", fgColor="E2EFDA"),
    UYARI: PatternFill("solid", fgColor="FFF2CC"),
    UYGUN_DEGIL: PatternFill("solid", fgColor="F8CBAD"),
    EKSIK: PatternFill("solid", fgColor="D9D9D9"),
}
BASLIK_DOLGU = PatternFill("solid", fgColor="1F4E78")
BASLIK_YAZI = Font(bold=True, color="FFFFFF")
KALIN = Font(bold=True)
INCE = Side(style="thin", color="BFBFBF")
CERCEVE = Border(left=INCE, right=INCE, top=INCE, bottom=INCE)
TL = '#,##0.00 "TL"'
M2 = '#,##0.00'

OZET_SUTUNLAR = [
    ("Onay (E/H)", 10, None), ("Durum", 13, None), ("Dava Türü", 10, None), ("Mahkeme", 30, None),
    ("Esas No", 11, None), ("Mahalle/Köy", 14, None), ("Ada", 7, None), ("Parsel", 7, None),
    ("Talep Mülkiyet (m²)", 12, M2), ("Rapor Mülkiyet (m²)", 12, M2),
    ("Talep İrtifak (m²)", 12, M2), ("Rapor İrtifak (m²)", 12, M2),
    ("Birim Değer (TL/m²)", 12, M2), ("İrtifak Oranı (%)", 10, M2),
    ("Mülkiyet Bedeli", 15, TL), ("İrtifak Bedeli", 15, TL), ("Muhdesat Bedeli", 14, TL),
    ("Toplam Bedel", 16, TL), ("Mahsup (Acele Yatırılan)", 16, TL), ("Ödenecek Tutar", 16, TL),
    ("Banka", 22, None), ("Hesap/IBAN", 30, None), ("Sorunlar", 60, None),
    ("Fen Raporu Dosyası", 26, None), ("Bedel Raporu Dosyası", 26, None), ("OCR Güven (%)", 9, '0'),
    ("Liste Satır No", 9, None),
]


def _baslik_yaz(ws, sutunlar):
    for i, (ad, gen, _) in enumerate(sutunlar, 1):
        c = ws.cell(row=1, column=i, value=ad)
        c.fill, c.font, c.border = BASLIK_DOLGU, BASLIK_YAZI, CERCEVE
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(i)].width = gen
    ws.row_dimensions[1].height = 42
    ws.freeze_panes = "A2"


def kontrol_raporu_yaz(sonuclar: list[DosyaSonucu], df, yol: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Özet"
    _baslik_yaz(ws, OZET_SUTUNLAR)
    sirali = sorted(sonuclar, key=lambda s: (s.hesap.get("mahkeme") or s.mahkeme, s.esas_no))
    for r, s in enumerate(sirali, 2):
        satir = df.loc[s.satir_no] if s.satir_no is not None else {}
        h = s.hesap
        sorunlar = "; ".join(f"{k.kod} {k.ad}: {k.aciklama or k.sonuc}" for k in s.kontroller if k.sonuc != UYGUN)
        guvenler = [x.ocr_guven for x in (s.fen, s.bedel) if x and x.ocr_guven is not None]
        degerler = [
            "E" if s.durum == UYGUN else "", s.durum, {"acele": "Acele (27)", "md10": "Md.10"}.get(s.dava_turu, "?"),
            h.get("mahkeme") or s.mahkeme, h.get("esas_no") or s.esas_no, s.mahalle or satir.get("mahalle"),
            s.ada, s.parsel,
            satir.get("talep_mulkiyet") if len(satir) else None, s.fen.get("mulkiyet_alani") if s.fen else None,
            satir.get("talep_irtifak") if len(satir) else None, s.fen.get("irtifak_alani") if s.fen else None,
            h.get("birim_deger"), h.get("irtifak_orani"),
            h.get("mulkiyet_bedeli"), h.get("irtifak_bedeli"), h.get("muhdesat_bedeli"),
            h.get("toplam_bedel"), h.get("mahsup") if s.dava_turu == "md10" else None, h.get("odenecek"),
            h.get("banka"), h.get("hesap_no"), sorunlar,
            s.fen.dosya if s.fen else "", s.bedel.dosya if s.bedel else "",
            min(guvenler) if guvenler else None, (s.satir_no + 2) if s.satir_no is not None else None,
        ]
        for c_i, (v, (_, _, bicim)) in enumerate(zip(degerler, OZET_SUTUNLAR), 1):
            try:
                v = float(v) if bicim and v not in (None, "") else v
            except (TypeError, ValueError):
                pass
            c = ws.cell(row=r, column=c_i, value=None if v != v else v)  # NaN -> boş
            c.border = CERCEVE
            if bicim:
                c.number_format = bicim
            if c_i == 2:
                c.fill, c.font = RENK[s.durum], KALIN
        ws.cell(row=r, column=1).fill = PatternFill("solid", fgColor="DDEBF7")
    dv = DataValidation(type="list", formula1='"E,H"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"A2:A{max(2, len(sirali) + 1)}")
    ws.auto_filter.ref = ws.dimensions

    # Ayrıntılı kontroller
    wk = wb.create_sheet("Kontroller")
    kolonlar = [("Esas No", 11, None), ("Ada/Parsel", 11, None), ("Kod", 6, None), ("Kontrol", 28, None),
                ("Sonuç", 13, None), ("Beklenen / Hesaplanan", 22, None), ("Raporda Bulunan", 22, None), ("Açıklama", 55, None)]
    _baslik_yaz(wk, kolonlar)
    r = 2
    for s in sirali:
        for k in s.kontroller:
            for c_i, v in enumerate([s.esas_no, f"{s.ada}/{s.parsel}", k.kod, k.ad, k.sonuc,
                                     k.beklenen, k.bulunan, k.aciklama], 1):
                c = wk.cell(row=r, column=c_i, value=v if not isinstance(v, float) or v == v else None)
                c.border = CERCEVE
                if isinstance(v, float):
                    c.number_format = M2
            wk.cell(row=r, column=5).fill = RENK[k.sonuc]
            r += 1
    wk.auto_filter.ref = wk.dimensions

    # Okunan değerler ve metindeki kanıtları (denetim izi)
    wo = wb.create_sheet("Okunan Değerler")
    _baslik_yaz(wo, [("Rapor Dosyası", 28, None), ("Rapor Türü", 9, None), ("Okuma", 13, None),
                     ("Alan", 18, None), ("Değer", 16, None), ("Metindeki Yeri", 90, None)])
    r = 2
    for s in sirali:
        for rap in (s.fen, s.bedel):
            if not rap:
                continue
            for alan, deger in rap.degerler.items():
                for c_i, v in enumerate([rap.dosya, rap.rapor_turu, rap.okuma_yontemi, alan, deger,
                                         rap.kanitlar.get(alan, "")], 1):
                    wo.cell(row=r, column=c_i, value=v).border = CERCEVE
                r += 1

    # Açıklama sayfası
    wa = wb.create_sheet("Nasıl Kullanılır")
    for i, satir in enumerate([
        "1. 'Özet' sayfasında her satır bir dava dosyasıdır. Durum sütunu renklidir: yeşil UYGUN, sarı UYARI, kırmızı UYGUN DEĞİL, gri EKSİK.",
        "2. UYGUN satırlarda 'Onay' sütunu otomatik 'E' doldurulmuştur. Sarı satırları 'Kontroller' sayfasından inceleyip uygun bulursanız 'E' yazın.",
        "3. Okunan bir değeri düzeltmeniz gerekirse ilgili hücreyi değiştirebilirsiniz; ödeme emri 'Özet' sayfasındaki değerlerden üretilir.",
        "4. Dosyayı kaydedin ve programda 'Ödeme Emri Oluştur' adımını çalıştırın.",
        "5. 'Okunan Değerler' sayfası, her değerin raporun hangi cümlesinden okunduğunu gösterir.",
    ], 1):
        wa.cell(row=i, column=1, value=satir)
    wa.column_dimensions["A"].width = 140

    yol.parent.mkdir(parents=True, exist_ok=True)
    wb.save(yol)
    return yol


def _ozet_oku(yol: Path) -> list[dict]:
    wb = load_workbook(yol, data_only=True)
    ws = wb["Özet"]
    basliklar = [c.value for c in ws[1]]
    return [dict(zip(basliklar, [c.value for c in row])) for row in ws.iter_rows(min_row=2) if any(c.value for c in row)]


def odeme_emri_yaz(kontrol_raporu: Path, liste_yolu: Path, ayar: dict, klasor: Path) -> tuple[Path, Path, int]:
    satirlar = [s for s in _ozet_oku(kontrol_raporu) if str(s.get("Onay (E/H)") or "").strip().upper() == "E"]
    bugun = dt.date.today()
    damga = bugun.strftime("%Y%m%d")

    # --- Ödeme emri ---
    wb = Workbook()
    ws = wb.active
    ws.title = "Ödeme Emri"
    kol = [("Sıra", 6, None), ("Mahkeme", 32, None), ("Esas No", 11, None), ("Banka", 24, None),
           ("Hesap/IBAN", 32, None), ("Dava Türü", 10, None), ("Mahalle/Köy", 14, None), ("Ada", 7, None),
           ("Parsel", 7, None), ("Mülkiyet Bedeli", 15, TL), ("İrtifak Bedeli", 15, TL),
           ("Muhdesat Bedeli", 14, TL), ("Toplam Bedel", 16, TL), ("Mahsup Edilen", 15, TL),
           ("Ödenecek Tutar", 17, TL), ("Dekont No", 14, None), ("Ödeme Tarihi", 12, None)]
    _baslik_yaz(ws, kol)
    gruplar = defaultdict(list)
    for s in satirlar:
        gruplar[(s.get("Mahkeme") or "", s.get("Banka") or "", s.get("Hesap/IBAN") or "")].append(s)
    r, sira, genel = 2, 1, 0.0
    ozet = []
    for (mah, banka, hesap), liste in sorted(gruplar.items()):
        ara = 0.0
        for s in sorted(liste, key=lambda x: str(x.get("Esas No"))):
            od = float(s.get("Ödenecek Tutar") or 0)
            if od <= 0:
                continue
            vals = [sira, mah, s.get("Esas No"), banka, hesap, s.get("Dava Türü"), s.get("Mahalle/Köy"),
                    s.get("Ada"), s.get("Parsel"), s.get("Mülkiyet Bedeli"), s.get("İrtifak Bedeli"),
                    s.get("Muhdesat Bedeli"), s.get("Toplam Bedel"), s.get("Mahsup (Acele Yatırılan)"), od, None, None]
            for c_i, (v, (_, _, b)) in enumerate(zip(vals, kol), 1):
                c = ws.cell(row=r, column=c_i, value=v)
                c.border = CERCEVE
                if b:
                    c.number_format = b
            ara += od
            sira += 1
            r += 1
        if ara:
            ws.cell(row=r, column=2, value=f"{mah} / {banka} ARA TOPLAM").font = KALIN
            c = ws.cell(row=r, column=15, value=ara)
            c.font, c.number_format = KALIN, TL
            for c_i in range(1, len(kol) + 1):
                ws.cell(row=r, column=c_i).fill = PatternFill("solid", fgColor="DDEBF7")
            ozet.append((mah, banka, hesap, len(liste), ara))
            genel += ara
            r += 2
    ws.cell(row=r, column=2, value="GENEL TOPLAM").font = Font(bold=True, size=12)
    c = ws.cell(row=r, column=15, value=genel)
    c.font, c.number_format = Font(bold=True, size=12), TL

    wo = wb.create_sheet("Mahkeme Özeti")
    _baslik_yaz(wo, [("Mahkeme", 34, None), ("Banka", 24, None), ("Hesap/IBAN", 32, None),
                     ("Dosya Sayısı", 10, None), ("Yatırılacak Tutar", 18, TL)])
    for i, (mah, banka, hesap, n, tutar) in enumerate(ozet, 2):
        for c_i, v in enumerate([mah, banka, hesap, n, tutar], 1):
            c = wo.cell(row=i, column=c_i, value=v)
            c.border = CERCEVE
        wo.cell(row=i, column=5).number_format = TL
    odeme_yol = klasor / f"Odeme_Emri_{damga}.xlsx"
    wb.save(odeme_yol)

    # --- Güncel ana liste (orijinal biçim korunur, sütunlar sona eklenir) ---
    lw = load_workbook(liste_yolu)
    ls = lw.worksheets[0]
    basliklar = {str(c.value).strip(): c.column for c in ls[1] if c.value is not None}
    sut = ayar["sutunlar"]

    def kolon(ad):
        if ad not in basliklar:
            yeni = ls.max_column + 1
            ls.cell(row=1, column=yeni, value=ad).font = KALIN
            basliklar[ad] = yeni
        return basliklar[ad]

    for s in satirlar:
        no = s.get("Liste Satır No")
        if not no:
            continue
        on = "Md10" if str(s.get("Dava Türü", "")).startswith("Md") else "Acele"
        alanlar = {
            f"{on} Rapor Mülkiyet Alanı (m²)": s.get("Rapor Mülkiyet (m²)"),
            f"{on} Rapor İrtifak Alanı (m²)": s.get("Rapor İrtifak (m²)"),
            f"{on} Birim Değer (TL/m²)": s.get("Birim Değer (TL/m²)"),
            f"{on} İrtifak Oranı (%)": s.get("İrtifak Oranı (%)"),
            f"{on} Toplam Bedel (TL)": s.get("Toplam Bedel"),
            f"{on} Ödenecek Tutar (TL)": s.get("Ödenecek Tutar"),
            f"{on} Kontrol Tarihi": bugun.strftime("%d.%m.%Y"),
        }
        if on == "Acele" and s.get("Ödenecek Tutar") is not None:
            # md.10 mahsubu için gerekli; daha önce yazılmış bir tutarın üzerine yazılmaz
            mevcut = ls.cell(row=int(no), column=kolon(sut["acele_yatirilan"])).value
            if mevcut in (None, ""):
                alanlar[sut["acele_yatirilan"]] = s.get("Ödenecek Tutar")
        for ad, v in alanlar.items():
            ls.cell(row=int(no), column=kolon(ad), value=v)
        ls.cell(row=int(no), column=kolon(sut["durum"]),
                value=f"{on}: kontrol edildi, ödeme emrine eklendi ({bugun:%d.%m.%Y})")
    liste_yol = klasor / f"Ana_Liste_guncel_{damga}.xlsx"
    lw.save(liste_yol)
    return odeme_yol, liste_yol, len(satirlar)
