"""Kontrol raporu, güncel ana liste ve ödeme emri Excel dosyalarını yazar."""
from __future__ import annotations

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
    ("Onay (E/H)", 10, None), ("Durum", 13, None), ("ID NO", 8, None), ("Madde", 10, None),
    ("Mod", 12, None), ("Dekont", 9, None), ("Mahkeme", 22, None),
    ("Esas No", 13, None), ("Mahalle/Köy", 14, None), ("Ada", 7, None), ("Parsel", 7, None),
    ("Talep Mülkiyet (m²)", 12, M2), ("Rapor Mülkiyet (m²)", 12, M2),
    ("Talep İrtifak (m²)", 12, M2), ("Rapor İrtifak (m²)", 12, M2),
    ("Birim Değer (TL/m²)", 12, M2), ("İrtifak Oranı (%)", 10, M2),
    ("Mülkiyet (Direk) Bedeli", 15, TL), ("İrtifak Bedeli", 15, TL), ("Muhdesat Bedeli", 14, TL),
    ("Toplam Bedel", 16, TL), ("Mahsup (Acele Toplamı)", 16, TL), ("Ödenecek Tutar", 16, TL),
    ("Ödeme Yazısı Tutarı", 16, TL), ("Banka", 24, None), ("IBAN", 30, None), ("Sorunlar", 60, None),
    ("Klasör", 40, None), ("OCR Güven (%)", 9, '0'), ("Tablo Satır No", 9, None), ("Rapor Özeti", 18, None),
]


def _baslik_yaz(ws, sutunlar):
    for i, (ad, gen, _) in enumerate(sutunlar, 1):
        c = ws.cell(row=1, column=i, value=ad)
        c.fill, c.font, c.border = BASLIK_DOLGU, BASLIK_YAZI, CERCEVE
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[get_column_letter(i)].width = gen
    ws.row_dimensions[1].height = 42
    ws.freeze_panes = "A2"


def kontrol_raporu_yaz(sonuclar: list[DosyaSonucu], atlananlar: list[tuple], yol: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Özet"
    _baslik_yaz(ws, OZET_SUTUNLAR)
    sirali = sorted(sonuclar, key=lambda s: (s.hesap.get("mahkeme") or s.mahkeme, s.esas_no))
    for r, s in enumerate(sirali, 2):
        satir = s.belgeler.get("satir") or {}
        h = s.hesap
        sorunlar = "; ".join(f"{k.kod} {k.ad}: {k.aciklama or k.sonuc}" for k in s.kontroller if k.sonuc != UYGUN)
        guvenler = [x.ocr_guven for x in (s.fen, s.bedel) if x and x.ocr_guven is not None]
        dogrulama = getattr(s, "mod", "") == "doğrulama"
        degerler = [
            "E" if s.durum == UYGUN and not dogrulama and not s.belgeler.get("dekont_var") else "", s.durum, s.id_no,
            {"acele": "27 (Acele)", "md10": "10 (Bedel)"}.get(s.dava_turu, "?"),
            "Doğrulama" if dogrulama else "Yeni", "Var" if s.belgeler.get("dekont_var") else "",
            h.get("mahkeme") or s.mahkeme, h.get("esas_no") or s.esas_no, satir.get("mahalle") or s.mahalle,
            satir.get("ada") or s.ada, satir.get("parsel") or s.parsel,
            satir.get("talep_mulkiyet"), s.fen.get("mulkiyet_alani") if s.fen else None,
            satir.get("talep_irtifak"), s.fen.get("irtifak_alani") if s.fen else None,
            h.get("birim_deger"), h.get("irtifak_orani"),
            h.get("mulkiyet_bedeli"), h.get("irtifak_bedeli"), h.get("muhdesat_bedeli"),
            h.get("toplam_bedel"), h.get("mahsup") if s.dava_turu == "md10" else None, h.get("odenecek"),
            satir.get("yazi_tutar"), h.get("banka"), h.get("hesap_no"), sorunlar,
            s.klasor, min(guvenler) if guvenler else None, s.satir_no, s.belgeler.get("ozet"),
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

    # Atlanan dosyalar (daha önce işlenmiş, tabloda dolu, rapor yok...)
    wt = wb.create_sheet("Atlananlar")
    _baslik_yaz(wt, [("ID NO", 8, None), ("Madde", 10, None), ("Neden", 80, None), ("Klasör", 50, None)])
    for i, a in enumerate(atlananlar, 2):
        for c_i, v in enumerate(a, 1):
            wt.cell(row=i, column=c_i, value=v).border = CERCEVE

    # Açıklama sayfası
    wa = wb.create_sheet("Nasıl Kullanılır")
    for i, satir in enumerate([
        "1. 'Özet' sayfasında her satır bir dava dosyasıdır. Durum sütunu renklidir: yeşil UYGUN, sarı UYARI, kırmızı UYGUN DEĞİL, gri EKSİK.",
        "2. UYGUN satırlarda 'Onay' sütunu otomatik 'E' doldurulmuştur. Sarı satırları 'Kontroller' sayfasından inceleyip uygun bulursanız 'E' yazın.",
        "3. Okunan bir değeri düzeltmeniz gerekirse ilgili hücreyi değiştirebilirsiniz; ödeme emri 'Özet' sayfasındaki değerlerden üretilir.",
        "4. Dosyayı kaydedin ve programda '2. Onaylananları İşle' adımını çalıştırın: bedeller tabloya yazılır (yedek alınarak, dolu hücrelere dokunmadan), ödeme emri hazırlanır ve işlem kaydına eklenir.",
        "Mod 'Doğrulama' olan satırlar daha önce tamamlanmış dosyalardır; yalnızca karşılaştırma içindir, tabloya yazılmaz.",
        "'Atlananlar' sayfası daha önce işlendiği için tekrar kontrol edilmeyen dosyaları gösterir.",
        "5. 'Okunan Değerler' sayfası, her değerin raporun hangi cümlesinden okunduğunu gösterir.",
    ], 1):
        wa.cell(row=i, column=1, value=satir)
    wa.column_dimensions["A"].width = 140

    yol.parent.mkdir(parents=True, exist_ok=True)
    wb.save(yol)
    return yol


def ozet_oku(yol: Path) -> list[dict]:
    wb = load_workbook(yol, data_only=True)
    ws = wb["Özet"]
    basliklar = [c.value for c in ws[1]]
    return [dict(zip(basliklar, [c.value for c in row])) for row in ws.iter_rows(min_row=2) if any(c.value for c in row)]


def odeme_emri_yaz(satirlar: list[dict], yol: Path) -> Path:
    """Onaylanmış ve dekontu henüz olmayan satırlardan mahkeme/banka gruplu ödeme emri yazar."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Ödeme Emri"
    kol = [("Sıra", 6, None), ("Mahkeme", 24, None), ("Esas No", 13, None), ("Banka", 26, None),
           ("IBAN", 32, None), ("ID NO", 8, None), ("Madde", 10, None), ("Mahalle/Köy", 14, None), ("Ada", 7, None),
           ("Parsel", 7, None), ("Mülkiyet (Direk) Bedeli", 15, TL), ("İrtifak Bedeli", 15, TL),
           ("Muhdesat Bedeli", 14, TL), ("Toplam Bedel", 16, TL), ("Mahsup Edilen", 15, TL),
           ("Ödenecek Tutar", 17, TL), ("Dekont No", 14, None), ("Ödeme Tarihi", 12, None)]
    _baslik_yaz(ws, kol)
    gruplar = defaultdict(list)
    for s in satirlar:
        gruplar[(s.get("Mahkeme") or "", s.get("Banka") or "", s.get("IBAN") or "")].append(s)
    r, sira, genel, ozet = 2, 1, 0.0, []
    for (mah, banka, iban), liste in sorted(gruplar.items()):
        ara = 0.0
        for s in sorted(liste, key=lambda x: str(x.get("Esas No"))):
            od = float(s.get("Ödenecek Tutar") or 0)
            if od <= 0:
                continue
            vals = [sira, mah, s.get("Esas No"), banka, iban, s.get("ID NO"), s.get("Madde"), s.get("Mahalle/Köy"),
                    s.get("Ada"), s.get("Parsel"), s.get("Mülkiyet (Direk) Bedeli"), s.get("İrtifak Bedeli"),
                    s.get("Muhdesat Bedeli"), s.get("Toplam Bedel"), s.get("Mahsup (Acele Toplamı)"), od, None, None]
            for c_i, (v, (_, _, b)) in enumerate(zip(vals, kol), 1):
                c = ws.cell(row=r, column=c_i, value=v)
                c.border = CERCEVE
                if b:
                    c.number_format = b
            ara += od
            sira += 1
            r += 1
        if ara:
            ws.cell(row=r, column=2, value=f"{mah} / {banka or 'banka belirtilmemiş'} ARA TOPLAM").font = KALIN
            c = ws.cell(row=r, column=16, value=ara)
            c.font, c.number_format = KALIN, TL
            for c_i in range(1, len(kol) + 1):
                ws.cell(row=r, column=c_i).fill = PatternFill("solid", fgColor="DDEBF7")
            ozet.append((mah, banka, iban, len(liste), ara))
            genel += ara
            r += 2
    ws.cell(row=r, column=2, value="GENEL TOPLAM").font = Font(bold=True, size=12)
    c = ws.cell(row=r, column=16, value=genel)
    c.font, c.number_format = Font(bold=True, size=12), TL

    wo = wb.create_sheet("Mahkeme Özeti")
    _baslik_yaz(wo, [("Mahkeme", 30, None), ("Banka", 26, None), ("IBAN", 32, None),
                     ("Dosya Sayısı", 10, None), ("Yatırılacak Tutar", 18, TL)])
    for i, (mah, banka, iban, n, tutar) in enumerate(ozet, 2):
        for c_i, v in enumerate([mah, banka, iban, n, tutar], 1):
            wo.cell(row=i, column=c_i, value=v).border = CERCEVE
        wo.cell(row=i, column=5).number_format = TL
    yol.parent.mkdir(parents=True, exist_ok=True)
    wb.save(yol)
    return yol
