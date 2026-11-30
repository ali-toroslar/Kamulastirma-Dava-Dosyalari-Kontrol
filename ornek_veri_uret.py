"""Deneme için uydurma bir hat klasörü üretir (gerçek veri içermez).

ornek/Hat_Ornek/
    Kamulastirma_Tablosu.xlsx          (sizin tablo düzeninizde, iki satırlı başlık)
    1/27.Madde/1 Bilirkişi Raporu.pdf, 1.1 Muhtıra.pdf
    2/27.Madde/...                     (bilerek hatalı: irtifak alanı farklı)
    3/27.Madde/... + 4 Dekont.pdf      (tamamlanmış, tabloda dolu)  3/10.Madde/... (yeni, taranmış)
    4/27.Madde/... (tamamlanmış)       4/10.Madde/... (bilerek hatalı mahsup)
    5/27.Madde/...                     (küçük alan farkı, taranmış)  5/8.Madde/ (kapsam dışı)
Kullanım: python ornek_veri_uret.py [--id7 | --gelen]
  --id7:   sonradan gelen yeni bir dosyayı doğrudan ID klasörüne ekler
  --gelen: ornek/Gelen_Evrak klasörüne standart dışı adlarla karışık belgeler koyar (0. adım denemesi)
"""
import io
import os
import random
import sys
from pathlib import Path

for _akis in (sys.stdout, sys.stderr):
    if _akis is not None and hasattr(_akis, "reconfigure"):
        _akis.reconfigure(encoding="utf-8", errors="replace")

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from PIL import Image, ImageFilter
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

HAT = Path(os.environ.get("ENH_ORNEK_HAT") or Path(__file__).resolve().parent / "ornek" / "Hat_Ornek")
for aday in ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", r"C:\Windows\Fonts\arial.ttf"):
    if os.path.exists(aday):
        pdfmetrics.registerFont(TTFont("TR", aday))
        break

GRUPLAR = {20: "EPDK KAMU YARARI KARARI", 23: "ACELE KAMULAŞTIRMA", 26: "TEDAŞ GENEL MÜDÜRLÜĞÜ KAMULAŞTIRMA KARARI",
           30: "ACELE KAMULAŞTIRMA DAVA BİLGİLERİ", 39: "BEDEL TESPİTİ VE TESCİLİ DAVA BİLGİLERİ"}
BASLIKLAR = ["ID NO - SIRA NO\nBİRLEŞİM", "ID NO", "SIRA NO", "E-KAMU NO", "JİRA NO", "BİRİME GELEN TALEP TARİHİ",
             "KM (UZUNLUK)", "TALEP EDEN", "PROJE ADI", "İLİ", "İLÇESİ", "MAH\\KÖY", "ADA", "PARSEL", "CİNSİ",
             "TAPU YÜZÖLÇÜMÜ", "MÜLKİYET ALANI", "İRTİFAK ALANI", "KAMULAŞTIRMA TÜRÜ", "BAŞVURU TARİHİ", "SAYI", "TARİH",
             "BAŞVURU TARİHİ", "SAYI", "TARİH", "SAYI", "TARİH", "BÖLGE MD İLETİLDİĞİ TARİH", "DEFTERDARLIK İHALE TARİHİ",
             "MAHKEME ADI", "ESAS / D. İŞ NO", "TARİH", "KARAR TARİHİ", "KARAR NO", "DİREK BEDELİ", "İRTİFAK BEDELİ",
             "TOPLAM KAMULAŞTIRMA BEDELİ", "AÇIKLAMA", "MAHKEME ADI", "ESAS / D. İŞ NO", "TARİH", "KARAR TARİHİ",
             "KARAR NO", "DİREK BEDELİ", "İRTİFAK BEDELİ", "FARK KAMULAŞTIRMA BEDELİ", "AÇIKLAMA"]

# id, ada, parsel, mahalle, tapu, mulk, irt, birim, oran, acele (mahkeme no, esas, tamamlandı mı), md10 (no, esas) | None
PARSELLER = [
    dict(id=1, ada=110, parsel=5, mah="Akçaşehir", tapu=9233.70, mulk=0.00, irt=961.22, birim=272.85, oran=40,
         acele=(10, "2026/301", False), md10=None),
    dict(id=2, ada=110, parsel=6, mah="Akçaşehir", tapu=8730.25, mulk=0.00, irt=950.00, birim=290.00, oran=40,
         acele=(10, "2026/302", False), md10=None),
    dict(id=3, ada=112, parsel=50, mah="Akçaşehir", tapu=9900.00, mulk=64.00, irt=1200.00, birim=340.00, oran=40,
         acele=(10, "2025/67", True), md10=(12, "2026/144")),
    dict(id=4, ada=205, parsel=9, mah="Kayalı", tapu=5100.00, mulk=0.00, irt=700.00, birim=480.00, oran=35,
         acele=(10, "2025/68", True), md10=(12, "2026/145")),
    dict(id=5, ada=205, parsel=3, mah="Kayalı", tapu=6400.00, mulk=64.00, irt=1500.30, birim=410.00, oran=35,
         acele=(10, "2026/303", False), md10=None),
]
ID7 = dict(id=7, ada=301, parsel=12, mah="Kayalı", tapu=4100.00, mulk=0.00, irt=410.50, birim=455.00, oran=35,
           acele=(10, "2026/310", False), md10=None)
ACELE_ODENEN = {3: 150000.00, 4: 98500.00}  # tamamlanmış acele davalarında tabloya işlenmiş toplam


def tr(x):
    return f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def pdf_yaz(yol, satirlar, taranmis=False):
    tampon = io.BytesIO()
    c = canvas.Canvas(tampon, pagesize=A4)
    y = 800
    for s in satirlar:
        kalin = s.startswith("#")
        c.setFont("TR", 13 if kalin else 11)
        c.drawString(150 if kalin else 60, y, s.lstrip("# "))
        y -= 24 if kalin else 19
    c.save()
    yol.parent.mkdir(parents=True, exist_ok=True)
    if not taranmis:
        yol.write_bytes(tampon.getvalue())
        return
    import pymupdf
    with pymupdf.open(stream=tampon.getvalue(), filetype="pdf") as d:
        pix = d[0].get_pixmap(dpi=200)
    img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
    img = img.rotate(random.uniform(-0.8, 0.8), fillcolor=255).filter(ImageFilter.GaussianBlur(0.6))
    img.save(yol, "PDF", resolution=200)


def buyuk(s):
    return s.replace("i", "İ").replace("ı", "I").upper()


def bedeller(p, irt=None):
    irt = p["irt"] if irt is None else irt
    mb = round(p["mulk"] * p["birim"], 2)
    ib = round(irt * p["birim"] * p["oran"] / 100, 2)
    return mb, ib, round(mb + ib, 2)


def dava_yaz(p, madde, taranmis=False, irt_fen=None, mahsup=None, dekont=False):
    no, esas = (p["acele"][:2] if madde == "acele" else p["md10"])
    kl = HAT / str(p["id"]) / ("27.Madde" if madde == "acele" else "10.Madde")
    mah = f"EREĞLİ {no}. ASLİYE HUKUK MAHKEMESİ"
    esas_satir = f"D. İş No: {esas}" if madde == "acele" else f"Dosya No: {esas} Esas"
    konu = ("2942 sayılı Kamulaştırma Kanununun 27. maddesi gereğince acele kamulaştırma (acele el koyma)"
            if madde == "acele" else "2942 sayılı Kamulaştırma Kanununun 10. maddesi gereğince bedel tespiti ve tescil")
    irt_f = p["irt"] if irt_fen is None else irt_fen
    mb, ib, toplam = bedeller(p, irt_f)
    yer = f"Konya İli, Ereğli İlçesi, {p['mah']} Mahallesi {p['ada']} ada {p['parsel']} parsel sayılı taşınmaz"
    s = [f"# T.C. {buyuk(mah)}", esas_satir, "", "# BİLİRKİŞİ RAPORU", f"Konu: {konu} davası.", "",
         yer, "Fen bilirkişisi (harita mühendisi) ölçümleri:",
         f"Tapu kaydındaki yüzölçümü: {tr(p['tapu'])} m²",
         f"Mülkiyet kamulaştırma alanı: {tr(p['mulk'])} m²" if p["mulk"] else "Mülkiyet kamulaştırması yoktur.",
         f"İrtifak hakkı kamulaştırma alanı: {tr(irt_f)} m²", "",
         "Bedel tespiti (ziraat mühendisi), 2942 s.K. 11. madde, net gelir yöntemi:",
         f"m² birim değeri: {tr(p['birim'])} TL/m²", f"İrtifak hakkı değer düşüklüğü oranı: %{p['oran']}"]
    if p["mulk"]:
        s.append(f"Mülkiyet bedeli: {tr(p['mulk'])} m² x {tr(p['birim'])} TL/m² = {tr(mb)} TL")
    s.append(f"İrtifak hakkı bedeli: {tr(irt_f)} m² x {tr(p['birim'])} TL/m² x %{p['oran']} = {tr(ib)} TL")
    s.append(f"Toplam kamulaştırma bedeli: {tr(toplam)} TL")
    odenecek = toplam
    if madde == "md10":
        gercek = ACELE_ODENEN[p["id"]]
        mh = gercek if mahsup is None else mahsup
        odenecek = round(toplam - mh, 2)
        s += [f"Acele kamulaştırma dosyasında depo edilen bedel: {tr(mh)} TL", f"Ödenecek fark bedel: {tr(odenecek)} TL"]
    s += ["", "Bilirkişi Kurulu (imza)"]
    pdf_yaz(kl / "1 Bilirkişi Raporu.pdf", s, taranmis)
    pdf_yaz(kl / "1.1 Muhtıra.pdf", [f"# T.C. {buyuk(mah)}", esas_satir, "", "# MUHTIRA",
                                      "Davacı TEDAŞ Genel Müdürlüğü vekiline,",
                                      f"Tespit edilen {tr(odenecek)} TL bedelin mahkememiz adına",
                                      "Vakıflar Bankası Ereğli Şubesi nezdindeki",
                                      f"TR12 0001 5001 5800 7300 0000 {p['id']:02d} IBAN numaralı hesaba",
                                      "bloke edilmek üzere yatırılması gerekmektedir."])
    if dekont:
        pdf_yaz(kl / "4 Dekont.pdf", ["# VAKIFBANK DEKONT", "İşlem: Havale/EFT", f"İşlem tutarı: {tr(odenecek)} TL",
                                      f"Açıklama: {buyuk(mah)} {esas} sayılı dosya kamulaştırma bedeli"])


def tablo_yaz(parseller):
    wb = Workbook()
    ws = wb.active
    ws.title = "EPDK-TEDAŞ SÜREÇLERİ"
    for c, g in GRUPLAR.items():
        ws.cell(row=1, column=c, value=g).font = Font(bold=True)
    ws.merge_cells(start_row=1, start_column=39, end_row=1, end_column=46)
    for i, b in enumerate(BASLIKLAR, 1):
        h = ws.cell(row=2, column=i, value=b)
        h.font, h.alignment = Font(bold=True), Alignment(wrap_text=True)
    for r, p in enumerate(parseller, 3):
        v = {2: p["id"], 9: "TEST ENH", 10: "Konya", 11: "Ereğli", 12: p["mah"], 13: p["ada"], 14: p["parsel"],
             15: "TARLA", 16: p["tapu"], 17: p["mulk"], 18: p["irt"], 19: "3.ŞAHIS",
             30: f"{p['acele'][0]}.ASHM", 31: f"{p['acele'][1]} D.İŞ"}
        if p["acele"][2]:
            toplam = ACELE_ODENEN[p["id"]]
            v.update({35: 0, 36: toplam})
            ws.cell(row=r, column=37, value=f"=AI{r}+AJ{r}")
        if p["md10"]:
            import datetime as _dt
            v.update({39: f"{p['md10'][0]}. ASHM", 40: p["md10"][1], 41: _dt.datetime(2026, 4, 29)})
        ws.cell(row=r, column=1, value=f'=CONCATENATE(B{r},"-",C{r})')
        for c, x in v.items():
            ws.cell(row=r, column=c, value=x)
    wb.save(HAT / "Kamulastirma_Tablosu.xlsx")


def uret():
    random.seed(7)
    HAT.mkdir(parents=True, exist_ok=True)
    tablo_yaz(PARSELLER)
    p1, p2, p3, p4, p5 = PARSELLER
    dava_yaz(p1, "acele")
    dava_yaz(p2, "acele", irt_fen=p2["irt"] + 8.40)              # alan hatası
    dava_yaz(p3, "acele", dekont=True)                           # tamamlanmış
    dava_yaz(p3, "md10", taranmis=True)                          # yeni, taranmış
    dava_yaz(p4, "acele", dekont=True)                           # tamamlanmış
    dava_yaz(p4, "md10", mahsup=95000.00)                        # yanlış mahsup
    dava_yaz(p5, "acele", taranmis=True, irt_fen=p5["irt"] + 0.30)  # küçük fark
    karar_yaz(p3)                                                # ID 3 md.10 gerekçeli karar
    (HAT / "5" / "8.Madde").mkdir(parents=True, exist_ok=True)
    pdf_yaz(HAT / "5" / "8.Madde" / "Uzlaşma Tutanağı.pdf", ["# UZLAŞMA TUTANAĞI"])


def gelen_uret():
    """Toplu gelen evrak klasörü: standart dışı adlarla karışık belgeler (0. adım denemesi için)."""
    global HAT
    import shutil
    asil = HAT
    gelen = asil.parent / "Gelen_Evrak"
    gecici = asil.parent / "_gecici"
    gelen.mkdir(parents=True, exist_ok=True)
    from openpyxl import load_workbook
    wb = load_workbook(asil / "Kamulastirma_Tablosu.xlsx")
    if 7 not in [c.value for c in wb.active["B"]]:
        wb.close()
        id7_ekle(klasor=False)
    HAT = gecici
    try:
        dava_yaz(ID7, "acele", taranmis=True)                       # yeni dava: rapor + muhtıra
        p4 = PARSELLER[3]
        dava_yaz(p4, "md10")                                        # ID 4 md.10 ek rapor (doğru mahsup)
        dava_yaz(PARSELLER[2], "md10", dekont=True)                 # ID 3 md.10 dekontu
        pdf_yaz(gecici / "karar.pdf", ["# T.C. EREĞLİ 10. ASLİYE HUKUK MAHKEMESİ", "D. İş No: 2026/301",
                                        "# GEREKÇELİ KARAR", "Hüküm: Davanın kabulüne, acele el koyma kararı verilmiştir."])
        pdf_yaz(gecici / "bilinmeyen.pdf", ["# T.C. KONYA 3. ASLİYE HUKUK MAHKEMESİ", "Dosya No: 2026/999 Esas",
                                             "# BİLİRKİŞİ RAPORU", "Başka bir hatta ait dosya."])
        tasi = {gecici / "7" / "27.Madde" / "1 Bilirkişi Raporu.pdf": "SCAN_0001.pdf",
                gecici / "7" / "27.Madde" / "1.1 Muhtıra.pdf": "SCAN_0002.pdf",
                gecici / "4" / "10.Madde" / "1 Bilirkişi Raporu.pdf": "ek_rapor_mahkemeden.pdf",
                gecici / "3" / "10.Madde" / "4 Dekont.pdf": "IMG_2231.pdf",
                gecici / "karar.pdf": "UYAP_indirilen_karar.pdf",
                gecici / "bilinmeyen.pdf": "evrak_15.pdf"}
        for k, ad in tasi.items():
            shutil.move(str(k), str(gelen / ad))
        shutil.copy2(asil / "1" / "27.Madde" / "1 Bilirkişi Raporu.pdf", gelen / "rapor_kopya.pdf")  # mükerrer
    finally:
        HAT = asil
        shutil.rmtree(gecici, ignore_errors=True)
    return gelen


def karar_yaz(p, kl=None, vekalet=30000.00, gider=1250.00):
    """10. madde gerekçeli kararı (hüküm fıkralarıyla)."""
    no, esas = p["md10"]
    mb, ib, toplam = bedeller(p)
    mahsup = ACELE_ODENEN[p["id"]]
    kl = kl or HAT / str(p["id"]) / "10.Madde"
    pdf_yaz(kl / "2 Gerekçeli Karar.pdf", [
        f"# T.C. EREĞLİ {no}. ASLİYE HUKUK MAHKEMESİ", f"ESAS NO: {esas}   KARAR NO: 2026/388",
        "DAVA TARİHİ: 29/04/2026   KARAR TARİHİ: 15/10/2026", "# GEREKÇELİ KARAR",
        "Gereği düşünüldü: HÜKÜM: Yukarıda açıklanan nedenlerle;",
        f"1- Davanın KABULÜ ile {p['ada']} ada {p['parsel']} parsel sayılı taşınmazın bedelinin",
        f"{tr(toplam)} TL olarak tespitine, acele kamulaştırma dosyasında depo edilen {tr(mahsup)} TL",
        f"mahsubu ile bakiye {tr(toplam - mahsup)} TL nin dava tarihinden 4 ay sonra işleyecek",
        "kanuni faizi ile birlikte davalıya ödenmesine,",
        "2- Taşınmazın davacı idare adına tapuya tesciline,",
        f"3- AAÜT gereğince hesaplanan {tr(vekalet)} TL vekalet ücretinin davacıdan alınarak davalıya verilmesine,",
        f"4- Davalı tarafından yapılan {tr(gider)} TL yargılama giderinin davacıdan alınarak davalıya verilmesine,",
        "5- Harç alınmasına yer olmadığına,",
        "6- Ek bilirkişi ücreti olarak 5.000,00 TL veya taraflarca kararlaştırılan 4.000,00 TL nin",
        "davacı tarafından mahkeme veznesine yatırılmasına,",
        "Dair, oybirliği ile karar verildi."])


def id7_ekle(klasor=True):
    """Sonradan gelen yeni rapor: tabloya satır eklenir, klasör oluşturulur."""
    from openpyxl import load_workbook
    wb = load_workbook(HAT / "Kamulastirma_Tablosu.xlsx")
    ws = wb.active
    r = ws.max_row + 1
    for c, x in {2: 7, 9: "TEST ENH", 10: "Konya", 11: "Ereğli", 12: ID7["mah"], 13: ID7["ada"], 14: ID7["parsel"],
                 15: "TARLA", 16: ID7["tapu"], 17: ID7["mulk"], 18: ID7["irt"], 30: "10.ASHM", 31: "2026/310 D.İŞ"}.items():
        ws.cell(row=r, column=c, value=x)
    wb.save(HAT / "Kamulastirma_Tablosu.xlsx")
    if klasor:
        dava_yaz(ID7, "acele")


if __name__ == "__main__":
    if "--gelen" in sys.argv:
        print("Gelen evrak klasörü hazır:", gelen_uret())
    elif "--id7" in sys.argv:
        id7_ekle()
        print("ID 7 eklendi:", HAT / "7")
    else:
        uret()
        print("Örnek hat klasörü hazır:", HAT)
