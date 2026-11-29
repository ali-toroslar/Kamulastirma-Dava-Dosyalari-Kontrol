"""Deneme için anonim/uydurma örnek liste ve bilirkişi raporları üretir.

Gerçek veri içermez. Bazı raporlar bilerek hatalıdır (alan farkı, toplam hatası,
yanlış mahsup) ve bazıları taranmış evrak gibi görüntü PDF olarak üretilir.
Kullanım: python ornek_veri_uret.py   -> ornek/ klasörünü oluşturur
"""
import io
import sys
for _akis in (sys.stdout, sys.stderr):  # Windows konsolunda Türkçe karakter hatasını önler
    if _akis is not None and hasattr(_akis, "reconfigure"):
        _akis.reconfigure(encoding="utf-8", errors="replace")
import os
import random
from pathlib import Path

from openpyxl import Workbook
from PIL import Image, ImageFilter
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

KOK = Path(__file__).resolve().parent / "ornek"
for aday in ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", r"C:\Windows\Fonts\arial.ttf"):
    if os.path.exists(aday):
        pdfmetrics.registerFont(TTFont("TR", aday))
        break


def tr(x, ondalik=2):
    s = f"{x:,.{ondalik}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


# (ada, parsel, mahalle, tapu, mulk, irtifak, birim, oran, muhdesat)
PARSELLER = [
    dict(ada=112, parsel=45, mah="Akçaşehir", tapu=12450.00, mulk=64.00, irt=1820.50, birim=287.50, oran=40, muh=0),
    dict(ada=112, parsel=46, mah="Akçaşehir", tapu=8730.25, mulk=0.00, irt=950.00, birim=290.00, oran=40, muh=0),
    dict(ada=113, parsel=7, mah="Akçaşehir", tapu=15200.00, mulk=81.00, irt=2104.75, birim=275.00, oran=40, muh=0),
    dict(ada=205, parsel=3, mah="Kayalı", tapu=6400.00, mulk=64.00, irt=1500.30, birim=410.00, oran=35, muh=4500.00),
    dict(ada=112, parsel=50, mah="Akçaşehir", tapu=9900.00, mulk=64.00, irt=1200.00, birim=340.00, oran=40, muh=0),
    dict(ada=205, parsel=9, mah="Kayalı", tapu=5100.00, mulk=0.00, irt=700.00, birim=480.00, oran=35, muh=0),
]
ACELE = [("Ereğli 1. Asliye Hukuk Mahkemesi", f"2026/{145 + i}") for i in range(6)]
MD10 = {4: ("Ereğli 2. Asliye Hukuk Mahkemesi", "2027/12", 150000.00),
        5: ("Ereğli 2. Asliye Hukuk Mahkemesi", "2027/13", 98500.00)}


def liste_yaz(yol):
    wb = Workbook()
    ws = wb.active
    ws.title = "Parseller"
    bas = ["Hat Adı", "İl", "İlçe", "Mahalle/Köy", "Ada", "Parsel", "Tapu Alanı (m²)", "Niteliği",
           "Talep Mülkiyet Alanı (m²)", "Talep İrtifak Alanı (m²)", "Direk No",
           "Acele Mahkeme", "Acele Esas No", "Acele Banka", "Acele Hesap/IBAN", "Acele Yatırılan Toplam Bedel (TL)",
           "Md10 Mahkeme", "Md10 Esas No", "Md10 Banka", "Md10 Hesap/IBAN", "Durum"]
    ws.append(bas)
    for i, p in enumerate(PARSELLER):
        md = MD10.get(i)
        ws.append(["154 kV Örnek ENH", "Konya", "Ereğli", p["mah"], p["ada"], p["parsel"], p["tapu"], "Tarla",
                   p["mulk"], p["irt"], f"D-{30 + i}", ACELE[i][0], ACELE[i][1], "Örnek Bankası Ereğli Şb.",
                   "TR00 0000 0000 0000 0000 0000 01", md[2] if md else None,
                   md[0] if md else None, md[1] if md else None,
                   "Örnek Bankası Ereğli Şb." if md else None, "TR00 0000 0000 0000 0000 0000 02" if md else None,
                   "Acele el atma kararı çıktı" if md else "Rapor bekleniyor"])
    wb.save(yol)


def pdf_yaz(yol, satirlar, taranmis=False):
    tampon = io.BytesIO()
    c = canvas.Canvas(tampon, pagesize=A4)
    y = 800
    for s in satirlar:
        kalin = s.startswith("#")
        c.setFont("TR", 13 if kalin else 11)
        c.drawString(60 if not kalin else 150, y, s.lstrip("# "))
        y -= 24 if kalin else 19
    c.save()
    if not taranmis:
        Path(yol).write_bytes(tampon.getvalue())
        return
    import pymupdf
    with pymupdf.open(stream=tampon.getvalue(), filetype="pdf") as d:
        pix = d[0].get_pixmap(dpi=200)
    img = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
    img = img.rotate(random.uniform(-0.8, 0.8), fillcolor=255, expand=False).filter(ImageFilter.GaussianBlur(0.6))
    gurultu = Image.effect_noise(img.size, 18).point(lambda v: 255 if v > 120 else 230)
    img = Image.composite(img, gurultu, img.point(lambda v: 255 if v < 200 else 0))
    img.save(yol, "PDF", resolution=200)


def baslik(mah, esas, tur, dava):
    madde = ("2942 sayılı Kamulaştırma Kanununun 27. maddesi gereğince acele kamulaştırma (acele el koyma)"
             if dava == "acele" else "2942 sayılı Kamulaştırma Kanununun 10. maddesi gereğince bedel tespiti ve tescil")
    return [f"# T.C. {mah.replace('i', 'İ').replace('ı', 'I').upper()}", f"Dosya No: {esas} Esas", "",
            f"# {tur}", f"Konu: {madde} davası.", ""]


def raporlar_yaz(klasor):
    random.seed(7)
    for i, p in enumerate(PARSELLER):
        for dava in ("acele", "md10"):
            if (dava == "md10") != (i in MD10):  # 5. ve 6. parseller md.10 aşamasında
                continue
            mah, esas = (ACELE[i] if dava == "acele" else MD10[i][:2])
            yer = f"Konya İli, Ereğli İlçesi, {p['mah']} Mahallesi {p['ada']} ada {p['parsel']} parsel sayılı taşınmaz"
            # --- Fen raporu ---
            irt_fen = p["irt"] + (8.40 if i == 1 else 0.30 if i == 3 else 0)  # bilerek hatalı: 2. parsel büyük, 4. küçük fark
            fen = baslik(mah, esas, "FEN BİLİRKİŞİ RAPORU", dava) + [
                f"{yer}", "üzerinde mahallinde keşif yapılmış, ölçü ve hesaplar aşağıda sunulmuştur.", "",
                f"Tapu kaydındaki yüzölçümü: {tr(p['tapu'])} m²",
                f"Mülkiyet kamulaştırma alanı: {tr(p['mulk'])} m²" if p["mulk"] else "Mülkiyet kamulaştırması yoktur.",
                f"İrtifak hakkı kamulaştırma alanı: {tr(irt_fen)} m²", "",
                "Ekli krokide gösterildiği şekilde hesaplanmıştır.", "", "Fen Bilirkişi", "Harita Mühendisi (imza)"]
            ad = f"{dava}_{esas.replace('/', '-')}_fen.pdf"
            pdf_yaz(klasor / ad, fen, taranmis=(i in (0, 4)))
            # --- Bedel raporu ---
            irt_b = irt_fen if i == 3 else p["irt"]  # 4. parselde bedel raporu fen alanını kullanır
            mb = round(p["mulk"] * p["birim"], 2)
            ib = round(irt_b * p["birim"] * p["oran"] / 100, 2)
            toplam = round(mb + ib + p["muh"], 2)
            yazilan_toplam = toplam + 100 if i == 2 else toplam  # bilerek toplama hatası
            bed = baslik(mah, esas, "BEDEL TESPİT BİLİRKİŞİ RAPORU", dava) + [
                yer, "Niteliği: Tarla. Değerleme 2942 s.K. 11. madde uyarınca net gelir yöntemiyle yapılmıştır.", "",
                f"Kamulaştırılacak alanlar: Mülkiyet alanı {tr(p['mulk'])} m², irtifak alanı {tr(irt_b)} m²",
                f"m² birim değeri: {tr(p['birim'])} TL/m²",
                f"İrtifak hakkı değer düşüklüğü oranı: %{p['oran']}", ""]
            if p["mulk"]:
                bed.append(f"Mülkiyet bedeli: {tr(p['mulk'])} m² x {tr(p['birim'])} TL/m² = {tr(mb)} TL")
            bed.append(f"İrtifak hakkı bedeli: {tr(irt_b)} m² x {tr(p['birim'])} TL/m² x %{p['oran']} = {tr(ib)} TL")
            if p["muh"]:
                bed.append(f"Ağaç bedeli: {tr(p['muh'])} TL")
            bed.append(f"Toplam kamulaştırma bedeli: {tr(yazilan_toplam)} TL")
            if dava == "md10":
                mahsup = 95000.00 if i == 5 else MD10[i][2]  # bilerek yanlış mahsup
                bed += [f"Acele kamulaştırma dosyasında depo edilen bedel: {tr(mahsup)} TL",
                        f"Ödenecek fark bedel: {tr(toplam - mahsup)} TL"]
            bed += ["", "Bedel Tespit Bilirkişi Kurulu", "Ziraat Mühendisi, İnşaat Mühendisi (imza)"]
            ad = f"{dava}_{esas.replace('/', '-')}_bedel.pdf"
            pdf_yaz(klasor / ad, bed, taranmis=(i in (2, 4)))


if __name__ == "__main__":
    (KOK / "Raporlar").mkdir(parents=True, exist_ok=True)
    liste_yaz(KOK / "Ana_Liste_Ornek.xlsx")
    raporlar_yaz(KOK / "Raporlar")
    print("Örnek veriler hazır:", KOK)
