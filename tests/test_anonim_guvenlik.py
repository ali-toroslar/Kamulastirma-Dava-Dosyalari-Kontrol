"""Anonimleştirme ve ağ güvenliği testleri."""
import ast
import subprocess
import sys
from pathlib import Path

import pymupdf
import pytest
from openpyxl import Workbook, load_workbook

KOK = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(KOK))

from enh.anonim import Tanima, anonimlestir, metin_anonimlestir, tckn_gecerli  # noqa: E402
from enh.islem import ayar_yukle  # noqa: E402

ORNEK = """T.C.
ANKARA 10. ASLİYE HUKUK MAHKEMESİ
ESAS NO : 2026/144
DAVACI : TEİAŞ GENEL MÜDÜRLÜĞÜ
VEKİLİ : Av. Selin KARACA
DAVALI : Ahmet YILMAZ (TC: 10000000146) Kızılay Mah. Atatürk Cad. No: 12 D: 4 Çankaya/ANKARA
DAVALILAR: Mehmet Kaya, Ayşe Demir ve Hüseyin ÖZTÜRK
Adres: Yeni Mahalle 123. Sokak No:5 Keçiören
Tel: 0532 123 45 67  e-posta: ahmet@ornek.com
IBAN: TR33 0006 1005 1978 6457 8413 26
Ada 110 Parsel 5, irtifak alanı 961,22 m², birim fiyat 272,85 TL, bedel 104.910,15 TL
Davalı YILMAZ'a 12.450,50 TL ödenmesine, Fatma Şahin'e
Bu evrak e-imzalıdır. UYAP sisteminde AbC1d2E - FgH3i4J - kL5mN6o - pQ7r8S ile erişebilirsiniz.
Baba Adı: Hasan  Doğum Tarihi: 01.02.1960
Bilirkişi Harita Mühendisi Kemal Arslan
Karar No: 2026/55 tarih 12.03.2026, 1.250.000,00 TL faiz %24"""

GIZLI = ["Selin", "KARACA", "Ahmet", "YILMAZ", "10000000146", "Atatürk", "Mehmet", "Kaya", "Ayşe", "Demir",
         "ÖZTÜRK", "123. Sokak", "0532", "ornek.com", "TR33", "Şahin", "AbC1d2E", "Hasan", "1960", "Arslan"]
KALMALI = ["2026/144", "TEİAŞ GENEL MÜDÜRLÜĞÜ", "Ada 110 Parsel 5", "961,22", "272,85", "104.910,15",
           "12.450,50", "2026/55", "12.03.2026", "1.250.000,00", "%24", "10. ASLİYE HUKUK"]


def test_tckn():
    assert tckn_gecerli("10000000146")
    assert not tckn_gecerli("10000000147")
    assert not tckn_gecerli("01234567890")


def test_metin_karartma():
    t = Tanima()
    yeni, _ = metin_anonimlestir(ORNEK, t)
    for g in GIZLI:
        assert g not in yeni, g
    for k in KALMALI:
        assert k in yeni, k
    # aynı kişi her yerde aynı takma adı alır
    assert yeni.count(t.adlar["ahmet yılmaz"]) == 2
    assert "KISI-3, KISI-4 ve KISI-5" in yeni or ", KISI-" in yeni


def _pdf(yol: Path, metin: str):
    d = pymupdf.open()
    s = d.new_page()
    font = None
    for aday in ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", r"C:\Windows\Fonts\arial.ttf"):
        if Path(aday).exists():
            font = aday
    y = 50
    for satir in metin.splitlines():
        s.insert_text((40, y), satir, fontsize=9, fontfile=font, fontname="tr" if font else "helv")
        y += 14
    d.set_metadata({"author": "Ahmet Yilmaz"})
    d.save(yol)


def test_klasor_anonimlestir(tmp_path):
    kaynak = tmp_path / "Hat" / "4" / "10.Madde"
    kaynak.mkdir(parents=True)
    _pdf(kaynak / "2 Gerekçeli Karar - Ahmet Yılmaz.pdf", ORNEK)
    wb = Workbook()
    ws = wb.active
    ws.append(["ID NO", "ADA", "PARSEL", "MALİK ADI SOYADI", "T.C. KİMLİK NO", "İRTİFAK ALANI", "AÇIKLAMA"])
    ws.append([4, 205, 9, "Ahmet YILMAZ, Zeynep Ak", 10000000146, 700, "Davalı Ahmet Yılmaz tel 0532 123 45 67"])
    ws.append([5, 205, 3, "Mehmet Kaya", None, 1500.3, "=F2+F3"])
    wb.save(tmp_path / "Hat" / "Tablo.xlsx")
    (tmp_path / "Hat" / "not.docx").write_text("Ahmet Yılmaz")

    hedef = anonimlestir(tmp_path / "Hat", ayar_yukle(), KOK, bildir=lambda m: None)
    assert hedef == tmp_path / "Hat_ANONIM"
    assert not (hedef / "not.docx").exists()  # desteklenmeyen tür kopyalanmaz
    pdfler = list(hedef.rglob("*.pdf"))
    assert len(pdfler) == 1 and "Yılmaz" not in pdfler[0].name
    with pymupdf.open(pdfler[0]) as d:
        metin = d[0].get_text()
        assert not d.metadata.get("author")
    for g in GIZLI:
        assert g not in metin, g
    for k in ["2026/144", "961,22", "104.910,15", "2026/55"]:
        assert k in metin, k
    ws = load_workbook(hedef / "Tablo.xlsx").active
    satir = [c.value for c in ws[2]]
    assert satir[:3] == [4, 205, 9] and satir[5] == 700
    assert "Ahmet" not in str(satir) and "10000000146" not in str(satir) and "0532" not in str(satir)
    assert ws["G3"].value == "=F2+F3"
    # orijinaller değişmedi
    assert load_workbook(tmp_path / "Hat" / "Tablo.xlsx").active["D2"].value == "Ahmet YILMAZ, Zeynep Ak"
    with pytest.raises(RuntimeError):  # dolu hedefin üzerine yazmaz
        anonimlestir(tmp_path / "Hat", ayar_yukle(), KOK, bildir=lambda m: None)


AG_MODULLERI = {"socket", "ssl", "urllib", "http", "requests", "httpx", "aiohttp", "ftplib", "smtplib", "poplib",
                "imaplib", "telnetlib", "xmlrpc", "asyncio", "webbrowser", "socketserver", "urllib3", "paramiko"}


def test_kodda_ag_kullanimi_yok():
    """Program kodunda hiçbir ağ kütüphanesi kullanılmaz (tek istisna: ağı kapatan guvenlik.py)."""
    dosyalar = list((KOK / "enh").glob("*.py")) + [KOK / "ana.py"]
    for f in dosyalar:
        agac = ast.parse(f.read_text(encoding="utf-8"))
        for dugum in ast.walk(agac):
            adlar = []
            if isinstance(dugum, ast.Import):
                adlar = [a.name for a in dugum.names]
            elif isinstance(dugum, ast.ImportFrom) and dugum.module and dugum.level == 0:
                adlar = [dugum.module]
            elif isinstance(dugum, ast.Call) and getattr(dugum.func, "id", "") == "__import__":
                adlar = ["__import__"]
            for ad in adlar:
                kok_ad = ad.split(".")[0]
                if f.name == "guvenlik.py" and kok_ad == "socket":
                    continue
                assert kok_ad not in AG_MODULLERI and kok_ad != "__import__", f"{f.name}: {ad}"


def test_ag_kilidi():
    kod = (
        "import sys; sys.path.insert(0, r'%s')\n"
        "import ana\n"  # ana.py içe aktarılınca kilit devreye girer
        "import socket, urllib.request\n"
        "from enh.guvenlik import ag_kapali_mi\n"
        "assert ag_kapali_mi()\n"
        "for f in (lambda: socket.create_connection(('example.com', 80), 2),\n"
        "          lambda: socket.socket(socket.AF_INET, socket.SOCK_STREAM),\n"
        "          lambda: socket.getaddrinfo('example.com', 443),\n"
        "          lambda: urllib.request.urlopen('http://example.com', timeout=2)):\n"
        "    try:\n"
        "        f(); raise SystemExit('BAGLANTI KURULDU')\n"
        "    except SystemExit: raise\n"
        "    except Exception as e: pass\n"
        "print('KAPALI')\n" % KOK
    )
    r = subprocess.run([sys.executable, "-c", kod], capture_output=True, text=True, timeout=60)
    assert r.returncode == 0 and "KAPALI" in r.stdout, r.stdout + r.stderr
