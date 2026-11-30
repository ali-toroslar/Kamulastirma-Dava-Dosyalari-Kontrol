r"""Komut satırı kullanımı.

  --madde 27 veya --madde 10 ile yalnızca o maddenin dosyaları işlenir (iki ayrı akış).
  0. Dağıt:    ENH_Kontrol.exe dagit --gelen "D:\Gelen" --hat "D:\Hatlar\Test" --tablo "...\Tablo.xlsx" [--uygula]
  1. Kontrol:  ENH_Kontrol.exe kontrol --hat "D:\Hatlar\Test" --tablo "D:\Hatlar\Test\Tablo.xlsx" [--dogrulama]
  2. İşle:     ENH_Kontrol.exe isle --hat "D:\Hatlar\Test" --tablo "...\Tablo.xlsx" [--kontrol rapor.xlsx]
  Anonim kopya: ENH_Kontrol.exe anonim --klasor "D:\Hatlar\Test\4"   (kişisel veriler karartılır)
  Arayüz:      ENH_Kontrol.exe   (parametresiz)
"""
import argparse
import datetime as dt
import sys
for _akis in (sys.stdout, sys.stderr):  # Windows konsolunda Türkçe karakter hatasını önler
    if _akis is not None and hasattr(_akis, "reconfigure"):
        _akis.reconfigure(encoding="utf-8", errors="replace")
from pathlib import Path

from enh.guvenlik import ag_kapat

ag_kapat()  # program hiçbir ağ bağlantısı kuramaz (kişisel veri güvenliği)

from enh.islem import ayar_yukle, isle_calistir, kontrol_calistir, son_kontrol_raporu


def main():
    if len(sys.argv) == 1:
        from enh.arayuz import calistir
        return calistir()
    p = argparse.ArgumentParser(description="ENH bilirkişi raporu kontrol programı")
    alt = p.add_subparsers(dest="komut", required=True)
    k = alt.add_parser("kontrol", help="Yeni raporları oku ve kontrol et")
    k.add_argument("--dogrulama", action="store_true", help="Tamamlanmış dosyaları da tabloyla karşılaştır")
    i = alt.add_parser("isle", help="Onaylananları tabloya yaz, ödeme emri üret")
    i.add_argument("--kontrol", type=Path, default=None, help="Boşsa en son kontrol raporu")
    d = alt.add_parser("dagit", help="Toplu gelen evrakı ID/madde klasörlerine dağıt")
    d.add_argument("--gelen", required=True, type=Path)
    d.add_argument("--uygula", action="store_true", help="Verilmezse yalnızca plan hazırlanır, dosya taşınmaz")
    k.add_argument("--odeme-tarihi", default=None, help="10. madde faiz hesabı için ödeme tarihi (gg.aa.yyyy), boşsa bugün")
    an = alt.add_parser("anonim", help="Kişisel verileri karartılmış kopya üret (klasör_ANONIM)")
    an.add_argument("--klasor", required=True, type=Path)
    an.add_argument("--hedef", type=Path, default=None, help="Boşsa <klasör>_ANONIM")
    an.add_argument("--ayarlar", type=Path, default=None)
    for a in (k, i, d):
        a.add_argument("--madde", choices=["27", "10"], default=None, help="27 = acele akışı, 10 = bedel tespit akışı")
        a.add_argument("--hat", required=True, type=Path)
        a.add_argument("--tablo", required=True, type=Path)
        a.add_argument("--ayarlar", type=Path, default=None)
    args = p.parse_args()
    ayar = ayar_yukle(args.ayarlar)
    if args.komut == "anonim":
        from enh.anonim import anonimlestir
        from enh.islem import KOK
        anonimlestir(args.klasor, ayar, KOK, hedef=args.hedef)
        return
    madde = {"27": "acele", "10": "md10"}.get(args.madde)
    if args.komut == "dagit":
        from enh.dagitim import dagit
        dagit(args.gelen, args.hat, args.tablo, ayar, uygula=args.uygula, madde=madde)
    elif args.komut == "kontrol":
        ot = dt.datetime.strptime(args.odeme_tarihi, "%d.%m.%Y").date() if args.odeme_tarihi else None
        kontrol_calistir(args.hat, args.tablo, ayar, dogrulama=args.dogrulama, madde=madde, odeme_tarihi=ot)
    else:
        rapor = args.kontrol or son_kontrol_raporu(args.hat, ayar, madde)
        isle_calistir(args.hat, args.tablo, rapor, ayar, madde_filtre=madde)

if __name__ == "__main__":
    main()
