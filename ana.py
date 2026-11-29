r"""Komut satırı kullanımı.

  1. Kontrol:  ENH_Kontrol.exe kontrol --hat "D:\Hatlar\Test" --tablo "D:\Hatlar\Test\Tablo.xlsx" [--dogrulama]
  2. İşle:     ENH_Kontrol.exe isle --hat "D:\Hatlar\Test" --tablo "...\Tablo.xlsx" [--kontrol rapor.xlsx]
  Arayüz:      ENH_Kontrol.exe   (parametresiz)
"""
import argparse
import sys
for _akis in (sys.stdout, sys.stderr):  # Windows konsolunda Türkçe karakter hatasını önler
    if _akis is not None and hasattr(_akis, "reconfigure"):
        _akis.reconfigure(encoding="utf-8", errors="replace")
from pathlib import Path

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
    for a in (k, i):
        a.add_argument("--hat", required=True, type=Path)
        a.add_argument("--tablo", required=True, type=Path)
        a.add_argument("--ayarlar", type=Path, default=None)
    args = p.parse_args()
    ayar = ayar_yukle(args.ayarlar)
    if args.komut == "kontrol":
        kontrol_calistir(args.hat, args.tablo, ayar, dogrulama=args.dogrulama)
    else:
        rapor = args.kontrol or son_kontrol_raporu(args.hat, ayar)
        isle_calistir(args.hat, args.tablo, rapor, ayar)

if __name__ == "__main__":
    main()
