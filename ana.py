"""Komut satırı kullanımı.

  Kontrol:     python ana.py kontrol --liste Liste.xlsx --raporlar Raporlar --cikti Cikti
  Ödeme emri:  python ana.py odeme --kontrol Cikti/Kontrol_Raporu_....xlsx --liste Liste.xlsx --cikti Cikti
  Arayüz:      python ana.py   (parametresiz)
"""
import argparse
import sys
for _akis in (sys.stdout, sys.stderr):  # Windows konsolunda Türkçe karakter hatasını önler
    if _akis is not None and hasattr(_akis, "reconfigure"):
        _akis.reconfigure(encoding="utf-8", errors="replace")
from pathlib import Path

from enh.islem import ayar_yukle, kontrol_calistir, odeme_emri_calistir


def main():
    if len(sys.argv) == 1:
        from enh.arayuz import calistir
        return calistir()
    p = argparse.ArgumentParser(description="ENH bilirkişi raporu kontrol programı")
    alt = p.add_subparsers(dest="komut", required=True)
    k = alt.add_parser("kontrol")
    k.add_argument("--liste", required=True, type=Path)
    k.add_argument("--raporlar", required=True, type=Path)
    k.add_argument("--cikti", default=Path("Cikti"), type=Path)
    o = alt.add_parser("odeme")
    o.add_argument("--kontrol", required=True, type=Path)
    o.add_argument("--liste", required=True, type=Path)
    o.add_argument("--cikti", default=Path("Cikti"), type=Path)
    for a in (k, o):
        a.add_argument("--ayarlar", type=Path, default=None)
    args = p.parse_args()
    ayar = ayar_yukle(args.ayarlar)
    args.cikti.mkdir(parents=True, exist_ok=True)
    if args.komut == "kontrol":
        kontrol_calistir(args.liste, args.raporlar, args.cikti, ayar)
    else:
        odeme_emri_calistir(args.kontrol, args.liste, args.cikti, ayar)


if __name__ == "__main__":
    main()
