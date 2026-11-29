"""Uçtan uca akış: ilk kontrol, onay, işleme, mükerrer engelleme, sonradan gelen dosya."""
import os
import shutil
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

KOK = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(KOK))

from enh.islem import ayar_yukle, isle_calistir, kontrol_calistir  # noqa: E402

pytestmark = pytest.mark.skipif(not shutil.which("tesseract"), reason="Tesseract kurulu değil")


def _ozet(yol):
    ws = openpyxl.load_workbook(yol)["Özet"]
    h = [c.value for c in ws[1]]
    return [dict(zip(h, r)) for r in ws.iter_rows(min_row=2, values_only=True)]


def test_akis(tmp_path):
    hat = tmp_path / "Hat"
    env = dict(os.environ, ENH_ORNEK_HAT=str(hat))
    subprocess.run([sys.executable, str(KOK / "ornek_veri_uret.py")], check=True, env=env)
    tablo = hat / "Kamulastirma_Tablosu.xlsx"
    ayar = ayar_yukle()
    log = []

    rapor = kontrol_calistir(hat, tablo, ayar, log.append)
    sonuc = {(r["ID NO"], r["Madde"][:2]): r["Durum"] for r in _ozet(rapor)}
    assert sonuc == {("1", "27"): "UYGUN", ("2", "27"): "UYGUN DEĞİL", ("3", "10"): "UYARI",
                     ("4", "10"): "UYGUN DEĞİL", ("5", "27"): "UYARI"}

    isle_calistir(hat, tablo, rapor, ayar, log.append)          # yalnız ID 1 (E) işlenir
    assert isle_calistir(hat, tablo, rapor, ayar, log.append) is None  # ikinci kez: mükerrer yok
    ws = openpyxl.load_workbook(tablo).active
    assert ws.cell(row=3, column=36).value == pytest.approx(104907.55)

    rapor2 = kontrol_calistir(hat, tablo, ayar, log.append)    # ID 1 artık atlanır
    assert "1" not in {r["ID NO"] for r in _ozet(rapor2)}

    subprocess.run([sys.executable, str(KOK / "ornek_veri_uret.py"), "--id7"], check=True, env=env)
    rapor3 = kontrol_calistir(hat, tablo, ayar, log.append)
    assert {r["ID NO"] for r in _ozet(rapor3)} == {"2", "3", "4", "5", "7"}  # onaylanmayanlar + yeni gelen
