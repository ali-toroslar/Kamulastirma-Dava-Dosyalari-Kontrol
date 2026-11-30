"""İşlem kaydı: hangi dava dosyasının hangi rapor sürümüyle işlendiğini tutar.

Kayıt, hat klasöründeki _ENH_Kontrol\\Islem_Kaydi.xlsx dosyasıdır; Excel'le açılıp okunabilir.
Bir dosyayı yeniden işletmek için ilgili satırı bu dosyadan silmek yeterlidir.
"""
from __future__ import annotations

import datetime as dt
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

BASLIKLAR = ["ID NO", "Madde", "Aşama", "Rapor Özeti", "İşlem Tarihi", "Durum", "Esas No",
             "Toplam Bedel", "Ödenecek Tutar", "Ödeme Emri Dosyası", "Klasör"]


class IslemKaydi:
    def __init__(self, yol: Path):
        self.yol = Path(yol)
        self.satirlar: list[dict] = []
        if self.yol.exists():
            ws = load_workbook(self.yol).active
            bas = [c.value for c in ws[1]]
            for r in ws.iter_rows(min_row=2, values_only=True):
                if any(r):
                    self.satirlar.append(dict(zip(bas, r)))

    def bul(self, id_no: str, madde: str, asama: str = "rapor") -> list[dict]:
        return [s for s in self.satirlar if str(s.get("ID NO")) == str(id_no) and s.get("Madde") == madde
                and (s.get("Aşama") or "rapor") == asama]

    def durum(self, id_no: str, madde: str, ozet: str, asama: str = "rapor") -> tuple[str, dict | None]:
        """'yeni' | 'islendi' (aynı belge) | 'rapor_degisti' (önce işlenmiş, belge değişmiş)"""
        onceki = self.bul(id_no, madde, asama)
        if not onceki:
            return "yeni", None
        ayni = [s for s in onceki if s.get("Rapor Özeti") == ozet]
        return ("islendi", ayni[-1]) if ayni else ("rapor_degisti", onceki[-1])

    def ekle(self, **kw):
        kw.setdefault("İşlem Tarihi", dt.datetime.now().strftime("%d.%m.%Y %H:%M"))
        self.satirlar.append(kw)

    def kaydet(self):
        self.yol.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws = wb.active
        ws.title = "İşlem Kaydı"
        ws.append(BASLIKLAR)
        for c in ws[1]:
            c.font = Font(bold=True)
        for s in self.satirlar:
            ws.append([s.get(b) for b in BASLIKLAR])
        for i, gen in enumerate([8, 8, 8, 18, 17, 30, 12, 15, 15, 32, 50], 1):
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = gen
        wb.save(self.yol)
