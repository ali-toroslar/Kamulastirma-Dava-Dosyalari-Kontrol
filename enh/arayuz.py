"""Basit masaüstü arayüzü (Tkinter, .exe içinde gelir; ek kurulum gerekmez).

Program bir kez kurulur; her hat için yalnızca hat klasörü ve tablo seçilir. Son seçimler hatırlanır.
"""
from __future__ import annotations

import datetime as dt
import json
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .dagitim import plan_olustur, plan_uygula, plan_yaz
from .islem import KOK, ayar_yukle, calisma_klasoru, isle_calistir, kontrol_calistir, son_kontrol_raporu
from .tablo import tablo_oku

HAFIZA = Path(os.environ.get("APPDATA") or KOK) / "ENH_Kontrol" / "son_secimler.json"


def _ac(yol):
    if yol and hasattr(os, "startfile"):
        os.startfile(str(yol))


def calistir():
    ayar = ayar_yukle()
    kok = tk.Tk()
    kok.title("ENH Bilirkişi Raporu Kontrol")
    kok.geometry("880x600")

    hafiza = json.loads(HAFIZA.read_text(encoding="utf-8")) if HAFIZA.exists() else {}
    hat = tk.StringVar(value=hafiza.get("hat", ""))
    tablo = tk.StringVar(value=hafiza.get("tablo", ""))
    gelen = tk.StringVar(value=hafiza.get("gelen", ""))
    dogrulama = tk.BooleanVar(value=False)
    kuyruk: queue.Queue = queue.Queue()

    def hat_sec():
        y = filedialog.askdirectory(title="Hat klasörünü seçin (içinde ID klasörleri olan)")
        if y:
            hat.set(y)
            xs = sorted(Path(y).glob("*.xlsx"))
            if xs and not tablo.get():
                tablo.set(str(xs[0]))

    def gelen_sec():
        y = filedialog.askdirectory(title="Toplu gelen evrakın bulunduğu klasör")
        if y:
            gelen.set(y)

    def tablo_sec():
        y = filedialog.askopenfilename(title="Kamulaştırma tablosu", filetypes=[("Excel", "*.xlsx")])
        if y:
            tablo.set(y)

    ust = ttk.Frame(kok, padding=10)
    ust.pack(fill="x")
    for etiket, deg, komut in (("Hat klasörü", hat, hat_sec), ("Kamulaştırma tablosu (Excel)", tablo, tablo_sec),
                                ("Gelen evrak klasörü (0. adım)", gelen, gelen_sec)):
        f = ttk.Frame(ust)
        f.pack(fill="x", pady=3)
        ttk.Label(f, text=etiket, width=28).pack(side="left")
        ttk.Entry(f, textvariable=deg).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(f, text="Seç…", command=komut).pack(side="left")
    ttk.Checkbutton(ust, text="Daha önce tamamlanmış dosyaları da tabloyla karşılaştır (doğrulama, tabloya yazmaz)",
                    variable=dogrulama).pack(anchor="w", pady=4)

    log = tk.Text(kok, height=22, wrap="word")
    log.pack(fill="both", expand=True, padx=10, pady=6)

    def bildir(m):
        kuyruk.put(m)

    def dongu():
        while not kuyruk.empty():
            m = kuyruk.get()
            if isinstance(m, tuple) and m[0] == "plan":
                plan_onayla(m[1])
                continue
            if isinstance(m, tuple):
                for b in butonlar:
                    b.state(["!disabled"])
                _ac(m[1])
                continue
            log.insert("end", str(m) + "\n")
            log.see("end")
        kok.after(150, dongu)

    def hazir() -> bool:
        if not hat.get() or not tablo.get():
            messagebox.showwarning("Eksik", "Hat klasörünü ve tabloyu seçin.")
            return False
        HAFIZA.parent.mkdir(parents=True, exist_ok=True)
        HAFIZA.write_text(json.dumps({"hat": hat.get(), "tablo": tablo.get(), "gelen": gelen.get()}, ensure_ascii=False), encoding="utf-8")
        return True

    def arka_planda(is_):
        for b in butonlar:
            b.state(["disabled"])

        def calis():
            ac = None
            try:
                ac = is_()
            except Exception as e:
                bildir(f"HATA: {e}")
            kuyruk.put(("bitti", ac))

        threading.Thread(target=calis, daemon=True).start()

    def adim0():
        if not hazir():
            return
        if not gelen.get():
            messagebox.showwarning("Eksik", "Gelen evrak klasörünü seçin.")
            return

        def calis():
            try:
                tb = tablo_oku(Path(tablo.get()), ayar)
                plan = plan_olustur(Path(gelen.get()), Path(hat.get()), tb, ayar, bildir,
                                    calisma_klasoru(Path(hat.get()), ayar) / "Okuma_Kayitlari")
                kuyruk.put(("plan", plan))
            except Exception as e:
                bildir(f"HATA: {e}")
                kuyruk.put(("bitti", None))
        for b in butonlar:
            b.state(["disabled"])
        threading.Thread(target=calis, daemon=True).start()

    def plan_onayla(plan):
        ck = calisma_klasoru(Path(hat.get()), ayar)
        damga = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        n = {d: sum(1 for p in plan if p.durum == d) for d in ("Taşınacak", "Mükerrer", "Eşleşmedi", "Okunamadı")}
        if not plan:
            bildir("Gelen klasöründe PDF/görüntü yok.")
        elif messagebox.askyesno("Dağıtım planı",
                                 f"Taşınacak: {n['Taşınacak']}\nMükerrer (zaten klasörde): {n['Mükerrer']}\n"
                                 f"Eşleşmeyen: {n['Eşleşmedi'] + n['Okunamadı']}\n\n"
                                 "Dosyalar klasörlerine taşınsın mı? Eşleşmeyenler '_Eslesmeyen' klasörüne alınır."):
            plan_uygula(plan, Path(gelen.get()), bildir)
            y = plan_yaz(plan, ck / "Dagitim" / f"Dagitim_Kaydi_{damga}.xlsx", True)
            bildir(f"Dağıtım kaydı: {y}")
            _ac(y)
        else:
            y = plan_yaz(plan, ck / "Dagitim" / f"Dagitim_Plani_{damga}.xlsx")
            bildir(f"Hiçbir dosya taşınmadı. Plan: {y}")
            _ac(y)
        for b in butonlar:
            b.state(["!disabled"])

    def adim1():
        if hazir():
            def is_():
                y = kontrol_calistir(Path(hat.get()), Path(tablo.get()), ayar, bildir, dogrulama.get())
                bildir("Kontrol raporunu inceleyin, 'Onay' sütununu düzenleyip kaydedin, sonra 2. adımı çalıştırın.")
                return y
            arka_planda(is_)

    def adim2():
        if not hazir():
            return
        try:
            rapor = son_kontrol_raporu(Path(hat.get()), ayar)
        except FileNotFoundError as e:
            messagebox.showwarning("Eksik", str(e))
            return
        if not messagebox.askyesno("Onay", f"{rapor.name} içindeki 'E' ile onaylı dosyalar tabloya yazılacak ve "
                                           "ödeme emri hazırlanacak. Tablonun yedeği alınır. Devam edilsin mi?\n\n"
                                           "(Tablo Excel'de açıksa önce kapatın.)"):
            return
        arka_planda(lambda: isle_calistir(Path(hat.get()), Path(tablo.get()), rapor, ayar, bildir))

    alt = ttk.Frame(kok, padding=(10, 0, 10, 10))
    alt.pack(fill="x")
    butonlar = [ttk.Button(alt, text="0. Gelen Evrakı Dağıt", command=adim0),
                ttk.Button(alt, text="1. Yeni Raporları Kontrol Et", command=adim1),
                ttk.Button(alt, text="2. Onaylananları Tabloya İşle + Ödeme Emri", command=adim2)]
    for b in butonlar:
        b.pack(side="left", padx=4)
    ttk.Button(alt, text="Kayıt Klasörünü Aç",
               command=lambda: _ac(calisma_klasoru(Path(hat.get()), ayar)) if hat.get() else None).pack(side="right")

    dongu()
    kok.mainloop()
