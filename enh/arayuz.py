"""Basit masaüstü arayüzü (Tkinter, Python ile birlikte gelir; ek kurulum gerekmez)."""
from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from .islem import KOK, ayar_yukle, kontrol_calistir, odeme_emri_calistir


def calistir():
    ayar = ayar_yukle()
    kok = tk.Tk()
    kok.title("ENH Bilirkişi Raporu Kontrol")
    kok.geometry("820x560")

    degisken = {ad: tk.StringVar() for ad in ("liste", "raporlar", "cikti", "kontrol")}
    degisken["cikti"].set(str(KOK / "Cikti"))
    kuyruk: queue.Queue = queue.Queue()

    def sec(ad, klasor=False, kaydet=False):
        if klasor:
            yol = filedialog.askdirectory()
        else:
            yol = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if yol:
            degisken[ad].set(yol)

    def satir(ust, etiket, ad, klasor=False):
        f = ttk.Frame(ust)
        f.pack(fill="x", pady=3)
        ttk.Label(f, text=etiket, width=26).pack(side="left")
        ttk.Entry(f, textvariable=degisken[ad]).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(f, text="Seç…", command=lambda: sec(ad, klasor)).pack(side="left")

    ust = ttk.Frame(kok, padding=10)
    ust.pack(fill="x")
    satir(ust, "Ana parsel listesi (Excel)", "liste")
    satir(ust, "Rapor klasörü (PDF/TIFF/JPG)", "raporlar", klasor=True)
    satir(ust, "Çıktı klasörü", "cikti", klasor=True)
    satir(ust, "Kontrol raporu (2. adım için)", "kontrol")

    log = tk.Text(kok, height=20, wrap="word")
    log.pack(fill="both", expand=True, padx=10, pady=6)

    def bildir(m):
        kuyruk.put(m)

    def dongu():
        while not kuyruk.empty():
            m = kuyruk.get()
            if isinstance(m, tuple) and m[0] == "bitti":
                for b in butonlar:
                    b.state(["!disabled"])
                if m[1]:
                    degisken["kontrol"].set(str(m[1]))
                if m[2]:
                    os.startfile(m[2]) if hasattr(os, "startfile") else None
                continue
            log.insert("end", str(m) + "\n")
            log.see("end")
        kok.after(150, dongu)

    def arka_planda(is_):
        for b in butonlar:
            b.state(["disabled"])

        def calis():
            sonuc_kontrol, ac = None, None
            try:
                sonuc_kontrol, ac = is_()
            except Exception as e:
                bildir(f"HATA: {e}")
            kuyruk.put(("bitti", sonuc_kontrol, ac))

        threading.Thread(target=calis, daemon=True).start()

    def adim1():
        if not degisken["liste"].get() or not degisken["raporlar"].get():
            messagebox.showwarning("Eksik", "Ana listeyi ve rapor klasörünü seçin.")
            return
        cikti = Path(degisken["cikti"].get())
        cikti.mkdir(parents=True, exist_ok=True)

        def is_():
            yol = kontrol_calistir(Path(degisken["liste"].get()), Path(degisken["raporlar"].get()), cikti, ayar, bildir)
            bildir("Kontrol raporunu açıp 'Onay' sütununu gözden geçirin, kaydedin, sonra 2. adımı çalıştırın.")
            return yol, yol
        arka_planda(is_)

    def adim2():
        if not degisken["kontrol"].get() or not degisken["liste"].get():
            messagebox.showwarning("Eksik", "Ana listeyi ve kontrol raporunu seçin.")
            return
        cikti = Path(degisken["cikti"].get())

        def is_():
            odeme, _ = odeme_emri_calistir(Path(degisken["kontrol"].get()), Path(degisken["liste"].get()), cikti, ayar, bildir)
            return None, odeme
        arka_planda(is_)

    alt = ttk.Frame(kok, padding=(10, 0, 10, 10))
    alt.pack(fill="x")
    butonlar = [
        ttk.Button(alt, text="1. Raporları Oku ve Kontrol Et", command=adim1),
        ttk.Button(alt, text="2. Ödeme Emri Oluştur", command=adim2),
    ]
    for b in butonlar:
        b.pack(side="left", padx=4)
    ttk.Button(alt, text="Çıktı Klasörünü Aç",
               command=lambda: os.startfile(degisken["cikti"].get()) if hasattr(os, "startfile") else None).pack(side="right")

    dongu()
    kok.mainloop()
