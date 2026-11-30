"""Sade masaüstü arayüzü (Tkinter, .exe içinde gelir).

Açılışta iki seçenek vardır: "27. Madde Kontrol" (acele kamulaştırma) ve "10. Madde Kontrol"
(bedel tespit ve tescil). Her akış yalnızca kendi dosyalarını görür, kendi ödeme emrini üretir.
Son seçimler kullanıcının kendi profilinde hatırlanır.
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
AKIS = {
    "acele": ("27. Madde Kontrol", "Acele kamulaştırma: bilirkişi raporu kontrolü ve ödeme emri"),
    "md10": ("10. Madde Kontrol", "Bedel tespit ve tescil: bilirkişi raporu, gerekçeli karar (faiz, vekâlet ücreti...) ve ödeme emri"),
}


def _ac(yol):
    if yol and hasattr(os, "startfile"):
        os.startfile(str(yol))


def _hafiza_oku() -> dict:
    try:
        return json.loads(HAFIZA.read_text(encoding="utf-8"))
    except Exception:
        return {}


def calistir():
    ayar = ayar_yukle()
    kok = tk.Tk()
    kok.title("ENH Kamulaştırma Kontrol")
    kok.geometry("900x640")
    stil = ttk.Style()
    stil.configure("Buyuk.TButton", font=("Segoe UI", 14, "bold"), padding=18)
    cerceve = {"f": None}

    def temizle():
        if cerceve["f"]:
            cerceve["f"].destroy()
        cerceve["f"] = ttk.Frame(kok, padding=16)
        cerceve["f"].pack(fill="both", expand=True)
        return cerceve["f"]

    def acilis():
        f = temizle()
        ttk.Label(f, text="Hangi işlemi yapacaksınız?", font=("Segoe UI", 16, "bold")).pack(pady=(30, 20))
        for madde, (ad, acik) in AKIS.items():
            ttk.Button(f, text=ad, style="Buyuk.TButton", command=lambda m=madde: akis(m)).pack(fill="x", padx=120, pady=6)
            ttk.Label(f, text=acik, foreground="#555").pack(pady=(0, 14))
        ttk.Separator(f).pack(fill="x", padx=120, pady=(6, 10))
        ttk.Button(f, text="Kişisel Verileri Anonimleştir", command=anonim_ekrani).pack(padx=120, pady=4)
        ttk.Label(f, text="Belgeleri birisiyle paylaşmadan önce: ad, TC no, IBAN, adres, telefon karartılmış kopya üretir",
                  foreground="#555").pack()
        ttk.Label(f, text="Bu program internete bağlanmaz; tüm işlemler bu bilgisayarda yapılır.",
                  foreground="#2e7d32").pack(side="bottom", pady=6)

    def anonim_ekrani():
        from .anonim import anonimlestir, hedef_klasor

        f = temizle()
        kuyruk: queue.Queue = queue.Queue()
        kaynak = tk.StringVar()
        ust = ttk.Frame(f)
        ust.pack(fill="x")
        ttk.Button(ust, text="← Geri", command=acilis).pack(side="left")
        ttk.Label(ust, text="Kişisel Verileri Anonimleştir", font=("Segoe UI", 15, "bold")).pack(side="left", padx=12)
        ttk.Label(f, justify="left", wraplength=840, text=(
            "Seçtiğiniz klasördeki PDF, taranmış görüntü ve Excel dosyalarının kişisel veriler karartılmış kopyası, "
            "klasörün yanına '<klasör adı>_ANONIM' adıyla kaydedilir. Orijinal dosyalara dokunulmaz.\n"
            "Karartılanlar: ad-soyad, TC kimlik no, IBAN, telefon, e-posta, adres, doğum bilgisi, baba/ana adı, "
            "UYAP doğrulama kodu, QR kod/imza resimleri. Kalanlar: esas no, ada/parsel, alanlar, tutarlar, tarihler.\n"
            "ÖNEMLİ: Ad tanıma %100 değildir. Paylaşmadan önce kopyaların her sayfasını açıp gözle kontrol edin.")
        ).pack(fill="x", pady=8)
        r = ttk.Frame(f)
        r.pack(fill="x", pady=3)
        ttk.Label(r, text="Klasör", width=12).pack(side="left")
        ttk.Entry(r, textvariable=kaynak).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(r, text="Seç…", command=lambda: kaynak.set(
            filedialog.askdirectory(title="Anonimleştirilecek klasör") or kaynak.get())).pack(side="left")
        log = tk.Text(f, height=16, wrap="word")
        log.pack(fill="both", expand=True, pady=8)
        dugme = ttk.Button(f, text="Anonim Kopya Oluştur")
        dugme.pack(anchor="w")

        def baslat():
            if not kaynak.get():
                messagebox.showwarning("Eksik", "Klasör seçin.")
                return
            dugme.state(["disabled"])

            def calis():
                out = None
                try:
                    out = anonimlestir(Path(kaynak.get()), ayar, KOK, kuyruk.put)
                except Exception as e:
                    kuyruk.put(f"HATA: {e}")
                kuyruk.put(("bitti", out))
            threading.Thread(target=calis, daemon=True).start()

        def dongu():
            if not log.winfo_exists():
                return
            while not kuyruk.empty():
                m = kuyruk.get()
                if isinstance(m, tuple):
                    dugme.state(["!disabled"])
                    _ac(m[1])
                else:
                    log.insert("end", str(m) + "\n")
                    log.see("end")
            kok.after(150, dongu)
        dugme.configure(command=baslat)
        dongu()

    def akis(madde: str):
        f = temizle()
        hafiza = _hafiza_oku().get(madde, {})
        hat = tk.StringVar(value=hafiza.get("hat", ""))
        tablo = tk.StringVar(value=hafiza.get("tablo", ""))
        gelen = tk.StringVar(value=hafiza.get("gelen", ""))
        odeme_t = tk.StringVar(value=dt.date.today().strftime("%d.%m.%Y"))
        kuyruk: queue.Queue = queue.Queue()

        ust = ttk.Frame(f)
        ust.pack(fill="x")
        ttk.Button(ust, text="← Geri", command=acilis).pack(side="left")
        ttk.Label(ust, text=AKIS[madde][0], font=("Segoe UI", 15, "bold")).pack(side="left", padx=12)

        def sec(deg, klasor, baslik):
            y = filedialog.askdirectory(title=baslik) if klasor else \
                filedialog.askopenfilename(title=baslik, filetypes=[("Excel", "*.xlsx")])
            if y:
                deg.set(y)
                if deg is hat and not tablo.get():
                    xs = sorted(Path(y).glob("*.xlsx"))
                    if xs:
                        tablo.set(str(xs[0]))

        alanlar = [("Hat klasörü", hat, True), ("Kamulaştırma tablosu", tablo, False),
                   ("Gelen evrak klasörü (isteğe bağlı)", gelen, True)]
        for etiket, deg, klasor in alanlar:
            r = ttk.Frame(f)
            r.pack(fill="x", pady=3)
            ttk.Label(r, text=etiket, width=30).pack(side="left")
            ttk.Entry(r, textvariable=deg).pack(side="left", fill="x", expand=True, padx=4)
            ttk.Button(r, text="Seç…", command=lambda d=deg, k=klasor, e=etiket: sec(d, k, e)).pack(side="left")
        if madde == "md10":
            r = ttk.Frame(f)
            r.pack(fill="x", pady=3)
            ttk.Label(r, text="Ödeme tarihi (faiz hesabı)", width=30).pack(side="left")
            ttk.Entry(r, textvariable=odeme_t, width=12).pack(side="left", padx=4)

        log = tk.Text(f, height=18, wrap="word")
        log.pack(fill="both", expand=True, pady=8)

        def bildir(m):
            kuyruk.put(m)

        def kaydet_hafiza():
            h = _hafiza_oku()
            h[madde] = {"hat": hat.get(), "tablo": tablo.get(), "gelen": gelen.get()}
            HAFIZA.parent.mkdir(parents=True, exist_ok=True)
            HAFIZA.write_text(json.dumps(h, ensure_ascii=False), encoding="utf-8")

        def hazir() -> bool:
            if not hat.get() or not tablo.get():
                messagebox.showwarning("Eksik", "Hat klasörünü ve tabloyu seçin.")
                return False
            kaydet_hafiza()
            return True

        def kilitle(k: bool):
            for b in butonlar:
                b.state(["disabled"] if k else ["!disabled"])

        def arka(is_):
            kilitle(True)

            def calis():
                ac = None
                try:
                    ac = is_()
                except Exception as e:
                    bildir(f"HATA: {e}")
                kuyruk.put(("bitti", ac))
            threading.Thread(target=calis, daemon=True).start()

        def dongu():
            if not log.winfo_exists():
                return
            while not kuyruk.empty():
                m = kuyruk.get()
                if isinstance(m, tuple) and m[0] == "plan":
                    plan_onayla(m[1])
                elif isinstance(m, tuple):
                    kilitle(False)
                    _ac(m[1])
                else:
                    log.insert("end", str(m) + "\n")
                    log.see("end")
            kok.after(150, dongu)

        def dagit():
            if not hazir():
                return
            if not gelen.get():
                messagebox.showwarning("Eksik", "Gelen evrak klasörünü seçin.")
                return
            kilitle(True)

            def calis():
                try:
                    tb = tablo_oku(Path(tablo.get()), ayar)
                    plan = plan_olustur(Path(gelen.get()), Path(hat.get()), tb, ayar, bildir,
                                        calisma_klasoru(Path(hat.get()), ayar) / "Okuma_Kayitlari", madde)
                    kuyruk.put(("plan", plan))
                except Exception as e:
                    bildir(f"HATA: {e}")
                    kuyruk.put(("bitti", None))
            threading.Thread(target=calis, daemon=True).start()

        def plan_onayla(plan):
            ck = calisma_klasoru(Path(hat.get()), ayar)
            damga = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            n = {d: sum(1 for p in plan if p.durum == d) for d in ("Taşınacak", "Mükerrer", "Eşleşmedi", "Okunamadı", "Diğer madde")}
            if not plan:
                bildir("Gelen klasöründe belge yok.")
            elif messagebox.askyesno("Dağıtım planı",
                                     f"Taşınacak: {n['Taşınacak']}\nMükerrer: {n['Mükerrer']}\n"
                                     f"Eşleşmeyen: {n['Eşleşmedi'] + n['Okunamadı']}\n"
                                     f"Diğer maddeye ait (yerinde bırakılacak): {n['Diğer madde']}\n\n"
                                     "Dosyalar klasörlerine taşınsın mı?"):
                plan_uygula(plan, Path(gelen.get()), bildir)
                y = plan_yaz(plan, ck / "Dagitim" / f"Dagitim_Kaydi_{damga}.xlsx", True)
                bildir(f"Dağıtım kaydı: {y}")
                _ac(y)
            else:
                y = plan_yaz(plan, ck / "Dagitim" / f"Dagitim_Plani_{damga}.xlsx")
                bildir(f"Hiçbir dosya taşınmadı. Plan: {y}")
            kilitle(False)

        def kontrol():
            if not hazir():
                return
            try:
                ot = dt.datetime.strptime(odeme_t.get().strip(), "%d.%m.%Y").date()
            except ValueError:
                messagebox.showwarning("Tarih", "Ödeme tarihini gg.aa.yyyy biçiminde yazın.")
                return

            def is_():
                y = kontrol_calistir(Path(hat.get()), Path(tablo.get()), ayar, bildir, False, madde, ot)
                bildir("Kontrol raporunu inceleyin, 'Onay' sütunlarını düzenleyip kaydedin, sonra 3. adıma geçin.")
                return y
            arka(is_)

        def isle():
            if not hazir():
                return
            try:
                rapor = son_kontrol_raporu(Path(hat.get()), ayar, madde)
            except FileNotFoundError as e:
                messagebox.showwarning("Eksik", str(e))
                return
            if messagebox.askyesno("Onay", f"{rapor.name} içindeki 'E' ile onaylı satırlar tabloya yazılacak ve ödeme "
                                           "emri hazırlanacak. Tablonun yedeği alınır.\n\n(Tablo Excel'de açıksa önce kapatın.)"):
                arka(lambda: isle_calistir(Path(hat.get()), Path(tablo.get()), rapor, ayar, bildir, madde))

        alt = ttk.Frame(f)
        alt.pack(fill="x")
        butonlar = [ttk.Button(alt, text="1. Gelen Evrakı Dağıt", command=dagit),
                    ttk.Button(alt, text="2. Kontrol Et", command=kontrol),
                    ttk.Button(alt, text="3. Onaylananları İşle + Ödeme Emri", command=isle)]
        for b in butonlar:
            b.pack(side="left", padx=4)
        ttk.Button(alt, text="Kayıt Klasörünü Aç",
                   command=lambda: _ac(calisma_klasoru(Path(hat.get()), ayar)) if hat.get() else None).pack(side="right")
        dongu()

    acilis()
    kok.mainloop()
