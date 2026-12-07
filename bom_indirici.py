#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Odoo BOM & Teknik Dosya İndirici — basit masaüstü arayüzü

Çift tıklayıp çalıştırılır (veya build_exe.bat ile .exe yapılır).
Çekirdek iş odoo_bom_export.py içindedir; bu dosya sadece arayüzdür.
"""

import json
import os
import queue
import socket
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import odoo_bom_export as core

APP_NAME = f"Odoo BOM & Teknik Dosya İndirici  v{core.__version__}"
KEYRING_SERVICE = "OdooBomIndirici"
socket.setdefaulttimeout(60)

try:                       # API anahtarı için Windows Kimlik Bilgisi Yöneticisi (varsa)
    import keyring
except Exception:          # noqa
    keyring = None


# --------------------------------------------------------------------------- #
#  Ayarlar dosyası
# --------------------------------------------------------------------------- #
def config_path():
    base = os.getenv("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, "OdooBomIndirici")
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "ayarlar.json")


def default_export_dir():
    dl = os.path.join(os.path.expanduser("~"), "Downloads")
    return os.path.join(dl if os.path.isdir(dl) else os.path.expanduser("~"), "Odoo_BOM")


DEFAULTS = {
    "url": "", "db": "", "user": "", "key": "", "extra_field": "",
    "export_dir": default_export_dir(),
    "want_pdf": True, "want_dxf": True, "want_igs": True, "want_bom": True,
    "dxf_qty": True,
}


def load_config():
    cfg = dict(DEFAULTS)
    try:
        with open(config_path(), encoding="utf-8") as fh:
            cfg.update(json.load(fh))
    except (OSError, ValueError):
        pass
    if keyring and cfg.get("user"):
        try:
            cfg["key"] = keyring.get_password(KEYRING_SERVICE, cfg["user"]) or cfg.get("key", "")
        except Exception:  # noqa
            pass
    return cfg


def save_config(cfg):
    data = dict(cfg)
    if keyring and data.get("user") and data.get("key"):
        try:
            keyring.set_password(KEYRING_SERVICE, data["user"], data["key"])
            data["key"] = ""          # anahtar dosyaya yazılmaz
        except Exception:  # noqa
            pass
    with open(config_path(), "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)


def open_folder(path):
    if not path or not os.path.isdir(path):
        return
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def connect(cfg):
    if not cfg.get("url") or not cfg.get("user") or not cfg.get("key"):
        raise core.ExportError("Bağlantı bilgileri eksik. ⚙ Ayarlar'dan Odoo adresi, kullanıcı ve "
                               "API anahtarını gir.")
    return core.Odoo(cfg["url"], cfg.get("db"), cfg["user"], cfg["key"], "tr_TR")


# --------------------------------------------------------------------------- #
#  Ayarlar penceresi
# --------------------------------------------------------------------------- #
class SettingsDialog(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app.root)
        self.app = app
        self.title("Ayarlar")
        self.resizable(False, False)
        self.transient(app.root)
        self.grab_set()
        cfg = app.cfg

        f = ttk.Frame(self, padding=14)
        f.pack(fill="both", expand=True)
        self.vars = {}

        def row(r, label, key, hint="", show=None):
            ttk.Label(f, text=label).grid(row=r, column=0, sticky="w", pady=3, padx=(0, 10))
            v = tk.StringVar(value=cfg.get(key, ""))
            e = ttk.Entry(f, textvariable=v, width=44, show=show)
            e.grid(row=r, column=1, sticky="we", pady=3)
            if hint:
                ttk.Label(f, text=hint, foreground="#777").grid(row=r + 1, column=1, sticky="w")
            self.vars[key] = v
            return e

        row(0, "Odoo adresi:", "url", "ör. odoo.firma.com")
        row(2, "Veritabanı:", "db", "Boş bırakılırsa otomatik bulunur")
        row(4, "Kullanıcı (e-posta):", "user")
        self.key_entry = row(6, "API anahtarı:", "key", show="•")
        self.show_key = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Göster", variable=self.show_key,
                        command=lambda: self.key_entry.config(show="" if self.show_key.get() else "•")
                        ).grid(row=7, column=1, sticky="w")
        ttk.Label(f, text="Odoo'da: sağ üst profil › Tercihlerim › Hesap Güvenliği › Yeni API Anahtarı",
                  foreground="#777", wraplength=330).grid(row=8, column=1, sticky="w")

        ttk.Separator(f).grid(row=9, column=0, columnspan=2, sticky="we", pady=10)
        row(10, "Ek alan (gelişmiş):", "extra_field",
            "Sadece dosyalar özel bir alandaysa. ör. product.template.x_worksheet_ids")

        if not keyring:
            ttk.Label(f, text="Not: API anahtarı bu bilgisayarda ayar dosyasında saklanır.",
                      foreground="#a60").grid(row=12, column=0, columnspan=2, sticky="w", pady=(8, 0))

        b = ttk.Frame(f)
        b.grid(row=13, column=0, columnspan=2, sticky="e", pady=(14, 0))
        self.test_btn = ttk.Button(b, text="Bağlantıyı Test Et", command=self.test)
        self.test_btn.pack(side="left", padx=4)
        ttk.Button(b, text="Kaydet", command=self.save).pack(side="left", padx=4)
        ttk.Button(b, text="Vazgeç", command=self.destroy).pack(side="left", padx=4)
        f.columnconfigure(1, weight=1)

    def values(self):
        return {k: v.get().strip() for k, v in self.vars.items()}

    def test(self):
        cfg = dict(self.app.cfg, **self.values())
        self.test_btn.config(state="disabled", text="Deneniyor...")

        def work():
            try:
                o = connect(cfg)
                msg = (True, f"Bağlantı başarılı.\nVeritabanı: {o.db}")
            except core.ExportError as e:
                msg = (False, str(e))
            except Exception as e:  # noqa
                msg = (False, f"Beklenmeyen hata: {e}")
            self.after(0, lambda: self._test_done(*msg))
        threading.Thread(target=work, daemon=True).start()

    def _test_done(self, ok, msg):
        if not self.winfo_exists():
            return
        self.test_btn.config(state="normal", text="Bağlantıyı Test Et")
        (messagebox.showinfo if ok else messagebox.showerror)("Bağlantı testi", msg, parent=self)

    def save(self):
        self.app.cfg.update(self.values())
        save_config(self.app.cfg)
        self.app.log("Ayarlar kaydedildi.")
        self.destroy()


# --------------------------------------------------------------------------- #
#  Ana pencere
# --------------------------------------------------------------------------- #
class App:
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        self.q = queue.Queue()
        self.worker = None
        self.stop_flag = threading.Event()
        self.last_outdir = None

        root.title(APP_NAME)
        root.minsize(620, 560)
        main = ttk.Frame(root, padding=14)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)

        # --- Ürün
        top = ttk.LabelFrame(main, text=" Ürün ", padding=10)
        top.grid(row=0, column=0, sticky="we")
        top.columnconfigure(0, weight=1)
        ttk.Label(top, text="Montaj / ürün kodu veya Odoo ürün sayfasının linki:").grid(
            row=0, column=0, columnspan=3, sticky="w")
        self.input_var = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.input_var, font=("Segoe UI", 11))
        ent.grid(row=1, column=0, sticky="we", pady=(4, 0), ipady=3)
        ent.bind("<Return>", lambda e: self.start())
        ent.focus_set()
        ttk.Button(top, text="Yapıştır", command=self.paste).grid(row=1, column=1, padx=(6, 0), pady=(4, 0))
        qf = ttk.Frame(top)
        qf.grid(row=2, column=0, sticky="w", pady=(8, 0))
        ttk.Label(qf, text="Proje adedi:").pack(side="left")
        self.qty_var = tk.StringVar(value="1")
        ttk.Spinbox(qf, from_=1, to=10000, textvariable=self.qty_var, width=7).pack(side="left", padx=6)
        ttk.Label(qf, text="(toplam parça adetleri bununla çarpılır)", foreground="#777").pack(side="left")

        # --- Seçimler
        sel = ttk.LabelFrame(main, text=" İndirilecekler ", padding=10)
        sel.grid(row=1, column=0, sticky="we", pady=(10, 0))
        self.want = {}
        for i, (key, text) in enumerate([("want_bom", "BOM listesi (Excel)"), ("want_pdf", "PDF"),
                                         ("want_dxf", "DXF"), ("want_igs", "IGS")]):
            v = tk.BooleanVar(value=self.cfg.get(key, True))
            ttk.Checkbutton(sel, text=text, variable=v).grid(row=0, column=i, sticky="w", padx=(0, 18))
            self.want[key] = v
        self.dxf_qty = tk.BooleanVar(value=self.cfg.get("dxf_qty", True))
        ttk.Checkbutton(sel, text="DXF adındaki adedi montajdaki adetle değiştir",
                        variable=self.dxf_qty).grid(row=1, column=0, columnspan=4, sticky="w", pady=(8, 0))

        # --- Kayıt yeri
        out = ttk.LabelFrame(main, text=" Kayıt yeri ", padding=10)
        out.grid(row=2, column=0, sticky="we", pady=(10, 0))
        out.columnconfigure(0, weight=1)
        self.dir_var = tk.StringVar(value=self.cfg.get("export_dir") or default_export_dir())
        ttk.Entry(out, textvariable=self.dir_var).grid(row=0, column=0, sticky="we")
        ttk.Button(out, text="Değiştir...", command=self.choose_dir).grid(row=0, column=1, padx=(6, 0))
        ttk.Label(out, text="Dosyalar şuraya iner:  <kayıt yeri>\\<montaj kodu>\\PDF, DXF, IGS",
                  foreground="#777").grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # --- Butonlar
        btns = ttk.Frame(main)
        btns.grid(row=3, column=0, sticky="we", pady=(12, 0))
        self.go_btn = ttk.Button(btns, text="⬇  İndir", command=self.start, width=14)
        self.go_btn.pack(side="left")
        self.stop_btn = ttk.Button(btns, text="İptal", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=6)
        self.open_btn = ttk.Button(btns, text="📂 Klasörü Aç", state="disabled",
                                   command=lambda: open_folder(self.last_outdir))
        self.open_btn.pack(side="left")
        ttk.Button(btns, text="⚙ Ayarlar", command=lambda: SettingsDialog(self)).pack(side="right")

        # --- İlerleme + günlük
        self.pbar = ttk.Progressbar(main, mode="determinate")
        self.pbar.grid(row=4, column=0, sticky="we", pady=(12, 2))
        self.status = tk.StringVar(value="Hazır.")
        ttk.Label(main, textvariable=self.status).grid(row=5, column=0, sticky="w")
        self.logbox = ScrolledText(main, height=12, state="disabled", font=("Consolas", 9), wrap="none")
        self.logbox.grid(row=6, column=0, sticky="nsew", pady=(6, 0))
        main.rowconfigure(6, weight=1)

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(100, self.poll)
        if not (self.cfg.get("url") and self.cfg.get("user") and self.cfg.get("key")):
            self.log("İlk kullanım: önce ⚙ Ayarlar'dan Odoo bağlantı bilgilerini gir.")
            root.after(300, lambda: SettingsDialog(self))

    # ---- küçük yardımcılar
    def log(self, msg):
        self.logbox.config(state="normal")
        self.logbox.insert("end", msg + "\n")
        self.logbox.see("end")
        self.logbox.config(state="disabled")

    def paste(self):
        try:
            self.input_var.set(self.root.clipboard_get().strip())
        except tk.TclError:
            pass

    def choose_dir(self):
        d = filedialog.askdirectory(initialdir=self.dir_var.get() or os.path.expanduser("~"),
                                    title="Kayıt klasörünü seç")
        if d:
            self.dir_var.set(os.path.normpath(d))

    def remember_choices(self):
        for k, v in self.want.items():
            self.cfg[k] = v.get()
        self.cfg.update(dxf_qty=self.dxf_qty.get(), export_dir=self.dir_var.get().strip())
        try:
            save_config(self.cfg)
        except OSError:
            pass

    def set_running(self, running):
        self.go_btn.config(state="disabled" if running else "normal")
        self.stop_btn.config(state="normal" if running else "disabled")

    # ---- iş akışı
    def start(self):
        if self.worker and self.worker.is_alive():
            return
        text = self.input_var.get().strip()
        if not text:
            messagebox.showwarning(APP_NAME, "Ürün kodunu veya linkini yaz.")
            return
        want = {name for key, name in [("want_pdf", "PDF"), ("want_dxf", "DXF"),
                                       ("want_igs", "IGS"), ("want_bom", "BOM")]
                if self.want[key].get()}
        if not want:
            messagebox.showwarning(APP_NAME, "En az bir şey seç (BOM, PDF, DXF veya IGS).")
            return
        try:
            qty = float(self.qty_var.get().replace(",", "."))
            assert qty > 0
        except (ValueError, AssertionError):
            messagebox.showwarning(APP_NAME, "Proje adedi pozitif bir sayı olmalı.")
            return
        base = self.dir_var.get().strip()
        if not base:
            messagebox.showwarning(APP_NAME, "Kayıt yeri boş.")
            return
        self.remember_choices()

        opts = dict(text=text, want=want, qty=qty, base=base, dxf_qty=self.dxf_qty.get(),
                    extra=self.cfg.get("extra_field", "").strip())
        self.stop_flag.clear()
        self.pbar.config(value=0, maximum=1)
        self.logbox.config(state="normal")
        self.logbox.delete("1.0", "end")
        self.logbox.config(state="disabled")
        self.set_running(True)
        self.status.set("Bağlanılıyor...")
        self.worker = threading.Thread(target=self.run, args=(dict(self.cfg), opts), daemon=True)
        self.worker.start()

    def stop(self):
        self.stop_flag.set()
        self.status.set("İptal ediliyor...")

    def ask_main(self, title, question):
        """Arka plan iş parçacığından ana pencereye evet/hayır sorusu."""
        ev, box = threading.Event(), {}
        self.q.put(("ask", (title, question, ev, box)))
        ev.wait()
        return box.get("answer")

    def run(self, cfg, o):
        put = self.q.put
        try:
            odoo = connect(cfg)
            put(("log", f"Bağlandı: {odoo.url}  (veritabanı: {odoo.db})"))
            pid, label, bom, warn = core.resolve_input(odoo, o["text"])
            if warn:
                put(("log", "UYARI: " + warn))
            outdir = os.path.join(o["base"], label)
            put(("log", f"Ürün: {label}   →   {outdir}"))

            clean = False
            old = [f for f in core.FOLDERS if f in o["want"] and os.path.isdir(os.path.join(outdir, f))
                   and os.listdir(os.path.join(outdir, f))]
            if old:
                ans = self.ask_main("Klasör zaten var",
                                    f"'{label}' klasöründe önceki indirme var ({', '.join(old)}).\n\n"
                                    "Evet: eski dosyalar silinip yeniden indirilsin\n"
                                    "Hayır: işlemi durdur")
                if not ans:
                    raise core.ExportError("Kullanıcı durdurdu, hiçbir şey değiştirilmedi.")
                clean = True

            put(("status", "İndiriliyor..."))
            res = core.run_export(
                odoo, pid, label, outdir, o["want"], o["qty"],
                dxf_qty=o["dxf_qty"], extra_fields=[o["extra"]] if o["extra"] else [],
                clean=clean, forced_bom=bom,
                log=lambda m: put(("log", m)),
                progress=lambda n, t: put(("progress", (n, t))),
                should_stop=self.stop_flag.is_set)
            put(("done", res))
        except core.ExportError as e:
            put(("error", str(e)))
        except Exception as e:  # noqa
            put(("error", f"Beklenmeyen hata: {type(e).__name__}: {e}"))

    def poll(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                if kind == "log":
                    self.log(data)
                elif kind == "status":
                    self.status.set(data)
                elif kind == "progress":
                    n, t = data
                    self.pbar.config(maximum=max(t, 1), value=n)
                    self.status.set(f"Dosya indiriliyor: {n} / {t}")
                elif kind == "ask":
                    title, question, ev, box = data
                    box["answer"] = messagebox.askyesno(title, question, icon="warning")
                    ev.set()
                elif kind == "done":
                    self.finish(data)
                elif kind == "error":
                    self.set_running(False)
                    self.status.set("Hata.")
                    self.log("HATA: " + data)
                    messagebox.showerror(APP_NAME, data)
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    def finish(self, res):
        self.set_running(False)
        self.last_outdir = res["outdir"]
        self.open_btn.config(state="normal")
        self.pbar.config(value=self.pbar.cget("maximum"))
        st = res["stats"]
        parts = [f"{st['parts_unique']} çeşit parça ({core.fmt_qty(st['parts_qty'])} adet)"]
        parts += [f"{n} {f}" for f, n in res["counts"].items()]
        summary = ", ".join(parts)
        self.status.set(f"Bitti: {summary}")
        self.log(f"\nBİTTİ → {res['outdir']}")
        msg = f"İndirme tamamlandı.\n\n{summary}\n\n{res['outdir']}"
        if res["warnings"]:
            msg += "\n\nUyarılar:\n• " + "\n• ".join(res["warnings"])
        if messagebox.askyesno(APP_NAME, msg + "\n\nKlasör açılsın mı?"):
            open_folder(res["outdir"])

    def on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(APP_NAME, "İndirme sürüyor. Yine de kapatılsın mı?"):
                return
        self.remember_choices()
        self.root.destroy()


def main():
    if sys.platform.startswith("win"):
        try:                                   # yüksek DPI ekranlarda net yazı
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:  # noqa
            pass
    root = tk.Tk()
    try:
        ttk.Style().theme_use("vista" if sys.platform.startswith("win") else "clam")
    except tk.TclError:
        pass
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
