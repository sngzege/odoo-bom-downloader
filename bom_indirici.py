#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Masaüstü arayüzü: indirme listesi, önizleme, toplu indirme."""

import base64
import json
import os
import queue
import re
import socket
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from collections import OrderedDict
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter import font as tkfont
from tkinter.scrolledtext import ScrolledText

import io

import gorsel
import guncelleme
import odoo_bom_export as core
import siniflandirma

try:
    from PIL import ImageTk
except ImportError:
    ImageTk = None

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
def app_dir():
    base = os.getenv("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    d = os.path.join(base, "OdooBomIndirici")
    os.makedirs(d, exist_ok=True)
    return d


def config_path():
    return os.path.join(app_dir(), "ayarlar.json")


def rules_path():
    return os.path.join(app_dir(), "kurallar.json")


def image_cache_dir():
    return os.path.join(app_dir(), "gorsel_onbellek")


def load_classifier():
    return siniflandirma.Classifier(siniflandirma.load_rules(rules_path()))


def open_path(path):
    if not path or not os.path.exists(path):
        return
    if sys.platform.startswith("win"):
        os.startfile(path)  # noqa
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def default_export_dir():
    dl = os.path.join(os.path.expanduser("~"), "Downloads")
    return dl if os.path.isdir(dl) else os.path.expanduser("~")


DEFAULTS = {
    "url": "", "db": "", "user": "", "key": "", "extra_field": "",
    "export_dir": default_export_dir(),
    "want_pdf": True, "want_dxf": True, "want_igs": True, "want_bom": True,
    "dxf_qty": True, "images": False, "combined": True, "thumb_size": 32, "dxf_by_plate": True,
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
    if path and os.path.isdir(path):
        open_path(path)


def connect(cfg):
    if not cfg.get("url") or not cfg.get("user") or not cfg.get("key"):
        raise core.ExportError("Bağlantı ayarları eksik (Ayarlar: Odoo adresi, kullanıcı, şifre / API anahtarı).")
    return core.Odoo(cfg["url"], cfg.get("db"), cfg["user"], cfg["key"], "tr_TR")


# --------------------------------------------------------------------------- #
#  Sınıf kuralları penceresi
# --------------------------------------------------------------------------- #
class RulesDialog(tk.Toplevel):
    FIELDS = [("odoo_kategori", "Odoo kategori adında geçen ifadeler (kesin, kontrol notu yok)"),
              ("tam_kelime", "Tam kelime"),
              ("kelime_baslangici", "Kelime başlangıcı"),
              ("regex", "Desen (regex)")]

    def __init__(self, parent):
        super().__init__(parent)
        self.title("Sınıf Kuralları")
        self.geometry("900x640")
        self.minsize(760, 560)
        self.transient(parent)
        self.grab_set()
        self.cur = None
        self._load(siniflandirma.load_rules(rules_path()))

        main = ttk.Frame(self, padding=12)
        main.pack(fill="both", expand=True)
        main.columnconfigure(1, weight=1)
        main.rowconfigure(0, weight=1)

        left = ttk.LabelFrame(main, text=" Sınıflar (öncelik sırası) ", padding=8)
        left.grid(row=0, column=0, sticky="ns", padx=(0, 10))
        self.lb = tk.Listbox(left, exportselection=False, width=24, height=14)
        self.lb.pack(fill="y", expand=True)
        self.lb.bind("<<ListboxSelect>>", lambda e: self.select())
        lbb = ttk.Frame(left)
        lbb.pack(fill="x", pady=(6, 0))
        for text, cmd in [("Ekle", self.add), ("Sil", self.delete), ("▲", lambda: self.move(-1)),
                          ("▼", lambda: self.move(1))]:
            ttk.Button(lbb, text=text, width=5, command=cmd).pack(side="left", padx=1)
        ttk.Label(left, text="Sac ve Boru/Profil dosyaya göre\natanır, bu listeden önce gelir.",
                  foreground="#777").pack(anchor="w", pady=(8, 0))

        right = ttk.LabelFrame(main, text=" Seçili sınıf ", padding=8)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(1, weight=1)
        ttk.Label(right, text="Sınıf adı:").grid(row=0, column=0, sticky="w")
        self.name_var = tk.StringVar()
        ttk.Entry(right, textvariable=self.name_var).grid(row=0, column=1, sticky="we", pady=(0, 6))
        self.texts = {}
        for i, (key, label) in enumerate(self.FIELDS):
            ttk.Label(right, text=label + ":").grid(row=1 + 2 * i, column=0, columnspan=2, sticky="w")
            t = tk.Text(right, height=4, wrap="word", font=("Consolas", 10), undo=True)
            t.grid(row=2 + 2 * i, column=0, columnspan=2, sticky="nsew", pady=(0, 6))
            t.bind("<KeyRelease>", lambda e: self.run_test())
            right.rowconfigure(2 + 2 * i, weight=1)
            self.texts[key] = t
        ttk.Label(right, text="Her satıra bir ifade. Harf ve Türkçe karakter farkı gözetilmez.",
                  foreground="#777").grid(
            row=10, column=0, columnspan=2, sticky="w")

        gen = ttk.LabelFrame(main, text=" Genel ", padding=8)
        gen.grid(row=1, column=0, columnspan=2, sticky="we", pady=(10, 0))
        gen.columnconfigure(1, weight=1)
        gen.columnconfigure(3, weight=1)
        ttk.Label(gen, text="Profil DXF önekleri:").grid(row=0, column=0, sticky="w")
        self.prefix_var = tk.StringVar(value=", ".join(self.data.get("profil_dxf_on_ekleri", ["FE-"])))
        ttk.Entry(gen, textvariable=self.prefix_var).grid(row=0, column=1, sticky="we", padx=(4, 12))
        ttk.Label(gen, text="Eşleşme yoksa sınıf:").grid(row=0, column=2, sticky="w")
        self.default_var = tk.StringVar(value=self.data.get("varsayilan_kategori", "Freze / Tornalık"))
        ttk.Entry(gen, textvariable=self.default_var).grid(row=0, column=3, sticky="we", padx=4)

        test = ttk.LabelFrame(main, text=" Deneme ", padding=8)
        test.grid(row=2, column=0, columnspan=2, sticky="we", pady=(10, 0))
        test.columnconfigure(1, weight=1)
        test.columnconfigure(3, weight=1)
        self.t_name, self.t_categ = tk.StringVar(value="Somun M8"), tk.StringVar(value="All / Genel")
        ttk.Label(test, text="Ürün adı:").grid(row=0, column=0, sticky="w")
        ttk.Entry(test, textvariable=self.t_name).grid(row=0, column=1, sticky="we", padx=(4, 12))
        ttk.Label(test, text="Odoo kategorisi:").grid(row=0, column=2, sticky="w")
        ttk.Entry(test, textvariable=self.t_categ).grid(row=0, column=3, sticky="we", padx=4)
        self.t_result = tk.StringVar()
        ttk.Label(test, textvariable=self.t_result, font=("Segoe UI", 10, "bold")).grid(
            row=1, column=0, columnspan=4, sticky="w", pady=(6, 0))
        for v in (self.t_name, self.t_categ, self.prefix_var, self.default_var, self.name_var):
            v.trace_add("write", lambda *a: self.run_test())

        b = ttk.Frame(main)
        b.grid(row=3, column=0, columnspan=2, sticky="we", pady=(12, 0))
        ttk.Button(b, text="Varsayılanlara Dön", command=self.reset).pack(side="left")
        ttk.Button(b, text="Vazgeç", command=self.destroy).pack(side="right")
        ttk.Button(b, text="Kaydet", command=self.save).pack(side="right", padx=6)

        self.refresh_list(0)

    # ---- veri
    def _load(self, rules):
        self.data = json.loads(json.dumps(rules))
        self.cats = [[name, dict(r)] for name, r in self.data.get("kategoriler", {}).items()]

    @staticmethod
    def _split(text):
        out = []
        for line in text.replace(",", "\n").splitlines():
            w = line.strip()
            if w and w not in out:
                out.append(w)
        return out

    def store(self):
        if self.cur is None or self.cur >= len(self.cats):
            return
        name = self.name_var.get().strip() or self.cats[self.cur][0]
        rule = self.cats[self.cur][1]
        for key, _ in self.FIELDS:
            raw = self.texts[key].get("1.0", "end")
            # desenler virgül içerebilir: yalnızca satır bazında ayrılır
            rule[key] = ([x.strip() for x in raw.splitlines() if x.strip()] if key == "regex"
                         else self._split(raw))
        self.cats[self.cur][0] = name

    def rules(self):
        self.store()
        out = dict(self.data)
        out["kategoriler"] = OrderedDict((n, r) for n, r in self.cats)
        out["profil_dxf_on_ekleri"] = self._split(self.prefix_var.get()) or ["FE-"]
        out["varsayilan_kategori"] = self.default_var.get().strip() or "Freze / Tornalık"
        return out

    # ---- liste
    def refresh_list(self, select=None):
        self.lb.delete(0, "end")
        for name, _ in self.cats:
            self.lb.insert("end", name)
        if self.cats:
            i = min(select if select is not None else 0, len(self.cats) - 1)
            self.lb.selection_set(i)
            self.cur = None
            self.select()
        self.run_test()

    def select(self):
        sel = self.lb.curselection()
        if not sel:
            return
        self.store()
        if self.cur is not None and self.cur < len(self.cats):
            self.lb.delete(self.cur)
            self.lb.insert(self.cur, self.cats[self.cur][0])
            self.lb.selection_set(sel[0])
        self.cur = sel[0]
        name, rule = self.cats[self.cur]
        self.name_var.set(name)
        for key, _ in self.FIELDS:
            t = self.texts[key]
            t.delete("1.0", "end")
            t.insert("1.0", "\n".join(rule.get(key, [])))

    def add(self):
        self.store()
        name = simpledialog.askstring("Yeni sınıf", "Sınıf adı:", parent=self)
        if name and name.strip():
            self.cats.append([name.strip(), {k: [] for k, _ in self.FIELDS}])
            self.cur = None
            self.refresh_list(len(self.cats) - 1)

    def delete(self):
        if self.cur is None or not self.cats:
            return
        if messagebox.askyesno("Sınıf sil", f"'{self.cats[self.cur][0]}' silinsin mi?", parent=self):
            del self.cats[self.cur]
            i, self.cur = self.cur, None
            self.refresh_list(max(i - 1, 0))

    def move(self, step):
        if self.cur is None:
            return
        self.store()
        i, j = self.cur, self.cur + step
        if 0 <= j < len(self.cats):
            self.cats[i], self.cats[j] = self.cats[j], self.cats[i]
            self.cur = None
            self.refresh_list(j)

    # ---- deneme / kaydet
    def run_test(self):
        try:
            c = siniflandirma.Classifier(self.rules())
            r = c.classify(self.t_name.get(), self.t_categ.get())
            mark = "  ⚠ kontrol" if r["kontrol"] else ""
            self.t_result.set(f"Sonuç: {r['kategori']}   ({r['kaynak']}: {r['neden']}){mark}")
        except re.error as e:
            self.t_result.set(f"Desen hatası: {e}")

    def save(self):
        rules = self.rules()
        names = [n for n, _ in self.cats]
        if len(set(names)) != len(names):
            messagebox.showerror("Sınıf Kuralları", "Aynı adda iki sınıf var.", parent=self)
            return
        try:
            siniflandirma.Classifier(rules)
        except re.error as e:
            messagebox.showerror("Sınıf Kuralları", f"Desen hatası: {e}", parent=self)
            return
        with open(rules_path(), "w", encoding="utf-8") as fh:
            json.dump(rules, fh, ensure_ascii=False, indent=2)
        self.destroy()

    def reset(self):
        if messagebox.askyesno("Sınıf Kuralları", "Kurallar varsayılana dönsün mü? (Kaydet ile uygulanır)",
                               parent=self):
            self._load(siniflandirma.load_rules(None))
            self.prefix_var.set(", ".join(self.data.get("profil_dxf_on_ekleri", ["FE-"])))
            self.default_var.set(self.data.get("varsayilan_kategori", "Freze / Tornalık"))
            self.cur = None
            self.refresh_list(0)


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

        row(0, "Odoo adresi:", "url", "Örnek: odoo.firma.com")
        row(2, "Veritabanı:", "db", "Boş: otomatik")
        row(4, "Kullanıcı (e-posta):", "user")
        self.key_entry = row(6, "Şifre / API anahtarı:", "key", show="•")
        self.show_key = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Göster", variable=self.show_key,
                        command=lambda: self.key_entry.config(show="" if self.show_key.get() else "•")
                        ).grid(row=7, column=1, sticky="w")
        ttk.Label(f, text="Odoo giriş şifresi veya API anahtarı (iki adımlı doğrulama açıksa API anahtarı)",
                  foreground="#777", wraplength=330).grid(row=8, column=1, sticky="w")

        ttk.Separator(f).grid(row=9, column=0, columnspan=2, sticky="we", pady=10)
        row(10, "Ek alan (gelişmiş):", "extra_field",
            "Örnek: product.template.x_worksheet_ids")

        ttk.Label(f, text="Sınıflandırma kuralları:").grid(row=12, column=0, sticky="w", pady=(8, 0))
        ttk.Button(f, text="Sınıfları Düzenle", command=lambda: RulesDialog(self)).grid(
            row=12, column=1, sticky="w", pady=(8, 0))
        ttk.Label(f, text="Değişiklikler sonraki işlemde uygulanır.", foreground="#777"
                  ).grid(row=13, column=1, sticky="w")
        if not keyring:
            ttk.Label(f, text="Şifre / API anahtarı yerel ayar dosyasında saklanır.",
                      foreground="#a60").grid(row=14, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Separator(f).grid(row=16, column=0, columnspan=2, sticky="we", pady=(12, 8))
        ttk.Label(f, text=f"Sürüm: {core.__version__}").grid(row=17, column=0, sticky="w")
        ttk.Button(f, text="Güncelle", command=lambda: app.check_update(self)).grid(row=17, column=1, sticky="w")

        b = ttk.Frame(f)
        b.grid(row=18, column=0, columnspan=2, sticky="e", pady=(14, 0))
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
#  Küçük resim (ana iş parçacığı)
# --------------------------------------------------------------------------- #
class Thumbs:
    def __init__(self, size=32):
        self.size = size
        self._cache = {}

    def get(self, pid, raw):
        if ImageTk is None or not raw:
            return None
        if pid not in self._cache:
            png = gorsel.thumbnail_png(raw, self.size)
            photo = None
            if png:
                try:
                    photo = tk.PhotoImage(data=png)
                except tk.TclError:
                    photo = None
            self._cache[pid] = photo
        return self._cache[pid]


THUMB_SIZES = [32, 48, 64, 96, 128]


def row_height(size=32):
    try:
        text_h = tkfont.nametofont("TkDefaultFont").metrics("linespace") + 10
    except Exception:  # noqa
        text_h = 26
    return max(size + 6, text_h)


def on_image(tv, event):
    """Tıklanan nokta satırdaki görselin üstünde mi."""
    try:
        return "image" in tv.identify_element(event.x, event.y)
    except tk.TclError:
        return False


def bind_zoom(widget, app):
    widget.bind("<Control-MouseWheel>", lambda e: app.zoom(1 if e.delta > 0 else -1))
    widget.bind("<Control-Button-4>", lambda e: app.zoom(1))
    widget.bind("<Control-Button-5>", lambda e: app.zoom(-1))


class ImageViewer(tk.Toplevel):
    """Ürün görselini büyük gösterir; image_1024 arka planda yüklenir."""

    def __init__(self, app, pid, title, raw_small):
        super().__init__(app.root)
        self.title(title)
        self.geometry("640x680")
        self.minsize(240, 260)
        self.raw = app.large_images.get(pid) or raw_small
        self.photo, self._job = None, None
        self.label = tk.Label(self, background="white")
        self.label.pack(fill="both", expand=True)
        self.info = ttk.Label(self, padding=6)
        self.info.pack(fill="x")
        self.bind("<Configure>", self._schedule)
        self.bind("<Escape>", lambda e: self.destroy())
        if pid in app.large_images:
            self.info.config(text="Yüksek çözünürlük")
        else:
            self.info.config(text="Yüksek çözünürlüklü görsel yükleniyor...")
            app.fetch_large(pid, self.set_raw)
        self.after(50, self.render)

    def set_raw(self, raw):
        if not self.winfo_exists():
            return
        if raw:
            self.raw = raw
            self.info.config(text="Yüksek çözünürlük")
        else:
            self.info.config(text="Yüksek çözünürlüklü görsel yok (128 px gösteriliyor)")
        self.render()

    def _schedule(self, _e=None):
        if self._job:
            self.after_cancel(self._job)
        self._job = self.after(120, self.render)

    def render(self):
        self._job = None
        if not self.raw or ImageTk is None:
            self.label.config(image="", text="Görsel yok")
            return
        try:
            from PIL import Image
            im = Image.open(io.BytesIO(self.raw)).convert("RGBA")
        except Exception:  # noqa
            self.label.config(image="", text="Görsel açılamadı")
            return
        w = max(self.label.winfo_width() - 16, 50)
        h = max(self.label.winfo_height() - 16, 50)
        scale = min(w / im.width, h / im.height)
        im = im.resize((max(int(im.width * scale), 1), max(int(im.height * scale), 1)), Image.LANCZOS)
        self.photo = ImageTk.PhotoImage(im)
        self.label.config(image=self.photo, text="")


# --------------------------------------------------------------------------- #
#  Önizleme penceresi
# --------------------------------------------------------------------------- #
class PreviewWindow(tk.Toplevel):
    def __init__(self, app, an):
        super().__init__(app.root)
        self.app, self.an = app, an
        self.thumbs = Thumbs(app.thumb_size)
        app.previews.append(self)
        self.title(f"Önizleme — {an.label}  ×{core.fmt_qty(an.qty)}")
        self.geometry("1100x650")
        self.minsize(800, 450)

        top = ttk.Frame(self, padding=(10, 8))
        top.pack(fill="x")
        root_name = an.agg[an.pid]["r"]["name"]
        ttk.Label(top, text=f"{an.label}  {root_name}   Miktar: {core.fmt_qty(an.qty)}",
                  font=("Segoe UI", 11, "bold")).pack(anchor="w")
        stats = an.category_stats()
        parts = [f"{c}: {v['cesit']}" + (f" (⚠{v['kontrol']})" if v["kontrol"] else "")
                 for c, v in stats.items()]
        n_check = sum(v["kontrol"] for v in stats.values())
        ttk.Label(top, text="   ·   ".join(parts), foreground="#444").pack(anchor="w", pady=(2, 0))
        if n_check:
            ttk.Label(top, text=f"⚠ Kontrol gereken: {n_check}", foreground="#b45309").pack(anchor="w")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=(4, 0))
        self.tree = self._make_tree(nb, show_tree=True)
        nb.add(self.tree.master, text="  Ürün Ağacı  ")
        flat_frame = ttk.Frame(nb)
        bar = ttk.Frame(flat_frame, padding=(0, 6))
        bar.pack(fill="x")
        ttk.Label(bar, text="Sınıf:").pack(side="left")
        self.filter_var = tk.StringVar(value="Tümü")
        choices = ["Tümü", "⚠ Kontrol gereken"] + list(stats)
        cb = ttk.Combobox(bar, textvariable=self.filter_var, values=choices, state="readonly", width=22)
        cb.pack(side="left", padx=(4, 12))
        cb.bind("<<ComboboxSelected>>", lambda e: self.fill_flat())
        plates = sorted({p[2] for p in (an.plate(x) for x in an.leaf_pids()) if p})
        ttk.Label(bar, text="Plaka:").pack(side="left")
        self.plate_var = tk.StringVar(value="Tümü")
        pc = ttk.Combobox(bar, textvariable=self.plate_var, values=["Tümü"] + plates, state="readonly", width=18)
        pc.pack(side="left", padx=(4, 12))
        pc.bind("<<ComboboxSelected>>", lambda e: self.fill_flat())
        ttk.Label(bar, text="Ara:").pack(side="left")
        self.search_var = tk.StringVar()
        se = ttk.Entry(bar, textvariable=self.search_var, width=24)
        se.pack(side="left", padx=4)
        self.search_var.trace_add("write", lambda *a: self.fill_flat())
        self.count_var = tk.StringVar()
        ttk.Label(bar, textvariable=self.count_var, foreground="#555").pack(side="right")
        self.flat = self._make_tree(flat_frame, show_tree=False, parents_col=True)
        self.flat.master.pack(fill="both", expand=True)
        nb.add(flat_frame, text="  Parça Listesi  ")

        btns = ttk.Frame(self, padding=10)
        btns.pack(fill="x")
        ttk.Label(btns, text="Çift tık: Odoo'da aç", foreground="#777").pack(side="left")
        ttk.Button(btns, text="Kapat", command=self.destroy).pack(side="right")
        ttk.Button(btns, text="Odoo'da Aç", command=self.open_selected).pack(side="right", padx=6)

        self.fill_tree()
        self.fill_flat()

    # ---- tablo
    def _make_tree(self, parent, show_tree, parents_col=False):
        frame = ttk.Frame(parent)
        cols = ["ad", "miktar", "toplam", "birim", "kategori", "plaka", "dosyalar", "kontrol"]
        if parents_col:
            cols.insert(6, "montajlar")
        tv = ttk.Treeview(frame, columns=cols, style="Thumb.Treeview",
                          show=("tree", "headings"), selectmode="browse")
        heads = {"ad": ("Ürün Adı", 230), "miktar": ("Miktar", 60), "toplam": ("Toplam Miktar", 105),
                 "birim": ("Birim", 55), "kategori": ("Sınıf", 120), "plaka": ("Plaka", 115),
                 "dosyalar": ("Dosyalar", 90),
                 "montajlar": ("Üst Montaj", 130), "kontrol": ("Kontrol Notu", 260)}
        tv.heading("#0", text="İç Referans")
        tv.column("#0", width=200 if show_tree else 150, stretch=False)
        for c in cols:
            tv.heading(c, text=heads[c][0], command=lambda c=c, t=tv: self.sort(t, c))
            tv.column(c, width=heads[c][1], stretch=c in ("ad", "kontrol"),
                      anchor="center" if c in ("miktar", "toplam", "birim") else "w")
        if parents_col:
            tv["displaycolumns"] = [c for c in cols if c != "miktar"]
        bold = tkfont.nametofont("TkDefaultFont").copy()
        bold.configure(weight="bold")
        self._bold = bold
        tv.tag_configure("asm", background="#DDEBF7", font=bold)
        tv.tag_configure("check", background="#FFE699")
        tv.tag_configure("warn", background="#FCE4D6")
        ys = ttk.Scrollbar(frame, orient="vertical", command=tv.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tv.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tv.bind("<Double-1>", lambda e, t=tv: self.open_item(t, t.identify_row(e.y)))
        tv.bind("<Button-1>", lambda e, t=tv: self.click(t, e), add="+")
        tv.bind("<Button-3>", lambda e, t=tv: self.menu(t, e))
        bind_zoom(tv, self.app)
        tv.pid_of = {}
        return tv

    def _files_text(self, pid):
        fn = self.an.file_names(pid)
        return " ".join(f"{f}✓" for f in core.FOLDERS if fn.get(f))

    def _values(self, pid, qty, total, parents=None):
        a = self.an.agg[pid]
        r, c = a["r"], self.an.cls[pid]
        plate = self.an.plate(pid)
        vals = [r["name"], core.fmt_qty(qty), core.fmt_qty(total), r["uom"], c["kategori"],
                plate[2] if plate else ("Belirsiz" if c["kategori"] == "Sac" else ""),
                self._files_text(pid)]
        if parents is not None:
            vals.append(", ".join(parents))
        vals.append(f"⚠ {c['neden']}" if c["kontrol"] else "")
        return vals

    def _tags(self, pid, is_leaf):
        c = self.an.cls[pid]
        return ("asm",) if not is_leaf else (("check",) if c["kontrol"] else ())

    def _image(self, pid):
        return self.thumbs.get(pid, self.an.images.get(pid)) or ""

    def fill_tree(self):
        tv = self.tree
        stack = {}
        for i, row in enumerate(self.an.rows):
            parent = stack.get(row["level"] - 1, "")
            iid = f"r{i}"
            kw = {"image": self._image(row["pid"])} if self._image(row["pid"]) else {}
            tv.insert(parent, "end", iid=iid, text=" " + (row["code"] or row["name"]),
                      values=self._values(row["pid"], row["qty"], row["total"]),
                      tags=self._tags(row["pid"], row["is_leaf"]), open=row["level"] < 2, **kw)
            tv.pid_of[iid] = row["pid"]
            stack[row["level"]] = iid

    def fill_flat(self):
        tv = self.flat
        tv.delete(*tv.get_children())
        tv.pid_of.clear()
        flt = self.filter_var.get()
        pflt = self.plate_var.get()
        q = siniflandirma.norm(self.search_var.get().strip())
        n, total = 0, 0.0
        for pid in self.an.leaf_pids():
            c = self.an.cls[pid]
            if flt == "⚠ Kontrol gereken" and not c["kontrol"]:
                continue
            if flt not in ("Tümü", "⚠ Kontrol gereken") and c["kategori"] != flt:
                continue
            plate = self.an.plate(pid)
            if pflt != "Tümü" and (not plate or plate[2] != pflt):
                continue
            a = self.an.agg[pid]
            if q and q not in siniflandirma.norm(" ".join([a["r"]["code"], a["r"]["name"],
                                                            plate[2] if plate else "", c["neden"]])):
                continue
            n += 1
            total += a["total"]
            iid = f"p{pid}"
            kw = {"image": self._image(pid)} if self._image(pid) else {}
            tv.insert("", "end", iid=iid, text=" " + (a["r"]["code"] or a["r"]["name"]),
                      values=self._values(pid, a["total"], a["total"], a["parents"]),
                      tags=self._tags(pid, True), **kw)
            tv.pid_of[iid] = pid
        self.count_var.set(f"{n} kalem, toplam {core.fmt_qty(total)}")

    def sort(self, tv, col):
        rev = getattr(tv, "_sort", None) == (col, False)
        tv._sort = (col, rev)

        def key(iid):
            v = tv.set(iid, col)
            try:
                return (0, float(v.replace(",", ".")))
            except ValueError:
                return (1, v.lower())
        for parent in {tv.parent(i) for i in tv.pid_of}:
            kids = sorted(tv.get_children(parent), key=key, reverse=rev)
            for idx, iid in enumerate(kids):
                tv.move(iid, parent, idx)

    def set_thumb_size(self, size):
        self.thumbs = Thumbs(size)
        for tv in (self.tree, self.flat):
            for iid, pid in tv.pid_of.items():
                tv.item(iid, image=self._image(pid))

    # ---- eylemler
    def click(self, tv, event):
        if on_image(tv, event):
            iid = tv.identify_row(event.y)
            if iid in tv.pid_of:
                self.show_image(tv.pid_of[iid])

    def show_image(self, pid):
        r = self.an.agg[pid]["r"]
        ImageViewer(self.app, pid, f"{r['code']}  {r['name']}", self.an.images.get(pid))

    def open_item(self, tv, iid):
        pid = tv.pid_of.get(iid)
        if pid:
            webbrowser.open(self.an.link(pid))

    def open_selected(self):
        for tv in (self.tree, self.flat):
            sel = tv.selection()
            if sel and tv.winfo_ismapped():
                return self.open_item(tv, sel[0])

    def menu(self, tv, event):
        iid = tv.identify_row(event.y)
        if not iid:
            return
        tv.selection_set(iid)
        pid = tv.pid_of.get(iid)
        r = self.an.agg[pid]["r"]
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Odoo'da Aç", command=lambda: self.open_item(tv, iid))
        if self.an.images.get(pid):
            m.add_command(label="Görseli Büyüt", command=lambda: self.show_image(pid))
        m.add_command(label="İç Referansı Kopyala", command=lambda: self.copy(r["code"]))
        m.add_command(label="Ürün Adını Kopyala", command=lambda: self.copy(r["name"]))
        m.tk_popup(event.x_root, event.y_root)

    def copy(self, text):
        self.clipboard_clear()
        self.clipboard_append(text or "")


# --------------------------------------------------------------------------- #
#  Ana pencere
# --------------------------------------------------------------------------- #
class App:
    STATUS_READY, STATUS_PREVIEWED = "Hazır", "Önizlendi"

    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        self.q = queue.Queue()
        self.worker = None
        self.stop_flag = threading.Event()
        self.last_outdir = None
        self.odoo = None
        self.items = {}                       # iid -> liste kaydı
        self.thumb_size = int(self.cfg.get("thumb_size") or 32)
        self.thumbs = Thumbs(self.thumb_size)
        self.large_images = {}                # pid -> image_1024 baytları
        self.previews = []

        root.title(APP_NAME)
        root.geometry("980x760")
        root.minsize(820, 640)
        ttk.Style().configure("Thumb.Treeview", rowheight=row_height(self.thumb_size))
        main = ttk.Frame(root, padding=12)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)

        # --- Ekle
        top = ttk.LabelFrame(main, text=" Ürün Ağacı Ekle ", padding=10)
        top.grid(row=0, column=0, sticky="we")
        top.columnconfigure(0, weight=1)
        ttk.Label(top, text="İç referans veya Odoo ürün / ürün ağacı bağlantısı:").grid(
            row=0, column=0, columnspan=5, sticky="w")
        self.input_var = tk.StringVar()
        ent = ttk.Entry(top, textvariable=self.input_var, font=("Segoe UI", 11))
        ent.grid(row=1, column=0, sticky="we", pady=(4, 0), ipady=3)
        ent.bind("<Return>", lambda e: self.add_item())
        ent.focus_set()
        ttk.Label(top, text="Miktar:").grid(row=1, column=1, padx=(10, 4), pady=(4, 0))
        self.qty_var = tk.StringVar(value="1")
        ttk.Spinbox(top, from_=1, to=10000, textvariable=self.qty_var, width=6).grid(
            row=1, column=2, pady=(4, 0))
        ttk.Button(top, text="Yapıştır", command=self.paste).grid(row=1, column=3, padx=(8, 0), pady=(4, 0))
        self.add_btn = ttk.Button(top, text="Listeye Ekle", command=self.add_item)
        self.add_btn.grid(row=1, column=4, padx=(6, 0), pady=(4, 0))

        # --- Liste
        lst = ttk.LabelFrame(main, text=" İndirme Listesi ", padding=10)
        lst.grid(row=1, column=0, sticky="nsew", pady=(10, 0))
        lst.columnconfigure(0, weight=1)
        lst.rowconfigure(0, weight=1)
        self.list = ttk.Treeview(lst, columns=("ad", "adet", "durum"), style="Thumb.Treeview",
                                 show=("tree", "headings"), selectmode="extended", height=6)
        self.list.heading("#0", text="İç Referans")
        self.list.column("#0", width=200, stretch=False)
        for c, t, w, st in [("ad", "Ürün Adı", 360, True), ("adet", "Miktar", 60, False),
                            ("durum", "Durum", 240, False)]:
            self.list.heading(c, text=t)
            self.list.column(c, width=w, stretch=st, anchor="center" if c == "adet" else "w")
        self.list.tag_configure("err", foreground="#b91c1c")
        self.list.tag_configure("ok", foreground="#15803d")
        ys = ttk.Scrollbar(lst, orient="vertical", command=self.list.yview)
        self.list.configure(yscrollcommand=ys.set)
        self.list.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        self.list.bind("<Double-1>", self.on_list_double)
        self.list.bind("<Button-1>", self.on_list_click, add="+")
        self.list.bind("<Button-3>", self.list_menu)
        self.list.bind("<Delete>", lambda e: self.remove_items())
        bind_zoom(self.list, self)
        lb = ttk.Frame(lst)
        lb.grid(row=1, column=0, columnspan=2, sticky="we", pady=(8, 0))
        self.preview_btn = ttk.Button(lb, text="Önizle", command=self.preview)
        self.preview_btn.pack(side="left")
        ttk.Button(lb, text="Odoo'da Aç", command=self.open_in_odoo).pack(side="left", padx=6)
        ttk.Button(lb, text="Miktar...", command=self.edit_qty).pack(side="left")
        ttk.Button(lb, text="Kaldır", command=self.remove_items).pack(side="left", padx=6)
        ttk.Button(lb, text="Temizle", command=self.clear_items).pack(side="left")
        self.size_var = tk.StringVar(value=str(self.thumb_size))
        size_cb = ttk.Combobox(lb, textvariable=self.size_var, values=[str(x) for x in THUMB_SIZES],
                               state="readonly", width=4)
        size_cb.pack(side="right")
        size_cb.bind("<<ComboboxSelected>>", lambda e: self.set_thumb_size(int(self.size_var.get())))
        ttk.Label(lb, text="Görsel boyutu (px):").pack(side="right", padx=(0, 4))

        # --- Seçimler
        sel = ttk.LabelFrame(main, text=" Çıktılar ve Seçenekler ", padding=10)
        sel.grid(row=2, column=0, sticky="we", pady=(10, 0))
        self.want = {}
        for i, (key, text) in enumerate([("want_bom", "BOM Listesi (Excel)"), ("want_pdf", "PDF"),
                                         ("want_dxf", "DXF"), ("want_igs", "IGS")]):
            v = tk.BooleanVar(value=self.cfg.get(key, True))
            ttk.Checkbutton(sel, text=text, variable=v).grid(row=0, column=i, sticky="w", padx=(0, 18))
            self.want[key] = v
        self.dxf_qty = tk.BooleanVar(value=self.cfg.get("dxf_qty", True))
        self.images = tk.BooleanVar(value=self.cfg.get("images", False) and gorsel.available())
        self.combined = tk.BooleanVar(value=self.cfg.get("combined", True))
        self.dxf_by_plate = tk.BooleanVar(value=self.cfg.get("dxf_by_plate", True))
        ttk.Checkbutton(sel, text="DXF dosya adındaki adedi güncelle",
                        variable=self.dxf_qty).grid(row=1, column=0, columnspan=4, sticky="w", pady=(8, 0))
        ttk.Checkbutton(sel, text="DXF dosyalarını plaka klasörlerine ayır (malzeme-kalınlık)",
                        variable=self.dxf_by_plate).grid(row=2, column=0, columnspan=4, sticky="w")
        img_cb = ttk.Checkbutton(sel, text="Ürün görselleri (liste, önizleme, Excel) — işlem süresini uzatır",
                                 variable=self.images)
        img_cb.grid(row=3, column=0, columnspan=4, sticky="w")
        if not gorsel.available():
            img_cb.config(state="disabled", text=img_cb.cget("text") + "  [Pillow yok]")
        ttk.Checkbutton(sel, text="Toplu liste (birden fazla ürün ağacı için birleşik Excel)",
                        variable=self.combined).grid(row=4, column=0, columnspan=4, sticky="w")

        # --- Kayıt yeri
        out = ttk.LabelFrame(main, text=" Kayıt Konumu ", padding=10)
        out.grid(row=3, column=0, sticky="we", pady=(10, 0))
        out.columnconfigure(0, weight=1)
        self.dir_var = tk.StringVar(value=self.cfg.get("export_dir") or default_export_dir())
        ttk.Entry(out, textvariable=self.dir_var).grid(row=0, column=0, sticky="we")
        ttk.Button(out, text="Değiştir...", command=self.choose_dir).grid(row=0, column=1, padx=(6, 0))
        ttk.Label(out, text="<kayıt konumu>\\<iç referans>\\PDF | DXF\\<malzeme-kalınlık> | IGS",
                  foreground="#777").grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

        # --- Butonlar
        btns = ttk.Frame(main)
        btns.grid(row=4, column=0, sticky="we", pady=(12, 0))
        self.go_btn = ttk.Button(btns, text="Tümünü İndir", command=self.download_all, width=16)
        self.go_btn.pack(side="left")
        self.stop_btn = ttk.Button(btns, text="İptal", command=self.stop, state="disabled")
        self.stop_btn.pack(side="left", padx=6)
        self.open_btn = ttk.Button(btns, text="Klasörü Aç", state="disabled",
                                   command=lambda: open_folder(self.last_outdir))
        self.open_btn.pack(side="left")
        ttk.Button(btns, text="Ayarlar", command=lambda: SettingsDialog(self)).pack(side="right")

        # --- İlerleme + günlük
        self.pbar = ttk.Progressbar(main, mode="determinate")
        self.pbar.grid(row=5, column=0, sticky="we", pady=(12, 2))
        self.status = tk.StringVar(value="Hazır.")
        ttk.Label(main, textvariable=self.status).grid(row=6, column=0, sticky="w")
        self.logbox = ScrolledText(main, height=8, state="disabled", font=("Consolas", 9), wrap="none")
        self.logbox.grid(row=7, column=0, sticky="nsew", pady=(6, 0))
        main.rowconfigure(1, weight=2)
        main.rowconfigure(7, weight=1)

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(100, self.poll)
        if not (self.cfg.get("url") and self.cfg.get("user") and self.cfg.get("key")):
            self.log("Bağlantı ayarları eksik: Ayarlar.")
            root.after(300, lambda: SettingsDialog(self))

    # ------------------------------------------------------------------ yardımcılar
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
        self.cfg.update(dxf_qty=self.dxf_qty.get(), dxf_by_plate=self.dxf_by_plate.get(),
                        images=self.images.get(), thumb_size=self.thumb_size,
                        combined=self.combined.get(), export_dir=self.dir_var.get().strip())
        try:
            save_config(self.cfg)
        except OSError:
            pass

    def busy(self):
        return bool(self.worker and self.worker.is_alive())

    def set_running(self, running):
        state = "disabled" if running else "normal"
        for b in (self.go_btn, self.add_btn, self.preview_btn):
            b.config(state=state)
        self.stop_btn.config(state="normal" if running else "disabled")

    def run_bg(self, fn, status):
        """fn(put) arka planda; put((tür, veri)) ana pencereye iletir."""
        if self.busy():
            messagebox.showinfo(APP_NAME, "Devam eden işlem var.")
            return False
        self.stop_flag.clear()
        self.set_running(True)
        self.status.set(status)
        cfg = dict(self.cfg)

        def wrapper():
            put = self.q.put
            try:
                if self.odoo is None or self.odoo_cfg != (cfg.get("url"), cfg.get("db"), cfg.get("user")):
                    self.odoo = connect(cfg)
                    self.odoo_cfg = (cfg.get("url"), cfg.get("db"), cfg.get("user"))
                    put(("log", f"Bağlandı: {self.odoo.url}  (veritabanı: {self.odoo.db})"))
                fn(put)
            except core.ExportError as e:
                put(("error", str(e)))
            except Exception as e:  # noqa
                self.odoo = None
                put(("error", f"Beklenmeyen hata: {type(e).__name__}: {e}"))
            finally:
                put(("idle", None))
        self.odoo_cfg = getattr(self, "odoo_cfg", None)
        self.worker = threading.Thread(target=wrapper, daemon=True)
        self.worker.start()
        return True

    def ask_main(self, title, question):
        ev, box = threading.Event(), {}
        self.q.put(("ask", (title, question, ev, box)))
        ev.wait()
        return box.get("answer")

    def selected(self, single=False):
        sel = [i for i in self.list.selection() if i in self.items]
        if not sel and len(self.items) == 1:
            sel = list(self.items)
        if single:
            return sel[0] if sel else None
        return sel

    def set_status(self, iid, text, tag=None):
        if iid in self.items and self.list.exists(iid):
            self.items[iid]["status"] = text
            self.list.set(iid, "durum", text)
            self.list.item(iid, tags=(tag,) if tag else ())

    # ------------------------------------------------------------------ liste
    def parse_qty(self, text):
        try:
            q = float(str(text).replace(",", "."))
            if q <= 0:
                raise ValueError
            return q
        except ValueError:
            messagebox.showwarning(APP_NAME, "Miktar pozitif bir sayı olmalı.")
            return None

    def add_item(self):
        text = self.input_var.get().strip()
        if not text:
            messagebox.showwarning(APP_NAME, "İç referans veya bağlantı girilmedi.")
            return
        qty = self.parse_qty(self.qty_var.get())
        if qty is None:
            return
        want_img = self.images.get()

        def work(put):
            pid, label, bom, warn = core.resolve_input(self.odoo, text)
            p = self.odoo.read("product.product", [pid], ["name", "product_tmpl_id"])[0]
            raw = None
            if want_img:
                raw = gorsel.fetch_images(self.odoo, [pid], image_cache_dir(), log=lambda m: None).get(pid)
            put(("added", dict(pid=pid, label=label, bom=bom, warn=warn, name=p["name"],
                               tmpl_id=core.m2o_id(p["product_tmpl_id"]), qty=qty, raw=raw)))
        self.run_bg(work, f"'{text}' aranıyor...")

    def on_added(self, d):
        for iid, it in self.items.items():
            if it["pid"] == d["pid"] and it["bom"] == d["bom"]:
                self.list.selection_set(iid)
                self.list.see(iid)
                self.status.set(f"{d['label']} listede mevcut.")
                return
        iid = f"i{d['pid']}_{len(self.items)}"
        d.update(status=self.STATUS_READY, analysis=None,
                 url=gorsel.odoo_product_url(self.odoo.url, d["tmpl_id"]))
        self.items[iid] = d
        img = self.thumbs.get(d["pid"], d.get("raw"))
        self.list.insert("", "end", iid=iid, text=" " + d["label"],
                         values=(d["name"], core.fmt_qty(d["qty"]), d["status"]),
                         **({"image": img} if img else {}))
        self.list.selection_set(iid)
        self.list.see(iid)
        self.input_var.set("")
        msg = f"Eklendi: {d['label']}  {d['name']}  x{core.fmt_qty(d['qty'])}"
        self.log(msg + (f"   UYARI: {d['warn']}" if d["warn"] else ""))
        self.status.set(msg)

    def on_list_double(self, event):
        iid = self.list.identify_row(event.y)
        if not iid:
            return
        self.list.selection_set(iid)
        if self.list.identify_column(event.x) == "#2":      # Adet sütunu
            self.edit_qty()
        else:
            self.preview()

    def on_list_click(self, event):
        if on_image(self.list, event):
            iid = self.list.identify_row(event.y)
            if iid in self.items:
                self.show_image(iid)

    def show_image(self, iid):
        it = self.items[iid]
        ImageViewer(self, it["pid"], f"{it['label']}  {it['name']}", it.get("raw"))

    def list_menu(self, event):
        iid = self.list.identify_row(event.y)
        if not iid:
            return
        self.list.selection_set(iid)
        m = tk.Menu(self.root, tearoff=0)
        m.add_command(label="Önizle", command=self.preview)
        if self.items[iid].get("raw"):
            m.add_command(label="Görseli Büyüt", command=lambda: self.show_image(iid))
        m.add_command(label="Odoo'da Aç", command=self.open_in_odoo)
        m.add_command(label="Miktar...", command=self.edit_qty)
        m.add_command(label="Kaldır", command=self.remove_items)
        m.tk_popup(event.x_root, event.y_root)

    # ------------------------------------------------------------------ görsel boyutu
    def set_thumb_size(self, size):
        size = min(max(int(size), THUMB_SIZES[0]), THUMB_SIZES[-1])
        self.thumb_size = self.cfg["thumb_size"] = size
        self.size_var.set(str(size))
        ttk.Style().configure("Thumb.Treeview", rowheight=row_height(size))
        self.thumbs = Thumbs(size)
        for iid, it in self.items.items():
            self.list.item(iid, image=self.thumbs.get(it["pid"], it.get("raw")) or "")
        self.previews = [w for w in self.previews if w.winfo_exists()]
        for w in self.previews:
            w.set_thumb_size(size)

    def zoom(self, step):
        sizes = THUMB_SIZES
        i = min(range(len(sizes)), key=lambda k: abs(sizes[k] - self.thumb_size))
        self.set_thumb_size(sizes[min(max(i + step, 0), len(sizes) - 1)])
        return "break"

    def fetch_large(self, pid, callback):
        if pid in self.large_images:
            return callback(self.large_images[pid])
        if self.busy() or self.odoo is None:
            return callback(None)

        def work(put):
            r = self.odoo.read("product.product", [pid], ["image_1024"])
            data = r[0].get("image_1024") if r else None
            put(("large", (pid, base64.b64decode(data) if data else None, callback)))
        self.run_bg(work, "Görsel yükleniyor...")

    # ------------------------------------------------------------------ güncelleme
    def check_update(self, parent=None):
        parent = parent or self.root
        repo = self.cfg.get("update_repo") or guncelleme.REPO

        def work():
            try:
                self.q.put(("update_info", (guncelleme.latest_release(repo), None, parent)))
            except guncelleme.UpdateError as e:
                self.q.put(("update_info", (None, str(e), parent)))
        threading.Thread(target=work, daemon=True).start()
        self.status.set("Güncelleme kontrol ediliyor...")

    def on_update_info(self, info, err, parent):
        self.status.set("Hazır.")
        if err:
            messagebox.showerror("Güncelleme", err, parent=parent)
            return
        if not guncelleme.is_newer(info["version"], core.__version__):
            messagebox.showinfo("Güncelleme", f"Güncel sürüm kullanılıyor ({core.__version__}).", parent=parent)
            return
        notes = info["notes"][:800] + ("..." if len(info["notes"]) > 800 else "")
        if not messagebox.askyesno("Güncelleme",
                                   f"Yeni sürüm: {info['version']}  (kurulu: {core.__version__})\n\n"
                                   f"{notes}\n\nİndirilip kurulsun mu? Program kapanıp yeniden açılır.",
                                   parent=parent):
            return
        if not guncelleme.is_installed():
            messagebox.showinfo("Güncelleme", "Program kaynak koddan çalışıyor; güncelleme: git pull.",
                                parent=parent)
            return
        if self.busy():
            messagebox.showinfo("Güncelleme", "Devam eden işlem bitince tekrar deneyin.", parent=parent)
            return
        self.start_update_download(info, parent)

    def start_update_download(self, info, parent):
        win = tk.Toplevel(parent)
        win.title("Güncelleme")
        win.resizable(False, False)
        win.transient(parent)
        win.grab_set()
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=f"{info['asset_name']} indiriliyor...").pack(anchor="w")
        bar = ttk.Progressbar(frm, mode="determinate", length=360, maximum=max(info["size"], 1))
        bar.pack(fill="x", pady=8)
        stop = threading.Event()
        ttk.Button(frm, text="İptal", command=stop.set).pack(anchor="e")
        self._update_ui = (win, bar)

        def work():
            try:
                path = guncelleme.download(info["asset_url"], info["asset_name"],
                                           progress=lambda d, t: self.q.put(("update_progress", (d, t))),
                                           should_stop=stop.is_set)
                self.q.put(("update_ready", (path, None)))
            except guncelleme.UpdateError as e:
                self.q.put(("update_ready", (None, str(e))))
        threading.Thread(target=work, daemon=True).start()

    def on_update_ready(self, path, err):
        win, _ = getattr(self, "_update_ui", (None, None))
        if win is not None and win.winfo_exists():
            win.destroy()
        if err:
            messagebox.showerror("Güncelleme", err)
            return
        try:
            guncelleme.run_installer(path)
        except OSError as e:
            messagebox.showerror("Güncelleme", f"Kurulum başlatılamadı: {e}")
            return
        self.remember_choices()
        self.root.destroy()

    def edit_qty(self):
        iid = self.selected(single=True)
        if not iid:
            return
        it = self.items[iid]
        q = simpledialog.askfloat(APP_NAME, f"{it['label']} miktar:", initialvalue=it["qty"],
                                  minvalue=0.0001, parent=self.root)
        if q:
            it["qty"] = q
            it["analysis"] = None
            self.list.set(iid, "adet", core.fmt_qty(q))
            self.set_status(iid, self.STATUS_READY)

    def remove_items(self):
        if self.busy():
            return
        for iid in self.selected():
            self.items.pop(iid, None)
            self.list.delete(iid)

    def clear_items(self):
        if self.busy() or not self.items:
            return
        if messagebox.askyesno(APP_NAME, "Liste temizlensin mi?"):
            self.items.clear()
            self.list.delete(*self.list.get_children())

    def open_in_odoo(self):
        for iid in self.selected()[:5]:
            webbrowser.open(self.items[iid]["url"])

    # ------------------------------------------------------------------ önizleme
    def preview(self):
        iid = self.selected(single=True)
        if not iid:
            messagebox.showinfo(APP_NAME, "Listeden bir ürün ağacı seçin.")
            return
        it = self.items[iid]
        an = it.get("analysis")
        if an is not None and (an.images or not self.images.get()):
            PreviewWindow(self, an)
            return
        want_img = self.images.get()
        extra = self.cfg.get("extra_field", "").strip()

        def work(put):
            a = core.analyze(self.odoo, it["pid"], it["label"], it["qty"],
                             extra_fields=[extra] if extra else [], forced_bom=it["bom"],
                             classifier=load_classifier(), images=want_img,
                             image_cache=image_cache_dir(), log=lambda m: put(("log", m)),
                             should_stop=self.stop_flag.is_set)
            put(("preview", (iid, a)))
        self.set_status(iid, "Okunuyor…")
        self.run_bg(work, f"{it['label']} okunuyor...")

    def on_preview(self, iid, an):
        if iid in self.items:
            it = self.items[iid]
            it["analysis"] = an
            if not it.get("raw") and an.images.get(it["pid"]):
                it["raw"] = an.images[it["pid"]]
                self.list.item(iid, image=self.thumbs.get(it["pid"], it["raw"]) or "")
            self.set_status(iid, self.STATUS_PREVIEWED)
        n = sum(v["kontrol"] for v in an.category_stats().values())
        self.status.set(f"{an.label}: {len(an.leaf_pids())} parça" + (f", ⚠ {n}" if n else ""))
        PreviewWindow(self, an)

    # ------------------------------------------------------------------ indirme
    def download_all(self):
        if not self.items:
            messagebox.showwarning(APP_NAME, "İndirme listesi boş.")
            return
        want = {name for key, name in [("want_pdf", "PDF"), ("want_dxf", "DXF"),
                                       ("want_igs", "IGS"), ("want_bom", "BOM")] if self.want[key].get()}
        if not want:
            messagebox.showwarning(APP_NAME, "Çıktı seçilmedi.")
            return
        base = self.dir_var.get().strip()
        if not base:
            messagebox.showwarning(APP_NAME, "Kayıt konumu boş.")
            return
        self.remember_choices()

        jobs = [(iid, dict(self.items[iid])) for iid in self.list.get_children() if iid in self.items]
        old = []
        for _, it in jobs:
            od = os.path.join(base, it["label"])
            if any(f in want and os.path.isdir(os.path.join(od, f)) and os.listdir(os.path.join(od, f))
                   for f in core.FOLDERS):
                old.append(it["label"])
        clean = False
        if old:
            if not messagebox.askyesno(
                    "Mevcut klasörler",
                    "Önceki indirme bulunan klasörler:\n  " + ", ".join(old) +
                    "\n\nEvet: PDF/DXF/IGS klasörleri silinir ve yeniden indirilir\nHayır: iptal",
                    icon="warning"):
                return
            clean = True

        opts = dict(want=want, base=base, dxf_qty=self.dxf_qty.get(), dxf_by_plate=self.dxf_by_plate.get(),
                    images=self.images.get(),
                    combined=self.combined.get() and len(jobs) > 1 and "BOM" in want,
                    extra=self.cfg.get("extra_field", "").strip(), clean=clean)
        for iid, _ in jobs:
            self.set_status(iid, "Sırada…")
        self.logbox.config(state="normal")
        self.logbox.delete("1.0", "end")
        self.logbox.config(state="disabled")

        def work(put):
            classifier = load_classifier()
            results, analyses, errors = [], [], []
            for n, (iid, it) in enumerate(jobs, 1):
                if self.stop_flag.is_set():
                    put(("item", (iid, "İptal edildi", "err")))
                    continue
                put(("item", (iid, "İndiriliyor…", None)))
                put(("status", f"[{n}/{len(jobs)}] {it['label']} indiriliyor..."))
                try:
                    res = core.run_export(
                        self.odoo, it["pid"], it["label"], os.path.join(opts["base"], it["label"]),
                        opts["want"], it["qty"], dxf_qty=opts["dxf_qty"],
                        extra_fields=[opts["extra"]] if opts["extra"] else [], clean=opts["clean"],
                        forced_bom=it["bom"], log=lambda m: put(("log", m)),
                        progress=lambda i, t, n=n: put(("progress", (n, len(jobs), i, t))),
                        should_stop=self.stop_flag.is_set, analysis=it.get("analysis"),
                        images=opts["images"], image_cache=image_cache_dir(), classifier=classifier,
                        dxf_by_plate=opts["dxf_by_plate"])
                    results.append((it["label"], res))
                    analyses.append(res["analysis"])
                    put(("analysis", (iid, res["analysis"])))
                    put(("item", (iid, "Tamamlandı: " + self._summary(res), "ok")))
                except core.ExportError as e:
                    errors.append(f"{it['label']}: {e}")
                    put(("item", (iid, f"Hata: {e}", "err")))
                    put(("log", f"HATA [{it['label']}]: {e}"))
            combined = None
            if opts["combined"] and len(analyses) > 1:
                import excel_rapor
                combined = os.path.join(opts["base"], f"Toplu_Liste_{datetime.now():%Y%m%d_%H%M}.xlsx")
                put(("log", "Toplu liste yazılıyor..."))
                excel_rapor.write_combined_excel(combined, analyses, images=opts["images"])
                put(("log", f"Toplu liste: {combined}"))
            put(("done", dict(results=results, errors=errors, combined=combined, base=opts["base"])))
        self.run_bg(work, "İndirme başlıyor...")

    @staticmethod
    def _summary(res):
        st = res["stats"]
        parts = [f"{st['parts_unique']} parça"] + [f"{n} {f}" for f, n in res["counts"].items() if n]
        n_check = sum(v["kontrol"] for v in st.get("categories", {}).values())
        if n_check:
            parts.append(f"⚠{n_check}")
        return ", ".join(parts)

    def stop(self):
        self.stop_flag.set()
        self.status.set("İptal ediliyor...")

    # ------------------------------------------------------------------ olay döngüsü
    def poll(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                if kind == "log":
                    self.log(data)
                elif kind == "status":
                    self.status.set(data)
                elif kind == "progress":
                    n, total_jobs, i, t = data
                    self.pbar.config(maximum=max(total_jobs * 100, 1),
                                     value=(n - 1) * 100 + (100 * i / max(t, 1)))
                    self.status.set(f"[{n}/{total_jobs}] dosya {i} / {t}")
                elif kind == "ask":
                    title, question, ev, box = data
                    box["answer"] = messagebox.askyesno(title, question, icon="warning")
                    ev.set()
                elif kind == "update_info":
                    self.on_update_info(*data)
                elif kind == "update_progress":
                    d, t = data
                    _, bar = getattr(self, "_update_ui", (None, None))
                    if bar is not None and bar.winfo_exists():
                        bar.config(maximum=max(t, 1), value=d)
                elif kind == "update_ready":
                    self.on_update_ready(*data)
                elif kind == "large":
                    pid, raw, cb = data
                    if raw:
                        self.large_images[pid] = raw
                    self.status.set("Hazır.")
                    cb(raw)
                elif kind == "added":
                    self.on_added(data)
                elif kind == "preview":
                    self.on_preview(*data)
                elif kind == "analysis":
                    iid, an = data
                    if iid in self.items:
                        self.items[iid]["analysis"] = an
                elif kind == "item":
                    self.set_status(*data)
                elif kind == "done":
                    self.finish(data)
                elif kind == "error":
                    self.status.set("Hata.")
                    self.log("HATA: " + data)
                    for iid, it in self.items.items():
                        if it["status"] in ("Okunuyor…", "Sırada…", "İndiriliyor…"):
                            self.set_status(iid, "Hata: " + data[:60], "err")
                    messagebox.showerror(APP_NAME, data)
                elif kind == "idle":
                    self.set_running(False)
        except queue.Empty:
            pass
        try:
            self.root.after(100, self.poll)
        except tk.TclError:      # pencere kapandı (güncelleme)
            pass

    def finish(self, d):
        self.last_outdir = d["base"] if len(d["results"]) != 1 else d["results"][0][1]["outdir"]
        self.open_btn.config(state="normal")
        self.pbar.config(value=self.pbar.cget("maximum"))
        ok = len(d["results"])
        self.status.set(f"Tamamlandı: {ok} ürün ağacı" + (f", {len(d['errors'])} hata" if d["errors"] else ""))
        lines = [f"{label}: {self._summary(res)}" for label, res in d["results"]]
        warns = sorted({w for _, res in d["results"] for w in res["warnings"]})
        msg = "İndirme tamamlandı.\n\n" + "\n".join(lines)
        if d["combined"]:
            msg += f"\n\nToplu liste: {os.path.basename(d['combined'])}"
        if d["errors"]:
            msg += "\n\nHatalar:\n• " + "\n• ".join(d["errors"])
        if warns:
            msg += "\n\nUyarılar:\n• " + "\n• ".join(warns)
        msg += f"\n\n{self.last_outdir}\n\nKlasör açılsın mı?"
        if messagebox.askyesno(APP_NAME, msg):
            open_folder(self.last_outdir)

    def on_close(self):
        if self.busy() and not messagebox.askyesno(APP_NAME, "Devam eden işlem var. Kapatılsın mı?"):
            return
        self.remember_choices()
        self.root.destroy()


def main():
    if sys.platform.startswith("win"):
        try:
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
