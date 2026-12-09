#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Masaüstü arayüzü: ürün ağacı sekmeleri, filtreler, toplu indirme."""

import base64
import io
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

try:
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


OPTIONS = [
    ("want_bom", "BOM listesi (Excel)"),
    ("want_pdf", "PDF"),
    ("want_dxf", "DXF"),
    ("want_igs", "IGS"),
    ("dxf_qty", "DXF adındaki adedi güncelle"),
    ("dxf_by_plate", "DXF dosyalarını plaka klasörlerine ayır"),
    ("images", "Ürün görselleri"),
    ("combined", "Toplu liste (birden fazla sekme)"),
]

DEFAULTS = {
    "url": "", "db": "", "user": "", "key": "", "extra_field": "",
    "export_dir": default_export_dir(), "thumb_size": 32, "tips": True, "cfg_version": 3,
    **{k: True for k, _ in OPTIONS},
}


def load_config():
    cfg = dict(DEFAULTS)
    try:
        with open(config_path(), encoding="utf-8") as fh:
            saved = json.load(fh)
    except (OSError, ValueError):
        saved = {}
    if saved.get("cfg_version", 0) < 3:      # 0.3: ek özellikler varsayılan açık
        for k, _ in OPTIONS:
            saved.pop(k, None)
        saved["cfg_version"] = 3
    cfg.update(saved)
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
#  İpuçları
# --------------------------------------------------------------------------- #
TIPS = {
    "input": "Montajın iç referansı (örnek: DR-SVA-3050) veya Odoo'daki ürün / ürün ağacı sayfasının bağlantısı.",
    "getir": "Ürün ağacını Odoo'dan okur ve sağ tarafta yeni bir sekmede açar. Kısayol: Enter.",
    "qty": "Kaç adet montaj için liste hazırlanacağı. Tüm parça miktarları ve DXF adetleri bununla çarpılır.",
    "paste": "Panodaki metni (kopyalanan kod veya bağlantı) giriş kutusuna yapıştırır.",
    "want_bom": "Hiyerarşik BOM, sınıf sayfaları, plaka / kesit özeti, kontrol listesi ve eksik PDF listesini içeren Excel.",
    "want_pdf": "Parçaların teknik resimleri. Dosya adı: iç referans.",
    "want_dxf": "Sac açılım dosyaları. Odoo'daki ad korunur.",
    "want_igs": "Boru ve profil lazer dosyaları.",
    "dxf_qty": "DXF adının sonundaki '-2adet' kısmı montajdaki toplam adetle değiştirilir. Malzeme, kalınlık ve kod değişmez. FE- ve AE- dosyalarına dokunulmaz.",
    "dxf_by_plate": "DXF dosyaları malzeme-kalınlık klasörlerine ayrılır (ör. DXF\\stnpsl304-2mm). FE- ve AE- dosyaları kendi sınıf klasörüne gider.",
    "images": "Ürün görsellerini sekmede ve Excel'de gösterir. Görsele tıklayınca büyük hali açılır. İşlem süresini uzatır.",
    "combined": "Birden fazla sekme indirildiğinde tüm parçaları tek Excel'de toplar; her parçanın hangi montajdan ne kadar geldiği yazılır.",
    "thumb": "Görsel boyutu. Ctrl + fare tekerleği ile de değiştirilebilir.",
    "export_dir": "Her montaj bu konumun altında kendi iç referans klasörüne iner.",
    "dl_tab": "Yalnızca açık olan sekmedeki montajı indirir.",
    "dl_all": "Açık olan tüm sekmelerdeki montajları sırayla indirir.",
    "stop": "Devam eden işlemi durdurur.",
    "open_dir": "Son indirmenin klasörünü açar.",
    "settings": "Odoo bağlantısı, sınıf kuralları, ipuçları ve güncelleme.",
    "notebook": "Her montaj ayrı sekmede açılır. Sekmeyi kapatmak için sekmeye sağ tıklayın veya 'Sekmeyi Kapat'.",
    "view": "Ürün Ağacı: montaj hiyerarşisi. Parça Listesi: her parça tek satır, toplam miktarlarla.",
    "tab_qty": "Bu sekmenin montaj adedi. Değiştirip 'Uygula' ile miktarları yeniden hesaplayın.",
    "f_cat": "Sınıfa göre filtre. '⚠ Kontrol gereken': sınıfı ürün adına bakılarak tahmin edilen parçalar.",
    "f_detail": "Sac parçalar için plaka (malzeme-kalınlık), boru / profil için kesit.",
    "f_text": "İç referans, ürün adı, plaka / kesit veya kontrol notunda arar.",
    "f_missing": "Yalnızca PDF'i olmayan montajları ve imal parçalarını gösterir.",
    "tree": "Mavi: montaj (alt seviyeler daha açık), sarı: parça. Çift tık: Odoo'da aç. Sağ tık: menü.",
    "odoo_tab": "Bu montajı Odoo'da açar.",
    "close_tab": "Sekmeyi kapatır.",
}


class Tooltip:
    def __init__(self, app, widget, text):
        self.app, self.widget, self.text, self.win, self.job = app, widget, text, None, None
        widget.bind("<Enter>", self._enter, add="+")
        widget.bind("<Leave>", self._leave, add="+")
        widget.bind("<ButtonPress>", self._leave, add="+")

    def _enter(self, _e):
        if self.app.cfg.get("tips", True):
            self.job = self.widget.after(450, self._show)

    def _leave(self, _e=None):
        if self.job:
            self.widget.after_cancel(self.job)
            self.job = None
        if self.win:
            self.win.destroy()
            self.win = None

    def _show(self):
        self.job = None
        if self.win or not self.widget.winfo_exists():
            return
        x = self.widget.winfo_rootx() + 12
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        self.win = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tk.Label(tw, text=self.text, justify="left", background="#FFFBE6", relief="solid", borderwidth=1,
                 wraplength=340, padx=6, pady=4).pack()


# --------------------------------------------------------------------------- #
#  Sınıf kuralları penceresi
# --------------------------------------------------------------------------- #
HOW_IT_WORKS = (
    "Bir parçanın sınıfı aşağıdaki sırayla belirlenir; ilk uyan kural kazanır:\n"
    "1. Kendi ürün ağacı varsa: Montaj\n"
    "2. İç referans veya DXF adı bir önekle başlıyorsa: önekin sınıfı (FE- Fitil Kesiti, AE- Alüminyum Profil)\n"
    "3. DXF varsa: Sac.  IGS varsa: adında 40x40x3mm L1500 → Profil, @60x4_L1500 → Boru\n"
    "4. Odoo ürün kategorisi, listedeki sınıfların 'Odoo kategorisi' ifadelerinden birini içeriyorsa: o sınıf (kesin)\n"
    "5. Ürün adında bir sınıfın kelimesi geçiyorsa: o sınıf (⚠ kontrol notu)\n"
    "6. Ürün adı bir sınıfın desenine uyuyorsa: o sınıf (⚠ kontrol notu)\n"
    "7. Hiçbiri uymazsa: varsayılan sınıf (⚠ kontrol notu)\n"
    "4-6. adımlarda sınıflar listedeki sırayla denenir."
)


class RulesDialog(tk.Toplevel):
    FIELDS = [
        ("odoo_kategori", "Odoo ürün kategorisinde geçen ifade",
         "Ürünün Odoo kategori adında bu ifade geçerse sınıf kesin atanır, kontrol notu konmaz. "
         "Örnek: 'bağlantı' → 'All / Bağlantı Elemanları' kategorisindeki tüm ürünler."),
        ("tam_kelime", "Ürün adında tek başına geçen kelime",
         "Kelime ürün adında ayrı bir kelime olarak geçerse eşleşir. "
         "Örnek: 'pul' → 'Pul M8' eşleşir, 'Pulverize Kapak' eşleşmez."),
        ("kelime_baslangici", "Ürün adında bu ifadeyle başlayan kelime",
         "Ürün adındaki bir kelime bu ifadeyle başlıyorsa eşleşir. "
         "Örnek: 'somun' → 'Somun M8', 'Somunlu Ayak' eşleşir."),
        ("regex", "Desen (regex, gelişmiş)",
         "Kelimelerle eşleşme yoksa denenir. Örnek: M6, M8x20 gibi metrik ölçüler."),
    ]

    def __init__(self, parent, app=None):
        super().__init__(parent)
        self.app = app
        self.title("Sınıf Kuralları")
        self.geometry("1000x720")
        self.minsize(860, 640)
        self.transient(parent)
        self.grab_set()
        self.cur = None
        self._loading = False
        self._load(siniflandirma.load_rules(rules_path()))

        main = ttk.Frame(self, padding=10)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.rowconfigure(0, weight=1)
        nb = ttk.Notebook(main)
        nb.grid(row=0, column=0, sticky="nsew")

        # sekme 1: sınıflar
        t1 = ttk.Frame(nb, padding=8)
        nb.add(t1, text="  Sınıf Kuralları  ")
        t1.columnconfigure(1, weight=1)
        t1.rowconfigure(0, weight=1)
        left = ttk.LabelFrame(t1, text=" Sınıflar (deneme sırası) ", padding=8)
        left.grid(row=0, column=0, sticky="ns", padx=(0, 10))
        self.lb = tk.Listbox(left, exportselection=False, width=24, height=12)
        self.lb.pack(fill="y", expand=True)
        self.lb.bind("<<ListboxSelect>>", lambda e: self.select())
        lbb = ttk.Frame(left)
        lbb.pack(fill="x", pady=(6, 0))
        for text, cmd in [("Ekle", self.add), ("Sil", self.delete), ("▲", lambda: self.move(-1)),
                          ("▼", lambda: self.move(1))]:
            ttk.Button(lbb, text=text, width=5, command=cmd).pack(side="left", padx=1)
        ttk.Label(left, text="Üstteki sınıf önce denenir.", foreground="#777").pack(anchor="w", pady=(6, 0))

        right = ttk.LabelFrame(t1, text=" Seçili sınıfın kuralları ", padding=8)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        nf = ttk.Frame(right)
        nf.grid(row=0, column=0, sticky="we", pady=(0, 4))
        nf.columnconfigure(1, weight=1)
        ttk.Label(nf, text="Sınıf adı:").grid(row=0, column=0, sticky="w")
        self.name_var = tk.StringVar()
        ttk.Entry(nf, textvariable=self.name_var).grid(row=0, column=1, sticky="we", padx=(6, 0))
        self.texts = {}
        for i, (key, title, help_text) in enumerate(self.FIELDS):
            r = 1 + 3 * i
            ttk.Label(right, text=title, font=("Segoe UI", 9, "bold")).grid(row=r, column=0, sticky="w",
                                                                             pady=(6, 0))
            ttk.Label(right, text=help_text, foreground="#666", wraplength=640, justify="left").grid(
                row=r + 1, column=0, sticky="w")
            t = tk.Text(right, height=3, wrap="word", font=("Consolas", 10), undo=True)
            t.grid(row=r + 2, column=0, sticky="nsew", pady=(2, 0))
            t.bind("<KeyRelease>", lambda e: self.run_test())
            right.rowconfigure(r + 2, weight=1, minsize=54)
            self.texts[key] = t
        ttk.Label(right, text="Her satıra bir ifade. Büyük/küçük harf ve Türkçe karakter farkı gözetilmez.",
                  foreground="#777").grid(row=13, column=0, sticky="w", pady=(4, 0))

        # sekme 2: önekler ve varsayılan
        t2 = ttk.Frame(nb, padding=12)
        nb.add(t2, text="  Önekler ve Varsayılan  ")
        t2.columnconfigure(0, weight=1)
        ttk.Label(t2, text="Önek sınıfları", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Label(t2, text="Her satıra 'ÖNEK = Sınıf'. İç referansı veya DXF adı bu önekle başlayan parçalar bu "
                           "sınıfa atanır; DXF adı ve adedi değiştirilmez, DXF kendi sınıf klasörüne iner. "
                           "Bu kural dosya ve ad kurallarından önce uygulanır.",
                  foreground="#666", wraplength=820, justify="left").grid(row=1, column=0, sticky="w")
        self.prefix_text = tk.Text(t2, height=6, font=("Consolas", 10))
        self.prefix_text.grid(row=2, column=0, sticky="we", pady=(4, 12))
        self.prefix_text.bind("<KeyRelease>", lambda e: self.run_test())
        ttk.Label(t2, text="Hiçbir kurala uymayan parça", font=("Segoe UI", 9, "bold")).grid(row=3, column=0,
                                                                                            sticky="w")
        ttk.Label(t2, text="Dosyası olmayan ve hiçbir sınıfın kuralına uymayan parçaların sınıfı. "
                           "Bu sınıftaki parçalar teknik resim (PDF) gerektiren imal parçası sayılır.",
                  foreground="#666", wraplength=820, justify="left").grid(row=4, column=0, sticky="w")
        self.default_var = tk.StringVar()
        ttk.Entry(t2, textvariable=self.default_var, width=40).grid(row=5, column=0, sticky="w", pady=(4, 0))

        # sekme 3: nasıl çalışır
        t3 = ttk.Frame(nb, padding=12)
        nb.add(t3, text="  Nasıl Çalışır  ")
        ttk.Label(t3, text=HOW_IT_WORKS, justify="left").pack(anchor="w")

        test = ttk.LabelFrame(main, text=" Deneme ", padding=8)
        test.grid(row=1, column=0, sticky="we", pady=(10, 0))
        for c in (1, 3, 5):
            test.columnconfigure(c, weight=1)
        self.t_name = tk.StringVar(value="Somun M8")
        self.t_code = tk.StringVar(value="")
        self.t_categ = tk.StringVar(value="All / Genel")
        for i, (label, var) in enumerate([("Ürün adı:", self.t_name), ("İç referans:", self.t_code),
                                          ("Odoo kategorisi:", self.t_categ)]):
            ttk.Label(test, text=label).grid(row=0, column=2 * i, sticky="w")
            ttk.Entry(test, textvariable=var).grid(row=0, column=2 * i + 1, sticky="we", padx=(4, 12))
        self.t_result = tk.StringVar()
        ttk.Label(test, textvariable=self.t_result, font=("Segoe UI", 10, "bold")).grid(
            row=1, column=0, columnspan=6, sticky="w", pady=(6, 0))
        for v in (self.t_name, self.t_code, self.t_categ, self.default_var, self.name_var):
            v.trace_add("write", lambda *a: self.run_test())

        b = ttk.Frame(main)
        b.grid(row=2, column=0, sticky="we", pady=(10, 0))
        ttk.Button(b, text="Varsayılanlara Dön", command=self.reset).pack(side="left")
        ttk.Button(b, text="Vazgeç", command=self.destroy).pack(side="right")
        ttk.Button(b, text="Kaydet", command=self.save).pack(side="right", padx=6)

        self._fill_general()
        self.refresh_list(0)

    # ---- veri
    def _load(self, rules):
        self.data = json.loads(json.dumps(rules))
        self.cats = [[name, dict(r)] for name, r in self.data.get("kategoriler", {}).items()]

    def _fill_general(self):
        self._loading = True
        prefixes = self.data.get("on_ek_siniflari", siniflandirma.DEFAULT_PREFIXES)
        self.prefix_text.delete("1.0", "end")
        self.prefix_text.insert("1.0", "\n".join(f"{p} = {c}" for p, c in prefixes.items()))
        self.default_var.set(self.data.get("varsayilan_kategori", "Freze / Tornalık"))
        self._loading = False

    @staticmethod
    def _lines(text):
        out = []
        for line in text.splitlines():
            w = line.strip()
            if w and w not in out:
                out.append(w)
        return out

    def _prefixes(self):
        out = OrderedDict()
        for line in self._lines(self.prefix_text.get("1.0", "end")):
            if "=" in line:
                p, c = line.split("=", 1)
                if p.strip() and c.strip():
                    out[p.strip()] = c.strip()
        return out

    def store(self):
        """Ekrandaki alanları seçili sınıfa yazar."""
        if self._loading or self.cur is None or self.cur >= len(self.cats):
            return
        rule = self.cats[self.cur][1]
        for key, _, _ in self.FIELDS:
            rule[key] = self._lines(self.texts[key].get("1.0", "end"))
        self.cats[self.cur][0] = self.name_var.get().strip() or self.cats[self.cur][0]

    def rules(self):
        self.store()
        out = dict(self.data)
        out["surum"] = siniflandirma.RULES_VERSION
        out["kategoriler"] = OrderedDict((n, r) for n, r in self.cats)
        out["on_ek_siniflari"] = self._prefixes()
        out.pop("profil_dxf_on_ekleri", None)
        out["varsayilan_kategori"] = self.default_var.get().strip() or "Freze / Tornalık"
        return out

    # ---- liste
    def refresh_list(self, select=None):
        self.lb.delete(0, "end")
        for name, _ in self.cats:
            self.lb.insert("end", name)
        self.cur = None
        if self.cats:
            i = min(select if select is not None else 0, len(self.cats) - 1)
            self.lb.selection_set(i)
            self.select()
        self.run_test()

    def select(self):
        sel = self.lb.curselection()
        if not sel or sel[0] == self.cur:
            return
        self.store()
        if self.cur is not None and self.cur < len(self.cats):
            self.lb.delete(self.cur)
            self.lb.insert(self.cur, self.cats[self.cur][0])
            self.lb.selection_set(sel[0])
        self.cur = sel[0]
        name, rule = self.cats[self.cur]
        self._loading = True
        try:
            self.name_var.set(name)
            for key, _, _ in self.FIELDS:
                t = self.texts[key]
                t.delete("1.0", "end")
                t.insert("1.0", "\n".join(rule.get(key, [])))
        finally:
            self._loading = False
        self.run_test()

    def add(self):
        self.store()
        name = simpledialog.askstring("Yeni sınıf", "Sınıf adı:", parent=self)
        if name and name.strip():
            self.cats.append([name.strip(), {k: [] for k, _, _ in self.FIELDS}])
            self.refresh_list(len(self.cats) - 1)

    def delete(self):
        if self.cur is None or not self.cats:
            return
        if messagebox.askyesno("Sınıf sil", f"'{self.cats[self.cur][0]}' silinsin mi?", parent=self):
            i = self.cur
            del self.cats[i]
            self.refresh_list(max(i - 1, 0))

    def move(self, step):
        if self.cur is None:
            return
        self.store()
        i, j = self.cur, self.cur + step
        if 0 <= j < len(self.cats):
            self.cats[i], self.cats[j] = self.cats[j], self.cats[i]
            self.refresh_list(j)

    # ---- deneme / kaydet
    def run_test(self):
        if self._loading:
            return
        try:
            c = siniflandirma.Classifier(self.rules())
            r = c.classify(self.t_name.get(), self.t_categ.get(), code=self.t_code.get())
            mark = "  ⚠ kontrol notu" if r["kontrol"] else ""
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
        try:
            with open(rules_path(), "w", encoding="utf-8") as fh:
                json.dump(rules, fh, ensure_ascii=False, indent=2)
        except OSError as e:
            messagebox.showerror("Sınıf Kuralları", f"Kaydedilemedi: {e}", parent=self)
            return
        if self.app:
            self.app.on_rules_saved()
        self.destroy()

    def reset(self):
        if messagebox.askyesno("Sınıf Kuralları", "Kurallar varsayılana dönsün mü? (Kaydet ile uygulanır)",
                               parent=self):
            self._load(siniflandirma.load_rules(None))
            self._fill_general()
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

        def row(r, label, key, hint="", show=None, tip=None):
            lab = ttk.Label(f, text=label)
            lab.grid(row=r, column=0, sticky="w", pady=3, padx=(0, 10))
            v = tk.StringVar(value=cfg.get(key, ""))
            e = ttk.Entry(f, textvariable=v, width=44, show=show)
            e.grid(row=r, column=1, sticky="we", pady=3)
            if hint:
                ttk.Label(f, text=hint, foreground="#777").grid(row=r + 1, column=1, sticky="w")
            if tip:
                app.tip(e, tip)
                app.tip(lab, tip)
            self.vars[key] = v
            return e

        row(0, "Odoo adresi:", "url", "Örnek: odoo.firma.com", tip="Odoo'ya tarayıcıda giriş yapılan adres.")
        row(2, "Veritabanı:", "db", "Boş: otomatik", tip="Sunucuda tek veritabanı varsa boş bırakın.")
        row(4, "Kullanıcı (e-posta):", "user", tip="Odoo giriş e-postası.")
        self.key_entry = row(6, "Şifre / API anahtarı:", "key", show="•",
                             tip="Odoo giriş şifresi. Hesapta iki adımlı doğrulama açıksa API anahtarı.")
        self.show_key = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Göster", variable=self.show_key,
                        command=lambda: self.key_entry.config(show="" if self.show_key.get() else "•")
                        ).grid(row=7, column=1, sticky="w")

        ttk.Separator(f).grid(row=9, column=0, columnspan=2, sticky="we", pady=10)
        row(10, "Ek alan (gelişmiş):", "extra_field", "Örnek: product.template.x_worksheet_ids",
            tip="Yalnızca dosyalar ürün kartı dışında özel bir many2many alanda tutuluyorsa.")

        ttk.Label(f, text="Sınıflandırma kuralları:").grid(row=12, column=0, sticky="w", pady=(8, 0))
        rb = ttk.Button(f, text="Sınıfları Düzenle", command=lambda: RulesDialog(self, app))
        rb.grid(row=12, column=1, sticky="w", pady=(8, 0))
        app.tip(rb, "Parçaların hangi sınıfa (Bağlantı Elemanı, Sarf Malzeme...) atanacağını belirleyen "
                    "kelime listeleri ve Odoo kategori ifadeleri.")

        self.tips_var = tk.BooleanVar(value=cfg.get("tips", True))
        tc = ttk.Checkbutton(f, text="İpuçlarını göster", variable=self.tips_var)
        tc.grid(row=14, column=1, sticky="w", pady=(8, 0))
        app.tip(tc, "Açıkken butonların ve alanların üzerine gelince açıklama balonu ve bölüm açıklamaları görünür.")
        if not keyring:
            ttk.Label(f, text="Şifre / API anahtarı yerel ayar dosyasında saklanır.",
                      foreground="#a60").grid(row=15, column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Separator(f).grid(row=16, column=0, columnspan=2, sticky="we", pady=(12, 8))
        ttk.Label(f, text=f"Sürüm: {core.__version__}").grid(row=17, column=0, sticky="w")
        ub = ttk.Button(f, text="Güncelle", command=lambda: app.check_update(self))
        ub.grid(row=17, column=1, sticky="w")
        app.tip(ub, "Yeni sürüm varsa indirir, kurar ve programı yeniden açar. Ayarlar korunur.")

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
        self.app.cfg["tips"] = self.tips_var.get()
        save_config(self.app.cfg)
        self.app.apply_tips()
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
#  Ürün ağacı sekmesi
# --------------------------------------------------------------------------- #
ALL, CHECK, ASM = "Tümü", "⚠ Kontrol gereken", "Montaj"


def hexcolor(c):
    return "#" + c


class BomTab(ttk.Frame):
    COLS = ["ad", "miktar", "toplam", "birim", "kategori", "detay", "dosyalar", "montajlar", "kontrol"]
    HEADS = {"ad": ("Ürün Adı", 250), "miktar": ("Miktar", 65), "toplam": ("Toplam Miktar", 105),
             "birim": ("Birim", 55), "kategori": ("Sınıf", 125), "detay": ("Plaka / Kesit", 125),
             "dosyalar": ("Dosyalar", 105), "montajlar": ("Üst Montaj", 130), "kontrol": ("Kontrol Notu", 240)}
    CENTER = {"miktar", "toplam", "birim"}

    def __init__(self, app, nb, item):
        super().__init__(nb, padding=(6, 6))
        self.app, self.item = app, item
        self.thumbs = Thumbs(app.thumb_size)
        self.last_result = None

        # --- üst satır
        top = ttk.Frame(self)
        top.pack(fill="x")
        self.title_var = tk.StringVar()
        ttk.Label(top, textvariable=self.title_var, font=("Segoe UI", 11, "bold")).pack(side="left")
        cb = ttk.Button(top, text="Sekmeyi Kapat", command=lambda: app.close_tab(self))
        cb.pack(side="right")
        app.tip(cb, TIPS["close_tab"])
        ob = ttk.Button(top, text="Odoo'da Aç", command=lambda: webbrowser.open(item["url"]))
        ob.pack(side="right", padx=6)
        app.tip(ob, TIPS["odoo_tab"])
        ab = ttk.Button(top, text="Uygula", width=7, command=self.apply_qty)
        ab.pack(side="right")
        self.qty_var = tk.StringVar(value=core.fmt_qty(item["qty"]))
        qs = ttk.Spinbox(top, from_=1, to=10000, textvariable=self.qty_var, width=6)
        qs.pack(side="right", padx=4)
        qs.bind("<Return>", lambda e: self.apply_qty())
        ql = ttk.Label(top, text="Miktar:")
        ql.pack(side="right")
        for w in (qs, ql, ab):
            app.tip(w, TIPS["tab_qty"])

        self.stats_var = tk.StringVar()
        ttk.Label(self, textvariable=self.stats_var, foreground="#444", wraplength=1000,
                  justify="left").pack(anchor="w", pady=(2, 0))
        self.status_var = tk.StringVar()
        ttk.Label(self, textvariable=self.status_var, foreground="#15803d").pack(anchor="w")

        # --- filtreler
        vbar = ttk.Frame(self, padding=(0, 6, 0, 0))
        vbar.pack(fill="x")
        ttk.Label(vbar, text="Görünüm:").pack(side="left")
        self.mode = tk.StringVar(value="tree")
        for text, val in [("Ürün Ağacı", "tree"), ("Parça Listesi", "flat")]:
            rb = ttk.Radiobutton(vbar, text=text, value=val, variable=self.mode, command=self.refill)
            rb.pack(side="left", padx=(6, 6))
            app.tip(rb, TIPS["view"])
        self.count_var = tk.StringVar()
        ttk.Label(vbar, textvariable=self.count_var, foreground="#555").pack(side="right")
        bar = ttk.Frame(self, padding=(0, 4, 0, 4))
        bar.pack(fill="x")

        def labeled(text, widget, tip):
            lab = ttk.Label(bar, text=text)
            lab.pack(side="left")
            widget.pack(side="left", padx=(4, 10))
            app.tip(lab, tip)
            app.tip(widget, tip)

        self.cat_var = tk.StringVar(value=ALL)
        self.cat_cb = ttk.Combobox(bar, textvariable=self.cat_var, state="readonly", width=18)
        self.cat_cb.bind("<<ComboboxSelected>>", lambda e: self.refill())
        labeled("Sınıf:", self.cat_cb, TIPS["f_cat"])
        self.det_var = tk.StringVar(value=ALL)
        self.det_cb = ttk.Combobox(bar, textvariable=self.det_var, state="readonly", width=15)
        self.det_cb.bind("<<ComboboxSelected>>", lambda e: self.refill())
        labeled("Plaka / Kesit:", self.det_cb, TIPS["f_detail"])
        self.text_var = tk.StringVar()
        te = ttk.Entry(bar, textvariable=self.text_var, width=18)
        self.text_var.trace_add("write", lambda *a: self.refill())
        labeled("Parça adı / kod:", te, TIPS["f_text"])
        self.missing_var = tk.BooleanVar(value=False)
        mc = ttk.Checkbutton(bar, text="Eksik PDF", variable=self.missing_var, command=self.refill)
        mc.pack(side="left")
        app.tip(mc, TIPS["f_missing"])
        rs = ttk.Button(bar, text="Filtreyi Temizle", command=self.clear_filters)
        rs.pack(side="left", padx=(10, 0))

        # --- tablo
        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True)
        tv = self.tv = ttk.Treeview(frame, columns=self.COLS, style="Thumb.Treeview",
                                    show=("tree", "headings"), selectmode="browse")
        tv.heading("#0", text="İç Referans")
        tv.column("#0", width=220, stretch=False)
        for c in self.COLS:
            tv.heading(c, text=self.HEADS[c][0], command=lambda c=c: self.sort(c))
            tv.column(c, width=self.HEADS[c][1], stretch=c in ("ad", "kontrol"),
                      anchor="center" if c in self.CENTER else "w")
        bold = tkfont.nametofont("TkDefaultFont").copy()
        bold.configure(weight="bold")
        self._bold = bold
        for lvl, color in enumerate(core.ASM_LEVEL_COLORS):
            tv.tag_configure(f"asm{lvl}", background=hexcolor(color), font=bold)
        tv.tag_configure("part", background=hexcolor(core.PART_COLOR))
        tv.tag_configure("check", foreground="#B45309")
        tv.tag_configure("dim", foreground="#8a8a8a")
        ys = ttk.Scrollbar(frame, orient="vertical", command=tv.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tv.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tv.bind("<Double-1>", lambda e: self.open_item(tv.identify_row(e.y)))
        tv.bind("<Button-1>", self.click, add="+")
        tv.bind("<Button-3>", self.menu)
        bind_zoom(tv, app)
        app.tip(tv, TIPS["tree"])
        tv.pid_of = {}

        self.set_analysis(item["analysis"])

    # ---- veri
    @property
    def an(self):
        return self.item["analysis"]

    def tab_text(self):
        mark = "  ✓" if self.last_result else ""
        return f"{self.item['label']}  x{core.fmt_qty(self.item['qty'])}{mark}"

    def set_analysis(self, an):
        self.item["analysis"] = an
        self.thumbs = Thumbs(self.app.thumb_size)
        root = an.agg[an.pid]["r"]
        self.title_var.set(f"{an.label}  {root['name']}")
        stats = an.category_stats()
        parts = [f"{c}: {v['cesit']}" + (f" (⚠{v['kontrol']})" if v["kontrol"] else "") for c, v in stats.items()]
        miss = len(an.missing_pdf_pids())
        self.stats_var.set("   ·   ".join(parts) + (f"   ·   Eksik PDF: {miss}" if miss else ""))
        self.missing = set(an.missing_pdf_pids())
        self.detail = {}
        for pid in an.agg:
            plate, sec = an.plate(pid), an.section(pid)
            if plate:
                self.detail[pid] = plate[2]
            elif sec:
                self.detail[pid] = sec["kesit"] + (f" L{core.fmt_qty(sec['boy'])}" if sec["boy"] else "")
            elif an.cls[pid]["kategori"] == "Sac":
                self.detail[pid] = "Belirsiz"
            else:
                self.detail[pid] = ""
        cats = [ALL, CHECK, ASM] + [c for c in stats if c != ASM]
        self.cat_cb.config(values=cats)
        if self.cat_var.get() not in cats:
            self.cat_var.set(ALL)
        dets = [ALL] + sorted({d.split(" L")[0] for d in self.detail.values() if d})
        self.det_cb.config(values=dets)
        if self.det_var.get() not in dets:
            self.det_var.set(ALL)
        self.refill()

    def clear_filters(self):
        self.cat_var.set(ALL)
        self.det_var.set(ALL)
        self.missing_var.set(False)
        self.text_var.set("")

    def apply_qty(self):
        q = self.app.parse_qty(self.qty_var.get())
        if q is None or q == self.item["qty"]:
            return
        self.app.reanalyze(self, q)

    # ---- filtre
    def filters_active(self):
        return (self.cat_var.get() != ALL or self.det_var.get() != ALL or self.missing_var.get()
                or bool(self.text_var.get().strip()))

    def match(self, pid, is_leaf):
        c = self.an.cls[pid]
        cat = self.cat_var.get()
        if cat == CHECK and not c["kontrol"]:
            return False
        if cat == ASM and is_leaf:
            return False
        if cat not in (ALL, CHECK, ASM) and c["kategori"] != cat:
            return False
        det = self.det_var.get()
        if det != ALL and self.detail.get(pid, "").split(" L")[0] != det:
            return False
        if self.missing_var.get() and pid not in self.missing:
            return False
        q = siniflandirma.norm(self.text_var.get().strip())
        if q:
            r = self.an.agg[pid]["r"]
            hay = siniflandirma.norm(" ".join([r["code"], r["name"], self.detail.get(pid, ""), c["neden"]]))
            if q not in hay:
                return False
        return True

    # ---- satırlar
    def _files_text(self, pid):
        fn = self.an.file_names(pid)
        return " ".join(f"{f}✓" for f in core.FOLDERS if fn.get(f))

    def _values(self, pid, qty, total, parents):
        r, c = self.an.agg[pid]["r"], self.an.cls[pid]
        return [r["name"], core.fmt_qty(qty), core.fmt_qty(total), r["uom"], c["kategori"],
                self.detail.get(pid, ""), self._files_text(pid), ", ".join(parents),
                f"⚠ {c['neden']}" if c["kontrol"] else ""]

    def _tags(self, pid, level, is_leaf, dim=False):
        tags = ["part" if is_leaf else f"asm{min(level, len(core.ASM_LEVEL_COLORS) - 1)}"]
        if dim:
            tags.append("dim")
        return tags

    def _image(self, pid):
        return self.thumbs.get(pid, self.an.images.get(pid)) or ""

    def refill(self):
        tv = self.tv
        tv.delete(*tv.get_children())
        tv.pid_of = {}
        flat = self.mode.get() == "flat"
        tv["displaycolumns"] = [c for c in self.COLS if c != ("miktar" if flat else "montajlar")]
        (self.fill_flat if flat else self.fill_tree)()

    def fill_tree(self):
        tv, rows = self.tv, self.an.rows
        active = self.filters_active()
        show = set(range(len(rows))) if not active else set()
        hit = set()
        if active:
            stack = {}
            for i, row in enumerate(rows):
                stack[row["level"]] = i
                if self.match(row["pid"], row["is_leaf"]):
                    hit.add(i)
                    show.update(stack[lv] for lv in range(row["level"] + 1))
        parents, n, total = {}, 0, 0.0
        for i, row in enumerate(rows):
            if i not in show:
                continue
            parent = parents.get(row["level"] - 1, "")
            iid = f"r{i}"
            img = self._image(row["pid"])
            tv.insert(parent, "end", iid=iid, text=" " + (row["code"] or row["name"]),
                      values=self._values(row["pid"], row["qty"], row["total"], []),
                      tags=self._tags(row["pid"], row["level"], row["is_leaf"], active and i not in hit),
                      open=active or row["level"] < 2, **({"image": img} if img else {}))
            tv.pid_of[iid] = row["pid"]
            parents[row["level"]] = iid
            if row["is_leaf"] and (not active or i in hit):
                n += 1
                total += row["total"]
        self.count_var.set(f"{n} parça satırı, toplam {core.fmt_qty(total)}")

    def fill_flat(self):
        tv, an = self.tv, self.an
        include_asm = self.cat_var.get() == ASM or self.missing_var.get()
        n, total = 0, 0.0
        for pid, a in an.agg.items():
            r = a["r"]
            if pid == an.pid or (not r["is_leaf"] and not include_asm):
                continue
            if not self.match(pid, r["is_leaf"]):
                continue
            iid = f"p{pid}"
            img = self._image(pid)
            tv.insert("", "end", iid=iid, text=" " + (r["code"] or r["name"]),
                      values=self._values(pid, a["total"], a["total"], a["parents"]),
                      tags=self._tags(pid, r["level"], r["is_leaf"]), **({"image": img} if img else {}))
            tv.pid_of[iid] = pid
            if r["is_leaf"]:
                n += 1
                total += a["total"]
        self.count_var.set(f"{n} kalem, toplam {core.fmt_qty(total)}")

    def sort(self, col):
        tv = self.tv
        rev = getattr(tv, "_sort", None) == (col, False)
        tv._sort = (col, rev)

        def key(iid):
            v = tv.set(iid, col)
            try:
                return (0, float(v.replace(",", ".")))
            except ValueError:
                return (1, v.lower())
        for parent in {tv.parent(i) for i in tv.pid_of}:
            for idx, iid in enumerate(sorted(tv.get_children(parent), key=key, reverse=rev)):
                tv.move(iid, parent, idx)

    def set_thumb_size(self, size):
        self.thumbs = Thumbs(size)
        for iid, pid in self.tv.pid_of.items():
            self.tv.item(iid, image=self._image(pid))

    def set_images(self, images):
        self.an.images = images
        self.set_thumb_size(self.app.thumb_size)

    # ---- eylemler
    def click(self, event):
        if on_image(self.tv, event):
            iid = self.tv.identify_row(event.y)
            if iid in self.tv.pid_of:
                self.show_image(self.tv.pid_of[iid])

    def show_image(self, pid):
        r = self.an.agg[pid]["r"]
        ImageViewer(self.app, pid, f"{r['code']}  {r['name']}", self.an.images.get(pid))

    def open_item(self, iid):
        pid = self.tv.pid_of.get(iid)
        if pid:
            webbrowser.open(self.an.link(pid))

    def menu(self, event):
        iid = self.tv.identify_row(event.y)
        if not iid:
            return
        self.tv.selection_set(iid)
        pid = self.tv.pid_of.get(iid)
        r = self.an.agg[pid]["r"]
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Odoo'da Aç", command=lambda: self.open_item(iid))
        if self.an.images.get(pid):
            m.add_command(label="Görseli Büyüt", command=lambda: self.show_image(pid))
        if not r["is_leaf"] and pid != self.an.pid:
            m.add_command(label="Yeni Sekmede Aç", command=lambda: self.app.fetch(r["code"], self.item["qty"]))
        m.add_separator()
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
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        self.q = queue.Queue()
        self.worker = None
        self.stop_flag = threading.Event()
        self.last_outdir = None
        self.odoo = None
        self.odoo_cfg = None
        self.tabs = []
        self.thumb_size = int(self.cfg.get("thumb_size") or 32)
        self.large_images = {}
        self._tips = []
        self._hints = []

        root.title(APP_NAME)
        root.geometry("1400x820")
        root.minsize(1100, 640)
        ttk.Style().configure("Thumb.Treeview", rowheight=row_height(self.thumb_size))

        pw = ttk.PanedWindow(root, orient="horizontal")
        pw.pack(fill="both", expand=True)
        left = ttk.Frame(pw, padding=10, width=330)
        right = ttk.Frame(pw, padding=(4, 10, 10, 10))
        pw.add(left, weight=0)
        pw.add(right, weight=1)
        left.columnconfigure(0, weight=1)

        # --- giriş
        g = ttk.LabelFrame(left, text=" Ürün Ağacı ", padding=8)
        g.grid(row=0, column=0, sticky="we")
        g.columnconfigure(0, weight=1)
        self.hint(g, "Montajın iç referansını veya Odoo bağlantısını yazıp Getir'e basın.", row=0)
        self.input_var = tk.StringVar()
        ent = ttk.Entry(g, textvariable=self.input_var, font=("Segoe UI", 11))
        ent.grid(row=1, column=0, sticky="we", ipady=2)
        ent.bind("<Return>", lambda e: self.fetch())
        ent.focus_set()
        self.tip(ent, TIPS["input"])
        self.get_btn = ttk.Button(g, text="Getir", width=8, command=self.fetch)
        self.get_btn.grid(row=1, column=1, padx=(6, 0))
        self.tip(self.get_btn, TIPS["getir"])
        qf = ttk.Frame(g)
        qf.grid(row=2, column=0, columnspan=2, sticky="we", pady=(6, 0))
        ql = ttk.Label(qf, text="Miktar:")
        ql.pack(side="left")
        self.qty_var = tk.StringVar(value="1")
        qs = ttk.Spinbox(qf, from_=1, to=10000, textvariable=self.qty_var, width=6)
        qs.pack(side="left", padx=4)
        qs.bind("<Return>", lambda e: self.fetch())
        for w in (ql, qs):
            self.tip(w, TIPS["qty"])
        pb = ttk.Button(qf, text="Yapıştır", command=self.paste)
        pb.pack(side="right")
        self.tip(pb, TIPS["paste"])

        # --- seçenekler
        o = ttk.LabelFrame(left, text=" Çıktılar ve Seçenekler ", padding=8)
        o.grid(row=1, column=0, sticky="we", pady=(10, 0))
        self.hint(o, "İndirilecek dosyalar ve ek özellikler. Varsayılan: tümü açık.", row=0)
        self.opts = {}
        for i, (key, text) in enumerate(OPTIONS, 1):
            v = tk.BooleanVar(value=bool(self.cfg.get(key, True)))
            cb = ttk.Checkbutton(o, text=text, variable=v)
            cb.grid(row=i, column=0, sticky="w")
            self.tip(cb, TIPS[key])
            self.opts[key] = v
        if not gorsel.available():
            self.opts["images"].set(False)
        self.opts["images"].trace_add("write", lambda *a: self.on_images_toggled())
        sf = ttk.Frame(o)
        sf.grid(row=len(OPTIONS) + 1, column=0, sticky="w", pady=(6, 0))
        sl = ttk.Label(sf, text="Görsel boyutu (px):")
        sl.pack(side="left")
        self.size_var = tk.StringVar(value=str(self.thumb_size))
        size_cb = ttk.Combobox(sf, textvariable=self.size_var, values=[str(x) for x in THUMB_SIZES],
                               state="readonly", width=4)
        size_cb.pack(side="left", padx=4)
        size_cb.bind("<<ComboboxSelected>>", lambda e: self.set_thumb_size(int(self.size_var.get())))
        for w in (sl, size_cb):
            self.tip(w, TIPS["thumb"])

        # --- kayıt konumu
        k = ttk.LabelFrame(left, text=" Kayıt Konumu ", padding=8)
        k.grid(row=2, column=0, sticky="we", pady=(10, 0))
        k.columnconfigure(0, weight=1)
        self.hint(k, "Her montaj: <konum>\\<iç referans>\\PDF, DXF, IGS", row=0, columnspan=2)
        self.dir_var = tk.StringVar(value=self.cfg.get("export_dir") or default_export_dir())
        de = ttk.Entry(k, textvariable=self.dir_var)
        de.grid(row=1, column=0, sticky="we")
        self.tip(de, TIPS["export_dir"])
        ttk.Button(k, text="Değiştir...", command=self.choose_dir).grid(row=1, column=1, padx=(6, 0))

        # --- indirme
        d = ttk.Frame(left)
        d.grid(row=3, column=0, sticky="we", pady=(12, 0))
        d.columnconfigure(0, weight=1)
        d.columnconfigure(1, weight=1)
        self.dl_tab_btn = ttk.Button(d, text="Bu Sekmeyi İndir", command=lambda: self.download(False))
        self.dl_tab_btn.grid(row=0, column=0, sticky="we", padx=(0, 3))
        self.tip(self.dl_tab_btn, TIPS["dl_tab"])
        self.dl_all_btn = ttk.Button(d, text="Tümünü İndir", command=lambda: self.download(True))
        self.dl_all_btn.grid(row=0, column=1, sticky="we", padx=(3, 0))
        self.tip(self.dl_all_btn, TIPS["dl_all"])
        self.stop_btn = ttk.Button(d, text="İptal", command=self.stop, state="disabled")
        self.stop_btn.grid(row=1, column=0, sticky="we", padx=(0, 3), pady=(6, 0))
        self.tip(self.stop_btn, TIPS["stop"])
        self.open_btn = ttk.Button(d, text="Klasörü Aç", state="disabled",
                                   command=lambda: open_folder(self.last_outdir))
        self.open_btn.grid(row=1, column=1, sticky="we", padx=(3, 0), pady=(6, 0))
        self.tip(self.open_btn, TIPS["open_dir"])

        self.pbar = ttk.Progressbar(left, mode="determinate")
        self.pbar.grid(row=4, column=0, sticky="we", pady=(12, 2))
        self.status = tk.StringVar(value="Hazır.")
        ttk.Label(left, textvariable=self.status, wraplength=300).grid(row=5, column=0, sticky="w")
        self.logbox = ScrolledText(left, height=6, width=36, state="disabled", font=("Consolas", 8), wrap="none")
        self.logbox.grid(row=6, column=0, sticky="nsew", pady=(6, 0))
        left.rowconfigure(6, weight=1)
        sb = ttk.Button(left, text="Ayarlar", command=lambda: SettingsDialog(self))
        sb.grid(row=7, column=0, sticky="e", pady=(8, 0))
        self.tip(sb, TIPS["settings"])

        # --- sekmeler
        self.nb = ttk.Notebook(right)
        self.nb.pack(fill="both", expand=True)
        self.tip(self.nb, TIPS["notebook"])
        self.nb.bind("<Button-3>", self.tab_menu)
        self.nb.bind("<Button-2>", self.tab_middle)
        self.empty = ttk.Frame(self.nb, padding=30)
        ttk.Label(self.empty, text="Soldaki kutuya montajın iç referansını yazıp Getir'e basın.\n"
                                   "Her montaj ayrı sekmede açılır.", foreground="#666",
                  font=("Segoe UI", 11), justify="left").pack(anchor="nw")
        self.nb.add(self.empty, text="  Başlangıç  ")

        self.apply_tips()
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(100, self.poll)
        if not (self.cfg.get("url") and self.cfg.get("user") and self.cfg.get("key")):
            self.log("Bağlantı ayarları eksik: Ayarlar.")
            root.after(300, lambda: SettingsDialog(self))

    # ------------------------------------------------------------------ ipuçları
    def tip(self, widget, text):
        self._tips.append(Tooltip(self, widget, text))

    def hint(self, parent, text, row, column=0, columnspan=2):
        lab = ttk.Label(parent, text=text, foreground="#777", wraplength=290, justify="left")
        lab.grid(row=row, column=column, columnspan=columnspan, sticky="w", pady=(0, 4))
        self._hints.append(lab)
        return lab

    def apply_tips(self):
        on = self.cfg.get("tips", True)
        for lab in self._hints:
            if on:
                lab.grid()
            else:
                lab.grid_remove()

    def on_rules_saved(self):
        self.log("Sınıf kuralları kaydedildi.")
        if self.tabs:
            c = load_classifier()
            for t in self.tabs:
                t.an.classifier = c
                t.an.classify_all()
                t.set_analysis(t.an)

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

    def opt(self, key):
        return bool(self.opts[key].get())

    def remember_choices(self):
        for k, v in self.opts.items():
            self.cfg[k] = v.get()
        self.cfg.update(thumb_size=self.thumb_size, export_dir=self.dir_var.get().strip())
        try:
            save_config(self.cfg)
        except OSError:
            pass

    def parse_qty(self, text):
        try:
            q = float(str(text).replace(",", "."))
            if q <= 0:
                raise ValueError
            return q
        except ValueError:
            messagebox.showwarning(APP_NAME, "Miktar pozitif bir sayı olmalı.")
            return None

    def busy(self):
        return bool(self.worker and self.worker.is_alive())

    def set_running(self, running):
        state = "disabled" if running else "normal"
        for b in (self.get_btn, self.dl_tab_btn, self.dl_all_btn):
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
                key = (cfg.get("url"), cfg.get("db"), cfg.get("user"))
                if self.odoo is None or self.odoo_cfg != key:
                    self.odoo = connect(cfg)
                    self.odoo_cfg = key
                    put(("log", f"Bağlandı: {self.odoo.url}  (veritabanı: {self.odoo.db})"))
                fn(put)
            except core.ExportError as e:
                put(("error", str(e)))
            except Exception as e:  # noqa
                self.odoo = None
                put(("error", f"Beklenmeyen hata: {type(e).__name__}: {e}"))
            finally:
                put(("idle", None))
        self.worker = threading.Thread(target=wrapper, daemon=True)
        self.worker.start()
        return True

    def current_tab(self):
        sel = self.nb.select()
        return next((t for t in self.tabs if str(t) == sel), None)

    # ------------------------------------------------------------------ getir
    def _analyze(self, put, pid, label, qty, bom):
        extra = self.cfg.get("extra_field", "").strip()
        return core.analyze(self.odoo, pid, label, qty, extra_fields=[extra] if extra else [],
                            forced_bom=bom, classifier=load_classifier(), images=self.opt("images"),
                            image_cache=image_cache_dir(), log=lambda m: put(("log", m)),
                            should_stop=self.stop_flag.is_set)

    def fetch(self, text=None, qty=None):
        text = (text if text is not None else self.input_var.get()).strip()
        if not text:
            messagebox.showwarning(APP_NAME, "İç referans veya bağlantı girilmedi.")
            return
        qty = qty if qty is not None else self.parse_qty(self.qty_var.get())
        if qty is None:
            return

        def work(put):
            pid, label, bom, warn = core.resolve_input(self.odoo, text)
            for t in self.tabs:
                if t.item["pid"] == pid and t.item["bom"] == bom and t.item["qty"] == qty:
                    put(("select_tab", t))
                    return
            p = self.odoo.read("product.product", [pid], ["name", "product_tmpl_id"])[0]
            an = self._analyze(put, pid, label, qty, bom)
            put(("fetched", dict(pid=pid, label=label, bom=bom, warn=warn, name=p["name"], qty=qty,
                                 url=gorsel.odoo_product_url(self.odoo.url, core.m2o_id(p["product_tmpl_id"])),
                                 analysis=an)))
        self.run_bg(work, f"'{text}' okunuyor...")

    def on_fetched(self, item):
        if self.empty is not None:
            self.nb.forget(self.empty)
            self.empty.destroy()
            self.empty = None
        tab = BomTab(self, self.nb, item)
        self.tabs.append(tab)
        self.nb.add(tab, text=tab.tab_text())
        self.nb.select(tab)
        self.input_var.set("")
        an = item["analysis"]
        n = sum(v["kontrol"] for v in an.category_stats().values())
        msg = f"{item['label']}: {len(an.leaf_pids())} parça" + (f", ⚠ {n}" if n else "")
        self.log("Açıldı: " + msg + (f"   UYARI: {item['warn']}" if item["warn"] else ""))
        self.status.set(msg)

    def reanalyze(self, tab, qty):
        it = tab.item

        def work(put):
            put(("reanalyzed", (tab, qty, self._analyze(put, it["pid"], it["label"], qty, it["bom"]))))
        self.run_bg(work, f"{it['label']} yeniden hesaplanıyor...")

    def on_images_toggled(self):
        if not self.opt("images") or not self.tabs:
            return
        todo = [t for t in self.tabs if not t.an.images]
        if not todo:
            return

        def work(put):
            for t in todo:
                imgs = gorsel.fetch_images(self.odoo, list(t.an.agg), image_cache_dir(),
                                           log=lambda m: put(("log", m)), should_stop=self.stop_flag.is_set)
                put(("images", (t, imgs)))
        self.run_bg(work, "Görseller yükleniyor...")

    def close_tab(self, tab):
        if tab in self.tabs:
            self.tabs.remove(tab)
            self.nb.forget(tab)
            tab.destroy()

    def _tab_at(self, event):
        try:
            idx = self.nb.index(f"@{event.x},{event.y}")
        except tk.TclError:
            return None
        widget = self.nb.nametowidget(self.nb.tabs()[idx])
        return widget if widget in self.tabs else None

    def tab_menu(self, event):
        tab = self._tab_at(event)
        if not tab:
            return
        m = tk.Menu(self.root, tearoff=0)
        m.add_command(label="Sekmeyi Kapat", command=lambda: self.close_tab(tab))
        m.add_command(label="Diğer Sekmeleri Kapat",
                      command=lambda: [self.close_tab(t) for t in list(self.tabs) if t is not tab])
        m.add_command(label="Odoo'da Aç", command=lambda: webbrowser.open(tab.item["url"]))
        m.tk_popup(event.x_root, event.y_root)

    def tab_middle(self, event):
        tab = self._tab_at(event)
        if tab:
            self.close_tab(tab)

    # ------------------------------------------------------------------ görsel
    def set_thumb_size(self, size):
        size = min(max(int(size), THUMB_SIZES[0]), THUMB_SIZES[-1])
        self.thumb_size = self.cfg["thumb_size"] = size
        self.size_var.set(str(size))
        ttk.Style().configure("Thumb.Treeview", rowheight=row_height(size))
        for t in self.tabs:
            t.set_thumb_size(size)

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

    # ------------------------------------------------------------------ indirme
    def download(self, all_tabs):
        tabs = list(self.tabs) if all_tabs else [t for t in [self.current_tab()] if t]
        if not tabs:
            messagebox.showwarning(APP_NAME, "Açık ürün ağacı yok. Önce iç referans girip Getir'e basın.")
            return
        want = {n for k, n in [("want_pdf", "PDF"), ("want_dxf", "DXF"), ("want_igs", "IGS"),
                               ("want_bom", "BOM")] if self.opt(k)}
        if not want:
            messagebox.showwarning(APP_NAME, "Çıktı seçilmedi.")
            return
        base = self.dir_var.get().strip()
        if not base:
            messagebox.showwarning(APP_NAME, "Kayıt konumu boş.")
            return
        self.remember_choices()
        old = [t.item["label"] for t in tabs
               if any(f in want and os.path.isdir(os.path.join(base, t.item["label"], f))
                      and os.listdir(os.path.join(base, t.item["label"], f)) for f in core.FOLDERS)]
        clean = False
        if old:
            if not messagebox.askyesno(
                    "Mevcut klasörler",
                    "Önceki indirme bulunan klasörler:\n  " + ", ".join(old) +
                    "\n\nEvet: PDF/DXF/IGS klasörleri silinir ve yeniden indirilir\nHayır: iptal",
                    icon="warning"):
                return
            clean = True
        opts = dict(want=want, base=base, dxf_qty=self.opt("dxf_qty"), dxf_by_plate=self.opt("dxf_by_plate"),
                    images=self.opt("images"), combined=self.opt("combined") and len(tabs) > 1 and "BOM" in want,
                    extra=self.cfg.get("extra_field", "").strip(), clean=clean)
        jobs = [(t, dict(t.item)) for t in tabs]
        for t in tabs:
            t.status_var.set("Sırada...")

        def work(put):
            classifier = load_classifier()
            results, analyses, errors = [], [], []
            for n, (tab, it) in enumerate(jobs, 1):
                if self.stop_flag.is_set():
                    put(("tab_status", (tab, "İptal edildi", None)))
                    continue
                put(("tab_status", (tab, "İndiriliyor...", None)))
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
                    put(("tab_status", (tab, "İndirildi: " + self._summary(res), res)))
                except core.ExportError as e:
                    errors.append(f"{it['label']}: {e}")
                    put(("tab_status", (tab, f"Hata: {e}", None)))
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
        if st.get("missing_pdf"):
            parts.append(f"eksik PDF {st['missing_pdf']}")
        return ", ".join(parts)

    def stop(self):
        self.stop_flag.set()
        self.status.set("İptal ediliyor...")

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
                elif kind == "fetched":
                    self.on_fetched(data)
                elif kind == "select_tab":
                    self.nb.select(data)
                    self.status.set(f"{data.item['label']} zaten açık.")
                elif kind == "reanalyzed":
                    tab, qty, an = data
                    if tab in self.tabs:
                        tab.item["qty"] = qty
                        tab.last_result = None
                        tab.set_analysis(an)
                        self.nb.tab(tab, text=tab.tab_text())
                    self.status.set("Hazır.")
                elif kind == "images":
                    tab, imgs = data
                    if tab in self.tabs:
                        tab.set_images(imgs)
                    self.status.set("Hazır.")
                elif kind == "tab_status":
                    tab, text, res = data
                    if tab in self.tabs:
                        tab.status_var.set(text)
                        if res:
                            tab.last_result = res
                            tab.item["analysis"] = res["analysis"]
                            self.nb.tab(tab, text=tab.tab_text())
                elif kind == "done":
                    self.finish(data)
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
                elif kind == "error":
                    self.status.set("Hata.")
                    self.log("HATA: " + data)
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
