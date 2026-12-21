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
from collections import OrderedDict, defaultdict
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


def assignments_path():
    return os.path.join(app_dir(), "atamalar.json")


def load_assignments():
    try:
        with open(assignments_path(), encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return {}


def save_assignments(data):
    with open(assignments_path(), "w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)


def load_classifier(overrides=None):
    return siniflandirma.Classifier(siniflandirma.load_rules(rules_path()), overrides)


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
    "input": "Montajın iç referansı (örnek: AS-3050), satış siparişi numarası (örnek: SO2366) veya Odoo'daki "
             "ürün / ürün ağacı / sipariş sayfasının bağlantısı. Siparişte hizmet satırları atlanır.",
    "getir": "Ürün ağacını Odoo'dan okur ve sağ tarafta yeni bir sekmede açar. Kısayol: Enter.",
    "qty": "Kaç adet montaj (siparişte kaç sipariş seti) için liste hazırlanacağı. Tüm parça miktarları ve "
           "DXF adetleri bununla çarpılır.",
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
    "notebook": "Her montaj ayrı sekmede açılır. Sekmeyi kapatmak için sekmeye sağ tıklayın veya 'Sekmeyi Kapat'. "
                "'＋ Montaj Oluştur': boş özel montaj sekmesi.",
    "pages": "Ürün Ağacı: montaj hiyerarşisi. Diğer sayfalar: her kategorinin parçaları, toplam miktarlarla. "
             "Kural ile kategorisi bulunamayan parçalar Kategori Yok sayfasındadır.",
    "excel_tab": "Bu sekmenin Excel listesini dosya indirmeden oluşturur; atanmış kategoriler dahil.",
    "f_check": "Yalnızca kategorisi ürün adına bakılarak tahmin edilen parçalar.",
    "cat_table": "Çift tık: Odoo'da aç. Sağ tık: kategori değiştir, manuel atamayı kaldır.",
    "yok_table": "Atanacak Kategori hücresine tıklayıp kategori seçin veya satırları seçip üstten 'Ata'. "
                 "Onayla ile parçalar seçilen kategori sayfasına taşınır.",
    "assign": "Seçili satırlara (Ctrl / Shift ile çoklu seçim) aynı kategoriyi atar. Onaylanana kadar geçicidir.",
    "assign_clear": "Seçili satırların (seçim yoksa tümünün) bekleyen atamasını kaldırır.",
    "assign_confirm": "Bekleyen atamaları uygular; parçalar kategori sayfalarına taşınır. Atamalar bu bilgisayarda "
                      "saklanır, aynı parça sonraki listelerde de atanmış kategoriyle gelir.",
    "tab_qty": "Bu sekmenin montaj adedi. Değiştirip 'Uygula' ile miktarları yeniden hesaplayın.",
    "f_detail": "Sac parçalar için plaka (malzeme-kalınlık), boru / profil için kesit.",
    "f_text": "İç referans, ürün adı, plaka / kesit veya kontrol notunda arar.",
    "f_missing": "Yalnızca PDF'i olmayan montajları ve imal parçalarını gösterir.",
    "tree": "Kutucuk: dışa aktarmaya dahil (PDF, DXF, IGS, Excel). Montajın işareti kaldırılınca alt satırları da "
            "hariç tutulur. Boşluk tuşu seçili satırların işaretini değiştirir. Mavi: montaj, sarı: parça. "
            "Çift tık: Odoo'da aç. Sağ tık: kategori ata.",
    "tree_open": "Tüm montajları açar / kapatır.",
    "custom_tab": "Boş bir özel montaj sekmesi açar. Ürün, montaj ve siparişler istenen adette eklenir, "
                  "tek liste olarak dışa aktarılır.",
    "custom_code": "Ürün / montaj iç referansı, sipariş numarası veya Odoo bağlantısı. Enter: ekle.",
    "custom_qty": "Eklenecek adet. Siparişte satır miktarları bu sayıyla çarpılır.",
    "custom_name": "Sekme adı; dışa aktarma klasörü ve Excel adı olarak kullanılır.",
    "custom_tree": "Üst satırların Miktar hücresine tıklayıp adet değiştirin. Delete veya sağ tık: "
                   "kalemi montajdan çıkar.",
    "tree_check": "Tüm satırları dışa aktarmaya dahil eder / hariç tutar.",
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
    "2. Kategori Yok sayfasından manuel atanmışsa: atanan kategori\n"
    "3. İç referans veya DXF adı bir önekle başlıyorsa: önekin sınıfı (FE- Fitil Kesiti, AE- Alüminyum Profil)\n"
    "4. DXF varsa: Sac/Plaka.  IGS varsa: Boru/Profil (adındaki 40x40x3mm L1500 veya @60x4_L1500 kesit olarak okunur)\n"
    "5. Odoo ürün kategorisi, listedeki sınıfların 'Odoo kategorisi' ifadelerinden birini içeriyorsa: o sınıf (kesin)\n"
    "6. Ürün adında bir sınıfın kelimesi geçiyorsa: o sınıf (⚠ kontrol notu)\n"
    "7. Ürün adı bir sınıfın desenine uyuyorsa: o sınıf (⚠ kontrol notu)\n"
    "8. Hiçbiri uymazsa: Kategori Yok. Bu parçalara sekmedeki Kategori Yok sayfasından kategori atanır.\n"
    "5-7. adımlarda sınıflar listedeki sırayla denenir."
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
                           "Varsayılan: Kategori Yok. Bu parçalar teknik resim (PDF) kontrolüne dahildir.",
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
        self.default_var.set(self.data.get("varsayilan_kategori", siniflandirma.YOK))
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
        out["varsayilan_kategori"] = self.default_var.get().strip() or siniflandirma.YOK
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


CHECK_W = 16


def make_check_icons():
    """İşaret kutusu görselleri: on, off, part."""
    n = CHECK_W

    def box(fill, border):
        img = tk.PhotoImage(width=n, height=n)
        img.put(border, to=(1, 1, n - 1, n - 1))
        img.put(fill, to=(2, 2, n - 2, n - 2))
        return img
    on = box("#2563eb", "#1d4ed8")
    for x0, y0, x1, y1 in ((4, 8, 7, 11), (7, 11, 12, 5)):
        steps = max(abs(x1 - x0), abs(y1 - y0))
        for k in range(steps + 1):
            x = round(x0 + (x1 - x0) * k / steps)
            y = round(y0 + (y1 - y0) * k / steps)
            on.put("#ffffff", to=(x, y, x + 2, y + 2))
    off = box("#ffffff", "#6b7280")
    part = box("#ffffff", "#2563eb")
    part.put("#2563eb", to=(5, 5, n - 5, n - 5))
    return {"on": on, "off": off, "part": part}


def image_left(tv, event):
    """Tıklanan görsel öğesinin sol kenarı (piksel)."""
    x = event.x
    while x > 0:
        try:
            if "image" not in tv.identify_element(x - 1, event.y):
                break
        except tk.TclError:
            break
        x -= 1
    return x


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
ALL = "Tümü"
YOK = siniflandirma.YOK


def hexcolor(c):
    return "#" + c


class PageSwitcher(ttk.Frame):
    """Sol listeden seçilen sayfayı gösteren, ttk.Notebook ile aynı temel arayüze sahip kap."""

    def __init__(self, master, width=190):
        super().__init__(master)
        self.nav = ttk.Treeview(self, show="tree", selectmode="browse", style="Pages.Treeview")
        self.nav.column("#0", width=width, stretch=False)
        self.nav.tag_configure("warn", foreground="#b45309")
        self.nav.tag_configure("empty", foreground="#8a8a8a")
        self.nav.grid(row=0, column=0, sticky="ns", padx=(0, 6))
        self.rowconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self._pages = []
        self._current = None
        self.nav.bind("<<TreeviewSelect>>", self._on_nav)

    def add(self, page, text=""):
        self._pages.append(page)
        self.nav.insert("", "end", iid=str(page), text=text)
        if self._current is None:
            self.select(page)

    def tab(self, page, option=None, text=None, tag=None):
        iid = str(page)
        if option == "text":
            return self.nav.item(iid, "text")
        if text is not None:
            self.nav.item(iid, text=text)
        if tag is not None:
            self.nav.item(iid, tags=(tag,) if tag else ())

    def tabs(self):
        return [str(p) for p in self._pages]

    def forget(self, page):
        if page in self._pages:
            self._pages.remove(page)
            self.nav.delete(str(page))
            page.grid_forget()
        if self._current is page:
            self._current = None

    def select(self, page=None):
        if page is None:
            return str(self._current) if self._current is not None else ""
        if self._current is not None and self._current is not page:
            self._current.grid_remove()
        self._current = page
        page.grid(row=0, column=1, sticky="nsew")
        if self.nav.selection() != (str(page),):
            self.nav.selection_set(str(page))
        self.event_generate("<<NotebookTabChanged>>")

    def _on_nav(self, _e):
        sel = self.nav.selection()
        if sel:
            page = next((p for p in self._pages if str(p) == sel[0]), None)
            if page is not None and page is not self._current:
                self.select(page)


class BomTab(ttk.Frame):
    """Bir ürün ağacının sekmesi: Ürün Ağacı sayfası ve her sınıf için parça listesi sayfası."""
    HEADS = {"ad": ("Ürün Adı", 250), "miktar": ("Miktar", 65), "toplam": ("Toplam Miktar", 105),
             "birim": ("Birim", 55), "kategori": ("Kategori", 135), "detay": ("Plaka / Kesit", 125),
             "dosyalar": ("Dosyalar", 105), "montajlar": ("Üst Montaj", 140), "gerekce": ("Gerekçe", 240),
             "odoo": ("Ürün Kategorisi (Odoo)", 190), "atanacak": ("Atanacak Kategori", 170)}
    CENTER = {"miktar", "toplam", "birim"}
    TREE_COLS = ["ad", "miktar", "toplam", "birim", "kategori", "detay", "dosyalar", "gerekce"]
    LIST_COLS = ["ad", "toplam", "birim", "detay", "dosyalar", "montajlar", "gerekce"]
    YOK_COLS = ["atanacak", "ad", "toplam", "birim", "dosyalar", "montajlar", "odoo"]

    def __init__(self, app, nb, item):
        super().__init__(nb, padding=(6, 6))
        self.app, self.item = app, item
        self.thumbs = Thumbs(app.thumb_size)
        self.last_result = None
        self.pending = {}            # Kategori Yok sayfasında seçilen atamalar: pid -> sınıf
        self.pages = OrderedDict()   # sayfa adı -> Treeview
        self._editor = None
        self._comp = {}              # (pid, durum) -> işaret kutusu + görsel
        self._open = None            # Ürün Ağacı'nda açık satırlar (None: varsayılan)
        self.custom = item["src"]["kind"] == "custom"
        self._tree_filtered = False

        # --- üst satır
        top = ttk.Frame(self)
        top.pack(fill="x")
        self.title_var = tk.StringVar()
        ttk.Label(top, textvariable=self.title_var, font=("Segoe UI", 11, "bold")).pack(side="left")
        for text, cmd, tip in [("Sekmeyi Kapat", lambda: app.close_tab(self), TIPS["close_tab"]),
                               ("Odoo'da Aç", lambda: webbrowser.open(self.item["url"]), TIPS["odoo_tab"]),
                               ("Excel İndir", lambda: app.export_excel(self), TIPS["excel_tab"])]:
            b = ttk.Button(top, text=text, command=cmd)
            b.pack(side="right", padx=(6, 0))
            app.tip(b, tip)
            if text == "Odoo'da Aç" and not item["url"]:
                b.config(state="disabled")
        ab = ttk.Button(top, text="Uygula", width=7, command=self.apply_qty)
        ab.pack(side="right", padx=(0, 6))
        self.qty_var = tk.StringVar(value=core.fmt_qty(item["qty"]))
        qs = ttk.Spinbox(top, from_=1, to=10000, textvariable=self.qty_var, width=6)
        qs.pack(side="right", padx=4)
        qs.bind("<Return>", lambda e: self.apply_qty())
        ql = ttk.Label(top, text="Miktar:")
        ql.pack(side="right")
        for w in (qs, ql, ab):
            app.tip(w, TIPS["tab_qty"])

        if self.custom:
            self._make_custom_bar()
        self.stats_var = tk.StringVar()
        ttk.Label(self, textvariable=self.stats_var, foreground="#444", wraplength=1000,
                  justify="left").pack(anchor="w", pady=(2, 0))
        self.status_var = tk.StringVar()
        ttk.Label(self, textvariable=self.status_var, foreground="#15803d").pack(anchor="w")

        # --- filtreler (tüm sayfalarda geçerli)
        bar = ttk.Frame(self, padding=(0, 6, 0, 4))
        bar.pack(fill="x")

        def labeled(text, widget, tip):
            lab = ttk.Label(bar, text=text)
            lab.pack(side="left")
            widget.pack(side="left", padx=(4, 10))
            app.tip(lab, tip)
            app.tip(widget, tip)

        self.det_var = tk.StringVar(value=ALL)
        self.det_cb = ttk.Combobox(bar, textvariable=self.det_var, state="readonly", width=16)
        self.det_cb.bind("<<ComboboxSelected>>", lambda e: self.refill())
        labeled("Plaka / Kesit:", self.det_cb, TIPS["f_detail"])
        self.text_var = tk.StringVar()
        te = ttk.Entry(bar, textvariable=self.text_var, width=20)
        self.text_var.trace_add("write", lambda *a: self.refill())
        labeled("Parça adı / kod:", te, TIPS["f_text"])
        self.check_var = tk.BooleanVar(value=False)
        cc = ttk.Checkbutton(bar, text="⚠ Kontrol gereken", variable=self.check_var, command=self.refill)
        cc.pack(side="left", padx=(0, 8))
        app.tip(cc, TIPS["f_check"])
        self.missing_var = tk.BooleanVar(value=False)
        mc = ttk.Checkbutton(bar, text="Eksik PDF", variable=self.missing_var, command=self.refill)
        mc.pack(side="left")
        app.tip(mc, TIPS["f_missing"])
        ttk.Button(bar, text="Filtreyi Temizle", command=self.clear_filters).pack(side="left", padx=(10, 0))
        self.count_var = tk.StringVar()
        ttk.Label(bar, textvariable=self.count_var, foreground="#555").pack(side="right")

        # --- sayfalar
        ttk.Style(self).configure("Pages.Treeview", rowheight=26)
        self.inner = PageSwitcher(self)
        self.inner.pack(fill="both", expand=True)
        self.inner.bind("<<NotebookTabChanged>>", lambda e: self.update_count())
        app.tip(self.inner.nav, TIPS["pages"])

        self.set_analysis(item["analysis"])

    def _make_custom_bar(self):
        bar = ttk.Frame(self, padding=(0, 6, 0, 2))
        bar.pack(fill="x")
        lab = ttk.Label(bar, text="Kod / sipariş / bağlantı:")
        lab.pack(side="left")
        self.add_var = tk.StringVar()
        ent = ttk.Entry(bar, textvariable=self.add_var, width=30, font=("Segoe UI", 10))
        ent.pack(side="left", padx=(4, 10))
        ent.bind("<Return>", lambda e: self.add_entry())
        for w in (lab, ent):
            self.app.tip(w, TIPS["custom_code"])
        ql = ttk.Label(bar, text="Adet:")
        ql.pack(side="left")
        self.add_qty = tk.StringVar(value="1")
        qs = ttk.Spinbox(bar, from_=1, to=10000, textvariable=self.add_qty, width=6)
        qs.pack(side="left", padx=(4, 8))
        qs.bind("<Return>", lambda e: self.add_entry())
        for w in (ql, qs):
            self.app.tip(w, TIPS["custom_qty"])
        b = ttk.Button(bar, text="Ekle", command=self.add_entry)
        b.pack(side="left")
        self.app.tip(b, TIPS["custom_code"])
        self.name_var = tk.StringVar(value=self.item["label"])
        ne = ttk.Entry(bar, textvariable=self.name_var, width=22)
        ne.pack(side="right")
        ne.bind("<Return>", lambda e: self.rename())
        ne.bind("<FocusOut>", lambda e: self.rename())
        nl = ttk.Label(bar, text="Ad:")
        nl.pack(side="right", padx=(0, 4))
        for w in (nl, ne):
            self.app.tip(w, TIPS["custom_name"])
        ent.focus_set()

    # ---- özel montaj
    def add_entry(self):
        text = self.add_var.get().strip()
        if not text:
            return
        n = self.app.parse_qty(self.add_qty.get())
        if n is None:
            return
        self.app.add_to_custom(self, text, n)

    def entries(self):
        return [dict(e) for e in self.item["src"]["entries"]]

    def set_entry_qty(self, k, qty):
        entries = self.entries()
        if 0 <= k < len(entries) and entries[k]["qty"] != qty:
            entries[k]["qty"] = qty
            self.app.update_custom(self, entries, set(self.an.excluded))

    def remove_entries(self, ks):
        ks = sorted({k for k in ks if 0 <= k < len(self.item["src"]["entries"])})
        if not ks:
            return
        entries = [e for i, e in enumerate(self.entries()) if i not in ks]
        removed = {k + 1 for k in ks}
        excluded = set()
        for pos in self.an.excluded:
            top, _, rest = pos.partition(".")
            top = int(top)
            if top in removed:
                continue
            top -= sum(1 for r in removed if r < top)
            excluded.add(f"{top}.{rest}" if rest else str(top))
        self.app.update_custom(self, entries, excluded)

    def rename(self):
        name = core.safe_name(self.name_var.get().strip()) if self.name_var.get().strip() else ""
        if not name or name == self.item["label"]:
            self.name_var.set(self.item["label"])
            return
        if any(t is not self and t.item["label"] == name for t in self.app.tabs):
            messagebox.showwarning(APP_NAME, f"'{name}' adlı sekme zaten var.")
            self.name_var.set(self.item["label"])
            return
        self.item["label"] = self.item["src"]["label"] = self.an.label = name
        self.name_var.set(name)
        self.title_var.set(f"{name}  {self.an.title}")
        self.app.nb.tab(self, text=self.tab_text())

    def _top_index(self, tv, iid):
        """Ürün Ağacı'nda üst kalem satırı ise kalem sırası, değilse None."""
        i = getattr(tv, "row_of", {}).get(iid)
        if i is None:
            return None
        row = self.an.all_rows[i]
        return int(row["pos"]) - 1 if row["level"] == 0 else None

    def _open_qty_editor(self, tv, iid):
        self._close_editor()
        k = self._top_index(tv, iid)
        bbox = tv.bbox(iid, "miktar")
        if k is None or not bbox:
            return
        x, y, w, h = bbox
        var = tk.StringVar(value=core.fmt_qty(self.item["src"]["entries"][k]["qty"]))
        ed = ttk.Entry(tv, textvariable=var, justify="center")
        ed.place(x=x, y=y, width=w, height=h)
        ed.select_range(0, "end")
        self._editor = ed

        def done(_e=None):
            if self._editor is not ed:
                return
            q = self.app.parse_qty(var.get())
            self._close_editor()
            if q is not None:
                self.set_entry_qty(k, q)
        ed.bind("<Return>", done)
        ed.bind("<KP_Enter>", done)
        ed.bind("<FocusOut>", done)
        ed.bind("<Escape>", lambda e: self._close_editor())
        ed.focus_set()

    # ---- veri
    @property
    def an(self):
        return self.item["analysis"]

    def tab_text(self):
        mark = "  ✓" if self.last_result else ""
        if self.custom:
            return f"{self.item['label']}  ({len(self.item['src']['entries'])} kalem){mark}"
        return f"{self.item['label']}  x{core.fmt_qty(self.item['qty'])}{mark}"

    def set_analysis(self, an):
        self.item["analysis"] = an
        self.thumbs = Thumbs(self.app.thumb_size)
        self.pending = {k: v for k, v in self.pending.items() if an.cls.get(k, {}).get("kategori") == YOK}
        self.title_var.set(f"{an.label}  {an.title}")
        self._children = defaultdict(list)
        for i, r in enumerate(an.all_rows):
            if "." in r["pos"]:
                self._children[r["pos"].rsplit(".", 1)[0]].append(r["pos"])
        self._idx = {r["pos"]: i for i, r in enumerate(an.all_rows)}
        self.update_stats()
        self.missing = set(an.missing_pdf_pids(selected_only=False))
        self.detail = {}
        for pid in an.full_agg:
            plate, sec = an.plate(pid), an.section(pid)
            if plate:
                self.detail[pid] = plate[2]
            elif sec:
                self.detail[pid] = sec["kesit"] + (f" L{core.fmt_qty(sec['boy'])}" if sec["boy"] else "")
            elif an.cls[pid]["kategori"] == siniflandirma.SAC:
                self.detail[pid] = "Belirsiz"
            else:
                self.detail[pid] = ""
        dets = [ALL] + sorted({d.split(" L")[0] for d in self.detail.values() if d})
        self.det_cb.config(values=dets)
        if self.det_var.get() not in dets:
            self.det_var.set(ALL)
        self.build_pages()

    def update_stats(self):
        an = self.an
        stats = an.category_stats()
        parts = [f"{c}: {v['cesit']}" + (f" (⚠{v['kontrol']})" if v["kontrol"] else "") for c, v in stats.items()]
        miss = len(an.missing_pdf_pids())
        excl = len(an.all_rows) - len(an.rows)
        self.stats_var.set("   ·   ".join(parts) + (f"   ·   Eksik PDF: {miss}" if miss else "")
                           + (f"   ·   Hariç tutulan satır: {excl}" if excl else ""))

    def leaves_in(self, cat):
        return [p for p in self.an.leaf_pids() if self.an.cls[p]["kategori"] == cat]

    def build_pages(self):
        current = self.current_page_name()
        for tv in self.pages.values():
            self.inner.forget(tv.page)
            tv.page.destroy()
        self.pages.clear()
        self._close_editor()
        order = self.an.classifier.order
        main = set(siniflandirma.MAIN_CATEGORIES) | {YOK}
        self.pages["Ürün Ağacı"] = self._make_page("Ürün Ağacı", self.TREE_COLS)
        for cat in order:
            if cat in main or self.leaves_in(cat):
                cols = self.YOK_COLS if cat == YOK else self.LIST_COLS
                self.pages[cat] = self._make_page(cat, cols)
        self.refill()
        if current in self.pages:
            self.inner.select(self.pages[current].page)

    def _page_label(self, name):
        if name == "Ürün Ağacı":
            return name
        return f"{name} ({len(self.leaves_in(name))})"

    def _page_tag(self, name):
        if name == "Ürün Ağacı":
            return ""
        n = len(self.leaves_in(name))
        if name == YOK and n:
            return "warn"
        return "" if n else "empty"

    def _make_page(self, name, cols):
        page = ttk.Frame(self.inner)
        if name == YOK:
            self._make_assign_bar(page)
        elif name == "Ürün Ağacı":
            self._make_tree_bar(page)
        frame = ttk.Frame(page)
        frame.pack(fill="both", expand=True)
        tv = ttk.Treeview(frame, columns=cols, style="Thumb.Treeview", show=("tree", "headings"),
                          selectmode="extended" if name == YOK else "browse")
        tv.heading("#0", text="İç Referans")
        tv.column("#0", width=220 if name == "Ürün Ağacı" else 170, stretch=False)
        for c in cols:
            tv.heading(c, text=self.HEADS[c][0], command=lambda c=c, t=tv: self.sort(t, c))
            tv.column(c, width=self.HEADS[c][1], stretch=c in ("ad", "gerekce", "odoo"),
                      anchor="center" if c in self.CENTER else "w")
        bold = tkfont.nametofont("TkDefaultFont").copy()
        bold.configure(weight="bold")
        tv._bold = bold
        for lvl, color in enumerate(core.ASM_LEVEL_COLORS):
            tv.tag_configure(f"asm{lvl}", background=hexcolor(color), font=bold)
        tv.tag_configure("part", background=hexcolor(core.PART_COLOR))
        tv.tag_configure("dim", foreground="#8a8a8a")
        tv.tag_configure("assigned", background="#D9EAD3")
        tv.tag_configure("excl", foreground="#9ca3af", background="#f3f4f6")
        ys = ttk.Scrollbar(frame, orient="vertical", command=tv.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=tv.xview)
        tv.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tv.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        tv.bind("<Double-1>", lambda e, t=tv: self.on_double(t, e))
        tv.bind("<Button-1>", lambda e, t=tv: self.click(t, e), add="+")
        tv.bind("<Button-3>", lambda e, t=tv: self.menu(t, e))
        if name == "Ürün Ağacı" and self.custom:
            tv.bind("<Delete>", lambda e, t=tv: self.remove_entries(
                [k for k in (self._top_index(t, i) for i in t.selection()) if k is not None]))
        if name == "Ürün Ağacı":
            tv.bind("<space>", lambda e, t=tv: (self.toggle_rows([t.row_of[i] for i in t.selection()
                                                                  if i in t.row_of]), "break")[1])
        tv.bind("<MouseWheel>", lambda e: self._close_editor(), add="+")
        bind_zoom(tv, self.app)
        self.app.tip(tv, (TIPS["tree"] + ("\n" + TIPS["custom_tree"] if self.custom else "")) if name == "Ürün Ağacı" else
                     (TIPS["yok_table"] if name == YOK else TIPS["cat_table"]))
        tv.pid_of = {}
        tv.page_name = name
        tv.page = page
        self.inner.add(page, text=self._page_label(name))
        self.inner.tab(page, tag=self._page_tag(name))
        return tv

    def _make_tree_bar(self, page):
        bar = ttk.Frame(page, padding=(4, 6, 4, 6))
        bar.pack(fill="x")
        for text, cmd, tip in [("Tümünü Aç", lambda: self.expand_all(True), "tree_open"),
                               ("Tümünü Kapat", lambda: self.expand_all(False), "tree_open"),
                               ("Tümünü İşaretle", lambda: self.check_all(True), "tree_check"),
                               ("İşaretleri Kaldır", lambda: self.check_all(False), "tree_check")]:
            b = ttk.Button(bar, text=text, command=cmd)
            b.pack(side="left", padx=(0, 6))
            self.app.tip(b, TIPS[tip])
        self.sel_var = tk.StringVar()
        ttk.Label(bar, textvariable=self.sel_var, foreground="#1d4ed8").pack(side="left", padx=8)

    def _make_assign_bar(self, page):
        bar = ttk.Frame(page, padding=(4, 6, 4, 6))
        bar.pack(fill="x")
        lab = ttk.Label(bar, text="Seçilenlere ata:")
        lab.pack(side="left")
        self.assign_var = tk.StringVar()
        cb = ttk.Combobox(bar, textvariable=self.assign_var, state="readonly", width=22,
                          values=self.an.classifier.assignable)
        cb.pack(side="left", padx=4)
        b1 = ttk.Button(bar, text="Ata", command=self.assign_selected)
        b1.pack(side="left")
        b2 = ttk.Button(bar, text="Atamayı Temizle", command=self.clear_pending)
        b2.pack(side="left", padx=6)
        self.confirm_btn = ttk.Button(bar, text="Onayla", command=self.confirm)
        self.confirm_btn.pack(side="left", padx=(12, 0))
        self.pending_var = tk.StringVar()
        ttk.Label(bar, textvariable=self.pending_var, foreground="#15803d").pack(side="left", padx=8)
        for w in (lab, cb, b1):
            self.app.tip(w, TIPS["assign"])
        self.app.tip(b2, TIPS["assign_clear"])
        self.app.tip(self.confirm_btn, TIPS["assign_confirm"])

    def current_page_name(self):
        sel = self.inner.select() if self.pages else ""
        for name, tv in self.pages.items():
            if str(tv.page) == sel:
                return name
        return None

    def current_tv(self):
        return self.pages.get(self.current_page_name())

    def clear_filters(self):
        self.det_var.set(ALL)
        self.check_var.set(False)
        self.missing_var.set(False)
        self.text_var.set("")

    def apply_qty(self):
        q = self.app.parse_qty(self.qty_var.get())
        if q is None or q == self.item["qty"]:
            return
        self.app.reanalyze(self, q)

    # ---- filtre
    def filters_active(self):
        return (self.det_var.get() != ALL or self.missing_var.get() or self.check_var.get()
                or bool(self.text_var.get().strip()))

    def match(self, pid):
        c = self.an.cls[pid]
        if self.check_var.get() and not c["kontrol"]:
            return False
        det = self.det_var.get()
        if det != ALL and self.detail.get(pid, "").split(" L")[0] != det:
            return False
        if self.missing_var.get() and pid not in self.missing:
            return False
        q = siniflandirma.norm(self.text_var.get().strip())
        if q:
            r = self.an.info(pid)
            hay = siniflandirma.norm(" ".join([r["code"], r["name"], self.detail.get(pid, ""), c["neden"],
                                               r["categ"]]))
            if q not in hay:
                return False
        return True

    # ---- satırlar
    def _files_text(self, pid):
        fn = self.an.file_names(pid)
        return " ".join(f"{f}✓" for f in core.FOLDERS if fn.get(f))

    def _value(self, col, pid, qty, total, parents):
        r, c = self.an.info(pid), self.an.cls[pid]
        return {"ad": r["name"], "miktar": core.fmt_qty(qty), "toplam": core.fmt_qty(total), "birim": r["uom"],
                "kategori": c["kategori"], "detay": self.detail.get(pid, ""), "dosyalar": self._files_text(pid),
                "montajlar": ", ".join(parents), "odoo": r["categ"],
                "gerekce": ("⚠ " if c["kontrol"] else "") + f"{c['kaynak']}: {c['neden']}",
                "atanacak": self.pending.get(pid, "")}[col]

    def _row(self, tv, pid, qty, total, parents):
        return [self._value(c, pid, qty, total, parents) for c in tv["columns"]]

    def _tags(self, pid, level, is_leaf, dim=False):
        tags = ["part" if is_leaf else f"asm{min(level, len(core.ASM_LEVEL_COLORS) - 1)}"]
        if pid in self.pending:
            tags = ["assigned"]
        if dim:
            tags.append("dim")
        return tags

    def _image(self, pid):
        return self.thumbs.get(pid, self.an.images.get(pid)) or ""

    def _state(self, pos, partial):
        if self.an.is_excluded(pos):
            return "off"
        return "part" if pos in partial else "on"

    def _partial(self):
        out = set()
        for e in self.an.excluded:
            parts = e.split(".")
            out.update(".".join(parts[:k]) for k in range(1, len(parts)))
        return out

    def _tree_image(self, pid, state):
        key = (pid, state)
        if key not in self._comp:
            chk = self.app.check_icons[state]
            thumb = self._image(pid)
            if not thumb:
                self._comp[key] = chk
            else:
                w, h = CHECK_W + 4 + thumb.width(), max(CHECK_W, thumb.height())
                img = tk.PhotoImage(width=w, height=h)
                img.tk.call(img, "copy", chk, "-to", 0, (h - CHECK_W) // 2)
                img.tk.call(img, "copy", thumb, "-to", CHECK_W + 4, (h - thumb.height()) // 2)
                self._comp[key] = img
        return self._comp[key]

    def refill(self, lists_only=False):
        self._close_editor()
        tree = self.pages.get("Ürün Ağacı")
        if tree is not None and not lists_only and not self._tree_filtered and tree.get_children():
            self._open = {i for i in tree.pid_of if tree.item(i, "open")}
        for name, tv in self.pages.items():
            if lists_only and name == "Ürün Ağacı":
                continue
            tv.delete(*tv.get_children())
            tv.pid_of = {}
            tv.count = (0, 0.0)
            if name == "Ürün Ağacı":
                self.fill_tree(tv)
            else:
                self.fill_list(tv, name)
            self.inner.tab(tv.page, text=self._page_label(name), tag=self._page_tag(name))
        self.update_pending()
        self.update_checks()
        self.update_count()

    def update_count(self):
        tv = self.current_tv()
        if tv is not None and hasattr(tv, "count"):
            n, total = tv.count
            self.count_var.set(f"{n} parça, toplam {core.fmt_qty(total)}")

    def fill_tree(self, tv):
        rows = self.an.all_rows
        active = self.filters_active()
        self._tree_filtered = active
        tv.row_of = {}
        partial = self._partial()
        if self._open is None:      # varsayılan: kapalı; tek kök montaj açık
            self._open = {"r0"} if self.an.kind == "product" and rows else set()
        show = set(range(len(rows))) if not active else set()
        hit = set()
        if active:
            stack = {}
            for i, row in enumerate(rows):
                stack[row["level"]] = i
                if self.match(row["pid"]):
                    hit.add(i)
                    show.update(stack[lv] for lv in range(row["level"] + 1))
        parents, n, total = {}, 0, 0.0
        for i, row in enumerate(rows):
            if i not in show:
                continue
            iid = f"r{i}"
            state = self._state(row["pos"], partial)
            tags = self._tags(row["pid"], row["level"], row["is_leaf"], active and i not in hit)
            if state == "off":
                tags.append("excl")
            text = " " + (row["code"] or row["name"])
            if self.custom and row["level"] == 0 and row["parent"]:
                text += f"   ({row['parent']})"
            tv.insert(parents.get(row["level"] - 1, ""), "end", iid=iid, text=text,
                      values=self._row(tv, row["pid"], row["qty"], row["total"], []),
                      tags=tags, open=active or iid in self._open, image=self._tree_image(row["pid"], state))
            tv.pid_of[iid] = row["pid"]
            tv.row_of[iid] = i
            parents[row["level"]] = iid
            if row["is_leaf"] and (not active or i in hit) and state != "off":
                n += 1
                total += row["total"]
        tv.count = (n, total)

    def fill_list(self, tv, cat):
        n, total = 0, 0.0
        for pid in self.leaves_in(cat):
            if not self.match(pid):
                continue
            a = self.an.agg[pid]
            r = a["r"]
            iid = f"p{pid}"
            img = self._image(pid)
            tv.insert("", "end", iid=iid, text=" " + (r["code"] or r["name"]),
                      values=self._row(tv, pid, a["total"], a["total"], a["parents"]),
                      tags=self._tags(pid, r["level"], True), **({"image": img} if img else {}))
            tv.pid_of[iid] = pid
            n += 1
            total += a["total"]
        tv.count = (n, total)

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
            for idx, iid in enumerate(sorted(tv.get_children(parent), key=key, reverse=rev)):
                tv.move(iid, parent, idx)

    def set_thumb_size(self, size):
        self.thumbs = Thumbs(size)
        self._comp = {}
        for name, tv in self.pages.items():
            if name == "Ürün Ağacı":
                self.update_checks()
                continue
            for iid, pid in tv.pid_of.items():
                tv.item(iid, image=self._image(pid))

    def set_images(self, images):
        self.an.images = images
        self.set_thumb_size(self.app.thumb_size)

    # ---- dışa aktarma seçimi
    def _set_checked(self, excluded, pos, on):
        desc = pos + "."
        excluded = {e for e in excluded if e != pos and not e.startswith(desc)}
        if not on:
            excluded.add(pos)
            return excluded
        parts = pos.split(".")
        for k in range(1, len(parts)):          # hariç tutulan üst satırlar açılır, kardeşleri hariç kalır
            anc, nxt = ".".join(parts[:k]), ".".join(parts[:k + 1])
            if anc in excluded:
                excluded.discard(anc)
                excluded.update(c for c in self._children.get(anc, []) if c != nxt)
        return excluded

    def set_rows(self, indices, on):
        if not indices:
            return
        excluded = set(self.an.excluded)
        for i in indices:
            excluded = self._set_checked(excluded, self.an.all_rows[i]["pos"], on)
        self.apply_selection(excluded)

    def toggle_rows(self, indices):
        if indices:
            first = self.an.all_rows[indices[0]]["pos"]
            self.set_rows(indices, self.an.is_excluded(first))

    def check_all(self, on):
        self.apply_selection(set() if on else {r["pos"] for r in self.an.all_rows if r["level"] == 0})

    def apply_selection(self, excluded):
        self.an.set_excluded(excluded)
        self.update_checks()
        self.update_stats()
        self.refill(lists_only=True)
        self.app.nb.tab(self, text=self.tab_text())

    def update_checks(self):
        tv = self.pages.get("Ürün Ağacı")
        if tv is None:
            return
        partial = self._partial()
        rows = self.an.all_rows
        n, total = 0, 0.0
        for iid, i in tv.row_of.items():
            row = rows[i]
            state = self._state(row["pos"], partial)
            tags = [t for t in tv.item(iid, "tags") if t != "excl"]
            if state == "off":
                tags.append("excl")
            tv.item(iid, image=self._tree_image(row["pid"], state), tags=tags)
            if row["is_leaf"] and state != "off" and "dim" not in tags:
                n += 1
                total += row["total"]
        tv.count = (n, total)
        self.update_count()
        excl = len(rows) - len(self.an.rows)
        if hasattr(self, "sel_var"):
            self.sel_var.set(f"{len(rows) - excl} / {len(rows)} satır işaretli" if excl else "Tüm satırlar işaretli")

    def expand_all(self, opened):
        tv = self.pages.get("Ürün Ağacı")
        if tv is None:
            return
        for iid in tv.pid_of:
            if tv.get_children(iid):
                tv.item(iid, open=opened)

    # ---- kategori atama
    def update_pending(self):
        if hasattr(self, "pending_var"):
            n = len(self.pending)
            self.pending_var.set(f"{n} parça atanmayı bekliyor" if n else "")

    def set_pending(self, pids, cat):
        for pid in pids:
            if cat:
                self.pending[pid] = cat
            else:
                self.pending.pop(pid, None)
        tv = self.pages.get(YOK)
        if tv is not None:
            for iid, pid in tv.pid_of.items():
                if pid in pids:
                    tv.set(iid, "atanacak", self.pending.get(pid, ""))
                    tv.item(iid, tags=self._tags(pid, 0, True))
        self.update_pending()

    def assign_selected(self):
        tv = self.pages.get(YOK)
        cat = self.assign_var.get()
        if tv is None or not cat:
            return
        pids = [tv.pid_of[i] for i in tv.selection() if i in tv.pid_of]
        if not pids:
            messagebox.showinfo(APP_NAME, "Kategori Yok listesinden parça seçin (Ctrl / Shift ile çoklu seçim).")
            return
        self.set_pending(pids, cat)

    def clear_pending(self):
        tv = self.pages.get(YOK)
        sel = [tv.pid_of[i] for i in tv.selection() if i in tv.pid_of] if tv else []
        self.set_pending(sel or list(self.pending), "")

    def confirm(self):
        if not self.pending:
            messagebox.showinfo(APP_NAME, "Atanacak kategori seçilmedi.")
            return
        self.app.assign_categories(self, dict(self.pending))
        self.pending.clear()

    def _close_editor(self):
        if self._editor is not None:
            self._editor.destroy()
            self._editor = None

    def _open_editor(self, tv, iid, post=True):
        self._close_editor()
        bbox = tv.bbox(iid, "atanacak")
        if not bbox:
            return
        x, y, w, h = bbox
        var = tk.StringVar(value=self.pending.get(tv.pid_of[iid], ""))
        cb = ttk.Combobox(tv, textvariable=var, state="readonly", values=[""] + self.an.classifier.assignable)
        cb.place(x=x, y=y, width=w, height=h)
        self._editor = cb

        def done(_e=None):
            pid = tv.pid_of.get(iid)
            if pid is not None:
                targets = [tv.pid_of[i] for i in tv.selection() if i in tv.pid_of]
                self.set_pending(targets if pid in targets else [pid], var.get())
            self._close_editor()
        cb.bind("<<ComboboxSelected>>", done)
        cb.bind("<Escape>", lambda e: self._close_editor())
        cb.bind("<FocusOut>", lambda e: self.after(150, self._close_editor))
        cb.focus_set()
        if post:
            cb.after(30, lambda: cb.winfo_exists() and cb.event_generate("<Down>"))

    # ---- eylemler
    def click(self, tv, event):
        self._close_editor()
        iid = tv.identify_row(event.y)
        if not iid or iid not in tv.pid_of:
            return
        if on_image(tv, event):
            if tv.page_name == "Ürün Ağacı" and event.x - image_left(tv, event) <= CHECK_W + 2:
                self.toggle_rows([tv.row_of[iid]])
                return "break"
            if self.an.images.get(tv.pid_of[iid]):
                self.show_image(tv.pid_of[iid])
            return
        if tv.page_name == YOK and tv.identify_column(event.x) == f"#{list(tv['columns']).index('atanacak') + 1}":
            self.after(10, lambda: self._open_editor(tv, iid))
        elif (self.custom and tv.page_name == "Ürün Ağacı" and self._top_index(tv, iid) is not None
              and tv.identify_column(event.x) == f"#{list(tv['columns']).index('miktar') + 1}"):
            self.after(10, lambda: self._open_qty_editor(tv, iid))

    def on_double(self, tv, event):
        iid = tv.identify_row(event.y)
        if tv.page_name == "Ürün Ağacı" and on_image(tv, event):
            return "break"
        if (self.custom and tv.page_name == "Ürün Ağacı"
                and tv.identify_column(event.x) == f"#{list(tv['columns']).index('miktar') + 1}"):
            return "break"
        if tv.page_name == YOK and tv.identify_column(event.x) == f"#{list(tv['columns']).index('atanacak') + 1}":
            return
        self.open_item(tv, iid)

    def show_image(self, pid):
        r = self.an.info(pid)
        ImageViewer(self.app, pid, f"{r['code']}  {r['name']}", self.an.images.get(pid))

    def open_item(self, tv, iid):
        pid = tv.pid_of.get(iid)
        if pid:
            webbrowser.open(self.an.link(pid))

    def menu(self, tv, event):
        iid = tv.identify_row(event.y)
        if not iid:
            return
        if iid not in tv.selection():
            tv.selection_set(iid)
        pid = tv.pid_of.get(iid)
        r, c = self.an.info(pid), self.an.cls[pid]
        m = tk.Menu(self, tearoff=0)
        if tv.page_name == "Ürün Ağacı":
            idx = [tv.row_of[i] for i in tv.selection() if i in tv.row_of]
            m.add_command(label="İşaretle", command=lambda: self.set_rows(idx, True))
            m.add_command(label="İşareti Kaldır", command=lambda: self.set_rows(idx, False))
            tops = [k for k in (self._top_index(tv, i) for i in tv.selection()) if k is not None]
            if self.custom and tops:
                m.add_command(label="Adet Değiştir", command=lambda: self._open_qty_editor(tv, iid))
                m.add_command(label="Montajdan Çıkar", command=lambda: self.remove_entries(tops))
            m.add_separator()
        m.add_command(label="Odoo'da Aç", command=lambda: self.open_item(tv, iid))
        if self.an.images.get(pid):
            m.add_command(label="Görseli Büyüt", command=lambda: self.show_image(pid))
        if not r["is_leaf"] and pid != self.an.pid and r["code"]:
            m.add_command(label="Yeni Sekmede Aç", command=lambda: self.app.fetch(r["code"], self.item["qty"]))
        if r["is_leaf"]:
            sub = tk.Menu(m, tearoff=0)
            targets = [tv.pid_of[i] for i in tv.selection() if i in tv.pid_of and self.an.info(tv.pid_of[i])["is_leaf"]]
            for cat in self.an.classifier.assignable:
                if tv.page_name == YOK:
                    sub.add_command(label=cat, command=lambda cat=cat: self.set_pending(targets, cat))
                else:
                    sub.add_command(label=cat, command=lambda cat=cat: self.app.assign_categories(
                        self, {p: cat for p in targets}))
            m.add_cascade(label="Kategori Ata", menu=sub)
            if c["kaynak"] == siniflandirma.KAYNAK_MANUEL:
                m.add_command(label="Manuel Atamayı Kaldır",
                              command=lambda: self.app.assign_categories(self, {p: None for p in targets}))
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
        self.check_icons = make_check_icons()
        self.thumb_size = int(self.cfg.get("thumb_size") or 32)
        self.large_images = {}
        self.assignments = load_assignments()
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
        self.hint(g, "Montajın iç referansını, sipariş numarasını veya Odoo bağlantısını yazıp Getir'e basın.",
                  row=0)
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
        self.nb.bind("<Button-1>", self.tab_click, add="+")
        self.nb.bind("<<NotebookTabChanged>>", self.tab_changed, add="+")
        self.custom_no = 0
        self.empty = None
        self.plus = ttk.Frame(self.nb)
        self.nb.add(self.plus, text="  ＋ Montaj Oluştur  ")
        self.show_empty()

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

    # ------------------------------------------------------------------ kategori atama
    def assignment_key(self):
        url = re.sub(r"^https?://", "", (self.cfg.get("url") or "").strip().lower()).split("/")[0]
        db = self.odoo.db if self.odoo is not None else (self.cfg.get("db") or "")
        return f"{url}|{db}"

    def overrides(self):
        return dict(self.assignments.get(self.assignment_key(), {}))

    def make_classifier(self):
        return load_classifier(self.overrides())

    def assign_categories(self, tab, mapping):
        """mapping: pid -> kategori (None: manuel atamayı kaldır). Tüm sekmeler yeniden sınıflandırılır."""
        store = self.assignments.setdefault(self.assignment_key(), {})
        moved = []
        for pid, cat in mapping.items():
            code = tab.an.info(pid)["code"]
            if not code:
                continue
            if cat:
                store[code] = cat
                moved.append(f"{code} → {cat}")
            else:
                store.pop(code, None)
                moved.append(f"{code}: manuel atama kaldırıldı")
        try:
            save_assignments(self.assignments)
        except OSError as e:
            messagebox.showerror(APP_NAME, f"Atamalar kaydedilemedi: {e}")
        c = self.make_classifier()
        for t in self.tabs:
            t.an.classifier = c
            t.an.classify_all()
            t.last_result = None
            t.set_analysis(t.an)
            self.nb.tab(t, text=t.tab_text())
        for m in moved:
            self.log(m)
        self.status.set(f"{len(moved)} parçanın kategorisi güncellendi.")

    def export_excel(self, tab):
        base = self.dir_var.get().strip()
        if not base:
            messagebox.showwarning(APP_NAME, "Kayıt konumu boş.")
            return
        it = tab.item
        images = self.opt("images")

        def work(put):
            res = core.run_export(self.odoo, it["pid"], it["label"], os.path.join(base, it["label"]), {"BOM"},
                                  it["qty"], forced_bom=it["bom"], log=lambda m: put(("log", m)),
                                  analysis=it["analysis"], images=images, image_cache=image_cache_dir(),
                                  classifier=self.make_classifier(), source=it["src"])
            put(("excel_done", (tab, res["xlsx"])))
        self.run_bg(work, f"{it['label']} Excel hazırlanıyor...")

    def on_excel_done(self, tab, path):
        self.status.set(f"Excel: {path}")
        if tab in self.tabs:
            tab.status_var.set(f"Excel oluşturuldu: {path}")
        self.last_outdir = os.path.dirname(path)
        self.open_btn.config(state="normal")
        if messagebox.askyesno(APP_NAME, f"Excel oluşturuldu.\n\n{path}\n\nAçılsın mı?"):
            open_path(path)

    def on_rules_saved(self):
        self.log("Sınıf kuralları kaydedildi.")
        if self.tabs:
            c = self.make_classifier()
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
    def _analyze(self, put, src, qty, excluded=(), explorer=None):
        extra = self.cfg.get("extra_field", "").strip()
        return core.analyze(self.odoo, src["pid"], src["label"], qty, extra_fields=[extra] if extra else [],
                            forced_bom=src["bom"], classifier=self.make_classifier(), images=self.opt("images"),
                            image_cache=image_cache_dir(), log=lambda m: put(("log", m)),
                            should_stop=self.stop_flag.is_set, source=src, excluded=excluded,
                            explorer=explorer)

    def fetch(self, text=None, qty=None):
        text = (text if text is not None else self.input_var.get()).strip()
        if not text:
            messagebox.showwarning(APP_NAME, "İç referans, sipariş numarası veya bağlantı girilmedi.")
            return
        qty = qty if qty is not None else self.parse_qty(self.qty_var.get())
        if qty is None:
            return

        def work(put):
            src = core.resolve_source(self.odoo, text)
            key = (src["kind"], src["pid"], (src["bom"] or {}).get("id"), src.get("order_id"))
            for t in self.tabs:
                if t.item["key"] == key and t.item["qty"] == qty:
                    put(("select_tab", t))
                    return
            an = self._analyze(put, src, qty)
            put(("fetched", dict(pid=src["pid"], label=src["label"], bom=src["bom"], warn=src["warn"],
                                 name=src["title"], qty=qty, url=src["url"], analysis=an, src=src, key=key)))
        self.run_bg(work, f"'{text}' okunuyor...")

    def on_fetched(self, item):
        tab = BomTab(self, self.nb, item)
        self.add_tab(tab)
        self.input_var.set("")
        an = item["analysis"]
        n = sum(v["kontrol"] for v in an.category_stats().values())
        msg = f"{item['label']}: {len(an.leaf_pids())} parça" + (f", ⚠ {n}" if n else "")
        self.log("Açıldı: " + msg + (f"   UYARI: {item['warn']}" if item["warn"] else ""))
        self.status.set(msg)

    def reanalyze(self, tab, qty):
        it = tab.item

        def work(put):
            ex = it["analysis"].ex if it["analysis"].ex.o is not None else None
            put(("reanalyzed", (tab, qty, self._analyze(put, it["src"], qty, it["analysis"].excluded, ex))))
        self.run_bg(work, f"{it['label']} yeniden hesaplanıyor...")

    def on_images_toggled(self):
        if not self.opt("images") or not self.tabs:
            return
        todo = [t for t in self.tabs if not t.an.images]
        if not todo:
            return

        def work(put):
            for t in todo:
                imgs = gorsel.fetch_images(self.odoo, list(t.an.full_agg), image_cache_dir(),
                                           log=lambda m: put(("log", m)), should_stop=self.stop_flag.is_set)
                put(("images", (t, imgs)))
        self.run_bg(work, "Görseller yükleniyor...")

    def close_tab(self, tab):
        if tab in self.tabs:
            i = self.tabs.index(tab)
            self.tabs.remove(tab)
            if self.tabs and str(tab) == self.nb.select():
                self.nb.select(self.tabs[min(i, len(self.tabs) - 1)])
            elif not self.tabs:
                self.show_empty()
            self.nb.forget(tab)
            tab.destroy()

    def show_empty(self):
        if self.empty is not None:
            return
        self.empty = ttk.Frame(self.nb, padding=30)
        ttk.Label(self.empty, text="Soldaki kutuya montajın iç referansını veya sipariş numarasını yazıp "
                                   "Getir'e basın.\nHer montaj ayrı sekmede açılır.\n\n"
                                   "Birden fazla ürün, montaj ve siparişi tek listede toplamak için "
                                   "'＋ Montaj Oluştur' sekmesine tıklayın.", foreground="#666",
                  font=("Segoe UI", 11), justify="left").pack(anchor="nw")
        self.nb.insert(self.plus, self.empty, text="  Başlangıç  ")
        self.nb.select(self.empty)

    def add_tab(self, tab):
        if self.empty is not None:
            self.nb.forget(self.empty)
            self.empty.destroy()
            self.empty = None
        self.tabs.append(tab)
        self.nb.insert(self.plus, tab, text=tab.tab_text())
        self.nb.select(tab)

    def tab_click(self, event):
        try:
            idx = self.nb.index(f"@{event.x},{event.y}")
        except tk.TclError:
            return None
        if self.nb.tabs()[idx] == str(self.plus):
            self.create_custom()
            return "break"
        return None

    def tab_changed(self, _e=None):
        if self.nb.select() == str(self.plus):      # klavye ile seçildiyse geri dön
            target = self.empty if self.empty is not None else (self.tabs[-1] if self.tabs else None)
            if target is not None:
                self.nb.select(target)

    # ------------------------------------------------------------------ özel montaj
    def create_custom(self):
        self.custom_no += 1
        names = {t.item["label"] for t in self.tabs}
        while f"Yeni Montaj {self.custom_no}" in names:
            self.custom_no += 1
        label = f"Yeni Montaj {self.custom_no}"
        src = core.custom_source(label, [], "0 kalem")
        an = core.analyze(None, None, label, 1.0, source=src, classifier=self.make_classifier(), log=lambda m: None)
        item = dict(pid=None, label=label, bom=None, warn=None, name=src["title"], qty=1.0, url="",
                    analysis=an, src=src, key=("custom", self.custom_no))
        tab = BomTab(self, self.nb, item)
        self.add_tab(tab)
        tab.status_var.set("Kod, sipariş numarası veya bağlantı yazıp Ekle'ye basın.")

    def _custom_analyze(self, put, tab, entries, excluded):
        src = core.custom_source(tab.item["label"], entries, f"{len(entries)} kalem")
        ex = tab.an.ex if tab.an.ex.o is not None else None
        return src, self._analyze(put, src, tab.item["qty"], excluded, explorer=ex)

    def add_to_custom(self, tab, text, n):
        def work(put):
            new, src = core.expand_entries(self.odoo, text, n)
            entries = core.merge_entries(tab.item["src"]["entries"], new)
            nsrc, an = self._custom_analyze(put, tab, entries, set(tab.an.excluded))
            what = f"{src['label']} siparişi ({len(new)} satır)" if src["kind"] == "order" else src["label"]
            put(("custom_done", (tab, nsrc, an, f"Eklendi: {what} x{core.fmt_qty(n)}", True)))
        self.run_bg(work, f"'{text}' ekleniyor...")

    def update_custom(self, tab, entries, excluded):
        def work(put):
            nsrc, an = self._custom_analyze(put, tab, entries, excluded)
            put(("custom_done", (tab, nsrc, an, f"{len(entries)} kalem", False)))
        self.run_bg(work, f"{tab.item['label']} güncelleniyor...")

    def on_custom_done(self, tab, src, an, msg, added):
        if tab not in self.tabs:
            return
        tab.item["src"] = src
        tab.item["name"] = src["title"]
        tab.last_result = None
        tab.set_analysis(an)
        tab.status_var.set(msg)
        self.nb.tab(tab, text=tab.tab_text())
        if added:
            tab.add_var.set("")
            tab.add_qty.set("1")
        self.status.set("Hazır.")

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
        if tab.item["url"]:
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
            classifier = self.make_classifier()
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
                        dxf_by_plate=opts["dxf_by_plate"], source=it["src"])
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
                elif kind == "excel_done":
                    self.on_excel_done(*data)
                elif kind == "custom_done":
                    self.on_custom_done(*data)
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
