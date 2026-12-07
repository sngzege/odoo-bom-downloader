# -*- coding: utf-8 -*-
"""
Excel raporları (openpyxl).

  write_bom_excel()       tek BOM:  Özet, BOM Listesi (hiyerarşik), kategori sayfaları,
                          Kontrol Edilecekler, Eksik Dosya
  write_combined_excel()  birden çok BOM: Özet, kategori sayfaları (projeler toplanmış),
                          Kontrol Edilecekler
"""
import io
from collections import OrderedDict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import gorsel
from odoo_bom_export import FOLDERS, ExportError, __version__, fmt_qty

try:
    from openpyxl.drawing.image import Image as XLImage
except ImportError:  # noqa
    XLImage = None

HDR_FONT = Font(bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
ASM_FILL = PatternFill("solid", fgColor="DDEBF7")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
CHECK_FILL = PatternFill("solid", fgColor="FFE699")
LINK_FONT = Font(color="0563C1", underline="single")
LINK_FONT_BOLD = Font(color="0563C1", underline="single", bold=True)
IMG_PX = 32
ROW_H_IMG = 27          # punto (~36 px)


# --------------------------------------------------------------------------- #
#  Ortak parça kaydı
# --------------------------------------------------------------------------- #
def build_parts(an, files=None, meta=None, downloaded=()):
    """Analizdeki her benzersiz ürün için Excel'e yazılacak bilgiler. pid -> dict"""
    meta = meta or {}
    parts = OrderedDict()
    for pid, a in an.agg.items():
        r = a["r"]
        fn = {}
        odoo_names = an.file_names(pid)
        for f in FOLDERS:
            if files is not None and f in downloaded:
                fn[f] = list(files.get(pid, {}).get(f, []))
            else:
                fn[f] = [x or "(adsız)" for x in odoo_names.get(f, [])]
        names = [x for f in FOLDERS for x in fn[f]]
        warns = sorted({meta[x]["warn"] for x in names if meta.get(x, {}).get("warn")})
        if len(fn["DXF"]) > 1:
            warns.append(f"{len(fn['DXF'])} DXF var — çift sipariş riski")
        origs = [meta[x]["orig"] for x in names if x in meta and meta[x]["orig"] != x]
        parts[pid] = {
            "pid": pid, "code": r["code"], "name": r["name"], "uom": r["uom"],
            "categ": r["categ"], "is_leaf": r["is_leaf"], "kind": r["kind"],
            "total": a["total"], "parents": list(a["parents"]), "cls": an.cls[pid],
            "files": fn, "warns": warns, "origs": origs,
            "link": an.link(pid), "image": an.images.get(pid),
        }
    return parts


class Sheet:
    """Başlık, görsel, link yardımcılarıyla bir çalışma sayfası."""

    def __init__(self, wb, title, cols, widths, images, first=False):
        self.ws = wb.active if first else wb.create_sheet(title)
        self.ws.title = title
        self.images = images and XLImage is not None and gorsel.available()
        self._thumbs = {}
        self.ws.append(cols)
        for c in self.ws[1]:
            c.font, c.fill = HDR_FONT, HDR_FILL
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for i, w in enumerate(widths, 1):
            self.ws.column_dimensions[get_column_letter(i)].width = w
        self.ws.freeze_panes = "B2" if cols and cols[0] == "Görsel" else "A2"

    def row(self, values):
        self.ws.append(values)
        r = self.ws.max_row
        for c in self.ws[r]:
            c.alignment = Alignment(vertical="center")
        return r

    def image(self, r, col, pid, raw):
        if not self.images or not raw:
            return
        png = self._thumbs.get(pid)
        if png is None:
            png = self._thumbs[pid] = gorsel.thumbnail_png(raw, IMG_PX * 2) or b""
        if not png:
            return
        img = XLImage(io.BytesIO(png))
        img.width = img.height = IMG_PX
        self.ws.add_image(img, f"{get_column_letter(col)}{r}")
        self.ws.row_dimensions[r].height = ROW_H_IMG

    def link(self, r, col, url, bold=False):
        c = self.ws.cell(row=r, column=col)
        if url:
            c.hyperlink = url
            c.font = LINK_FONT_BOLD if bold else LINK_FONT

    def fill(self, r, fill, cols=None):
        for c in (self.ws[r] if cols is None else [self.ws.cell(row=r, column=i) for i in cols]):
            c.fill = fill

    def finish(self):
        if self.ws.max_row > 1:
            self.ws.auto_filter.ref = self.ws.dimensions


def _check_text(c):
    return f"⚠ {c['neden']}" if c["kontrol"] else ""


def _file_cols(p):
    return [", ".join(p["files"][f]) for f in FOLDERS]


def _save(wb, path):
    try:
        wb.save(path)
    except PermissionError:
        raise ExportError(f"Excel yazılamadı, dosya açık olabilir: {path}")


# --------------------------------------------------------------------------- #
#  Tek BOM
# --------------------------------------------------------------------------- #
def write_bom_excel(path, an, files=None, meta=None, downloaded=(), images=True):
    parts = build_parts(an, files, meta, downloaded)
    wb = Workbook()
    order = an.classifier.order

    # --- Özet
    ws = Sheet(wb, "Özet", ["Kategori", "Çeşit", "Toplam Adet", "⚠ Kontrol"], [24, 10, 14, 12],
               False, first=True)
    for cat, v in an.category_stats().items():
        r = ws.row([cat, v["cesit"], v["adet"], v["kontrol"] or ""])
        if v["kontrol"]:
            ws.fill(r, CHECK_FILL, [4])
    asm = sum(1 for p in parts.values() if not p["is_leaf"]) - 1
    ws.ws.append([])
    for k, v in [("Ürün", f"{an.label}  —  {an.agg[an.pid]['r']['name']}"),
                 ("Proje adedi", an.qty), ("Alt montaj", max(asm, 0)),
                 ("Oluşturma", datetime.now().strftime("%Y-%m-%d %H:%M")),
                 ("Program", f"BOM İndirici v{__version__}")]:
        ws.ws.append([k, v])
    ws.ws.column_dimensions["B"].width = 50

    # --- Hiyerarşik BOM
    cols = ["Görsel", "Seviye", "Poz", "Kod", "Ad", "Miktar", "Birim", "Toplam", "Kategori",
            "Kontrol"] + FOLDERS + ["Uyarı"]
    sh = Sheet(wb, "BOM Listesi", cols, [6, 7, 11, 20, 46, 8, 7, 9, 18, 34] + [18] * len(FOLDERS) + [30],
               images)
    sh.ws.sheet_properties.outlinePr.summaryBelow = False
    for row in an.rows:
        p = parts[row["pid"]]
        c = p["cls"]
        r = sh.row(["", row["level"], row["pos"], row["code"], ("    " * row["level"]) + row["name"],
                    row["qty"], row["uom"], row["total"],
                    "DÖNGÜ!" if row["kind"] == "DÖNGÜ!" else c["kategori"], _check_text(c)]
                   + _file_cols(p) + ["; ".join(p["warns"])])
        if row["level"]:
            sh.ws.row_dimensions[r].outline_level = min(row["level"], 7)
        is_asm = not row["is_leaf"]
        if is_asm:
            sh.fill(r, ASM_FILL, range(2, 10))
            for i in range(2, 10):
                sh.ws.cell(row=r, column=i).font = Font(bold=True)
        sh.link(r, 4, p["link"], bold=is_asm)
        if c["kontrol"]:
            sh.fill(r, CHECK_FILL, [10])
        if p["warns"]:
            sh.fill(r, WARN_FILL, [len(cols)])
        sh.image(r, 1, row["pid"], p["image"])
    sh.finish()

    # --- Kategori sayfaları
    leaves = [p for p in parts.values() if p["is_leaf"]]
    for cat in order:
        items = [p for p in leaves if p["cls"]["kategori"] == cat]
        if items:
            _category_sheet(wb, cat, items, images, projects=False)

    # --- Kontrol edilecekler
    _check_sheet(wb, [p for p in leaves if p["cls"]["kontrol"]], images)

    # --- Eksik dosya
    ek = Sheet(wb, "Eksik Dosya", ["Kod", "Ad", "Kategori", "Toplam Adet", "Eksik", "Kullanıldığı Montajlar"],
               [20, 46, 18, 12, 18, 40], False)
    for p in leaves:
        cat = p["cls"]["kategori"]
        # imal edilen parçaların teknik resmi (PDF) olmalı; standart/sarf/elektrik parçalar hariç
        if cat in ("Sac", "Boru/Profil", an.classifier.default) and not p["files"]["PDF"]:
            r = ek.row([p["code"], p["name"], cat, p["total"], "PDF (teknik resim)",
                        ", ".join(p["parents"])])
            ek.link(r, 1, p["link"])
    ek.finish()
    _save(wb, path)
    return path


def _category_sheet(wb, cat, items, images, projects):
    title = cat.replace("/", "-")[:31]
    file_col = {"Sac": "DXF", "Boru/Profil": "DXF / IGS"}.get(cat, "Dosyalar")
    cols = ["Görsel", "Kod", "Ad", "Toplam Adet", "Birim",
            "Projeler" if projects else "Kullanıldığı Montajlar", "PDF", file_col,
            "Kaynak", "Kontrol", "Odoo'daki Ad", "Uyarı"]
    sh = Sheet(wb, title, cols, [6, 20, 46, 12, 7, 36, 18, 40, 16, 34, 34, 30], images)
    for p in sorted(items, key=lambda x: (x["code"] or x["name"]).lower()):
        c = p["cls"]
        fcol = p["files"]["DXF"] + p["files"]["IGS"]
        where = p.get("projects_text") if projects else ", ".join(p["parents"])
        r = sh.row(["", p["code"], p["name"], p["total"], p["uom"], where,
                    ", ".join(p["files"]["PDF"]), ", ".join(fcol), c["kaynak"], _check_text(c),
                    ", ".join(p["origs"]), "; ".join(p["warns"])])
        sh.link(r, 2, p["link"])
        if c["kontrol"]:
            sh.fill(r, CHECK_FILL, [10])
        if p["warns"]:
            sh.fill(r, WARN_FILL, [12])
        sh.image(r, 1, p["pid"], p["image"])
    sh.finish()


def _check_sheet(wb, items, images, projects=False):
    cols = ["Görsel", "Kod", "Ad", "Atanan Kategori", "Neden", "Odoo Kategorisi", "Toplam Adet",
            "Projeler" if projects else "Kullanıldığı Montajlar"]
    sh = Sheet(wb, "Kontrol Edilecekler", cols, [6, 20, 46, 20, 40, 28, 12, 36], images)
    for p in sorted(items, key=lambda x: (x["cls"]["kategori"], (x["code"] or "").lower())):
        r = sh.row(["", p["code"], p["name"], p["cls"]["kategori"], p["cls"]["neden"], p["categ"],
                    p["total"], p.get("projects_text") if projects else ", ".join(p["parents"])])
        sh.link(r, 2, p["link"])
        sh.fill(r, CHECK_FILL, [4])
        sh.image(r, 1, p["pid"], p["image"])
    sh.finish()


# --------------------------------------------------------------------------- #
#  Birden çok BOM: toplu liste
# --------------------------------------------------------------------------- #
def write_combined_excel(path, analyses, images=True):
    merged = OrderedDict()
    for an in analyses:
        for pid, p in build_parts(an).items():
            if not p["is_leaf"]:
                continue
            m = merged.get(pid)
            if m is None:
                m = merged[pid] = dict(p, total=0.0, per_project=OrderedDict())
            m["total"] += p["total"]
            m["per_project"][an.label] = m["per_project"].get(an.label, 0) + p["total"]
            if not m["image"] and p["image"]:
                m["image"] = p["image"]
    for m in merged.values():
        m["projects_text"] = ", ".join(f"{k}: {fmt_qty(v)}" for k, v in m["per_project"].items())

    wb = Workbook()
    ws = Sheet(wb, "Özet", ["Proje (üst ürün)", "Ad", "Adet", "Parça çeşidi"], [24, 50, 8, 14],
               False, first=True)
    for an in analyses:
        ws.row([an.label, an.agg[an.pid]["r"]["name"], an.qty, len(an.leaf_pids())])
        ws.link(ws.ws.max_row, 1, an.link(an.pid))
    ws.ws.append([])
    ws.ws.append(["Kategori", "Çeşit", "Toplam Adet", "⚠ Kontrol"])
    for c in ws.ws[ws.ws.max_row]:
        c.font, c.fill = HDR_FONT, HDR_FILL
    order = analyses[0].classifier.order if analyses else []
    stats = OrderedDict()
    for m in merged.values():
        s = stats.setdefault(m["cls"]["kategori"], [0, 0.0, 0])
        s[0] += 1
        s[1] += m["total"]
        s[2] += 1 if m["cls"]["kontrol"] else 0
    for cat in order + [c for c in stats if c not in order]:
        if cat in stats:
            ws.row([cat] + stats[cat][:2] + [stats[cat][2] or ""])
    ws.ws.append([])
    ws.ws.append(["Oluşturma", datetime.now().strftime("%Y-%m-%d %H:%M")])
    ws.ws.append(["Program", f"BOM İndirici v{__version__}"])

    items = list(merged.values())
    for cat in order + [c for c in stats if c not in order]:
        sel = [m for m in items if m["cls"]["kategori"] == cat]
        if sel:
            _category_sheet(wb, cat, sel, images, projects=True)
    _check_sheet(wb, [m for m in items if m["cls"]["kontrol"]], images, projects=True)
    _save(wb, path)
    return path
