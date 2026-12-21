# -*- coding: utf-8 -*-
"""Excel çıktıları: tek ürün ağacı (write_bom_excel) ve toplu liste (write_combined_excel)."""
import io
from collections import OrderedDict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import gorsel
from odoo_bom_export import FOLDERS, ExportError, __version__, fmt_qty, level_color
from siniflandirma import BORU_PROFIL, SAC

try:
    from openpyxl.drawing.image import Image as XLImage
except ImportError:  # noqa
    XLImage = None

HDR_FONT = Font(bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
ASM_FILL = PatternFill("solid", fgColor="DDEBF7")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
CHECK_FILL = PatternFill("solid", fgColor="F8CBAD")
SECTION_CATS = (BORU_PROFIL,)
_FILLS = {}


def fill_of(color):
    if color not in _FILLS:
        _FILLS[color] = PatternFill("solid", fgColor=color)
    return _FILLS[color]
LINK_FONT = Font(color="0563C1", underline="single")
LINK_FONT_BOLD = Font(color="0563C1", underline="single", bold=True)
LEFT = Alignment(vertical="center")
CENTER = Alignment(horizontal="center", vertical="center")
IMG_PX = 32
ROW_H_IMG = 27          # punto (~36 px)


def _thickness(v):
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None


def build_parts(an, files=None, meta=None, downloaded=()):
    """pid -> Excel satır verisi."""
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
            warns.append(f"{len(fn['DXF'])} DXF dosyası")
        origs = [meta[x]["orig"] for x in names if x in meta and meta[x]["orig"] != x]
        plate = an.plate(pid)
        sec = an.section(pid)
        parts[pid] = {
            "pid": pid, "code": r["code"], "name": r["name"], "uom": r["uom"],
            "categ": r["categ"], "is_leaf": r["is_leaf"], "kind": r["kind"],
            "total": a["total"], "parents": list(a["parents"]), "cls": an.cls[pid],
            "files": fn, "warns": warns, "origs": origs,
            "link": an.link(pid), "image": an.images.get(pid),
            "material": plate[0] if plate else "",
            "thickness": _thickness(plate[1]) if plate else None,
            "plate": plate[2] if plate else ("" if an.cls[pid]["kategori"] != SAC else "Belirsiz"),
            "kesit": sec["kesit"] if sec else "",
            "tur": sec["tur"] if sec else "",
            "boy": sec["boy"] if sec else None,
        }
    return parts


class Sheet:
    def __init__(self, wb, title, cols, widths, images, first=False):
        self.ws = wb.active if first else wb.create_sheet(title)
        self.ws.title = title
        self.cols = list(cols)
        self.images = images and XLImage is not None and gorsel.available()
        self._thumbs = {}
        self.ws.append(cols)
        for c in self.ws[1]:
            c.font, c.fill = HDR_FONT, HDR_FILL
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, w in enumerate(widths, 1):
            self.ws.column_dimensions[get_column_letter(i)].width = w
        self.ws.freeze_panes = "B2" if cols and cols[0] == "Görsel" else "A2"

    def col(self, name):
        return self.cols.index(name) + 1

    def row(self, values):
        self.ws.append(values)
        r = self.ws.max_row
        for c in self.ws[r]:
            num = isinstance(c.value, (int, float)) and not isinstance(c.value, bool)
            c.alignment = CENTER if num else LEFT
        return r

    def image(self, r, pid, raw):
        if not self.images or not raw or "Görsel" not in self.cols:
            return
        png = self._thumbs.get(pid)
        if png is None:
            png = self._thumbs[pid] = gorsel.thumbnail_png(raw, IMG_PX * 2) or b""
        if not png:
            return
        img = XLImage(io.BytesIO(png))
        img.width = img.height = IMG_PX
        self.ws.add_image(img, f"{get_column_letter(self.col('Görsel'))}{r}")
        self.ws.row_dimensions[r].height = ROW_H_IMG

    def link(self, r, name, url, bold=False):
        c = self.ws.cell(row=r, column=self.col(name))
        if url:
            c.hyperlink = url
            c.font = LINK_FONT_BOLD if bold else LINK_FONT

    def fill(self, r, fill, names=None):
        cells = self.ws[r] if names is None else [self.ws.cell(row=r, column=self.col(n)) for n in names]
        for c in cells:
            c.fill = fill

    def finish(self):
        if self.ws.max_row > 1:
            self.ws.auto_filter.ref = self.ws.dimensions


def _check_text(c):
    return f"⚠ {c['neden']}" if c["kontrol"] else ""


def _save(wb, path):
    try:
        wb.save(path)
    except PermissionError:
        raise ExportError(f"Excel yazılamadı, dosya açık olabilir: {path}")


def _header_row(ws, values):
    ws.append(values)
    for c in ws[ws.max_row]:
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = CENTER


def missing_pdf(parts, manufactured):
    """Teknik resmi (PDF) olmayan montajlar ve imal edilen parçalar.
    Bağlantı elemanı, sarf, elektrik ve önekli kesitler (FE-, AE-) aranmaz."""
    out = []
    for p in parts:
        if p["files"]["PDF"]:
            continue
        if not p["is_leaf"] or p["cls"]["kategori"] in manufactured:
            out.append(p)
    return sorted(out, key=lambda x: (x["is_leaf"], (x["code"] or x["name"]).lower()))


def _missing_sheet(wb, items, projects=False):
    cols = ["İç Referans", "Ürün Adı", "Tür", "Sınıf", "Toplam Miktar",
            "Ürün Ağaçları" if projects else "Üst Montaj"]
    sh = Sheet(wb, "Eksik PDF", cols, [20, 46, 10, 18, 13, 40], False)
    for p in items:
        where = p.get("projects_text") if projects else ", ".join(p["parents"])
        r = sh.row([p["code"], p["name"], "Parça" if p["is_leaf"] else "Montaj", p["cls"]["kategori"],
                    p["total"], where])
        sh.link(r, "İç Referans", p["link"], bold=not p["is_leaf"])
        if not p["is_leaf"]:
            sh.fill(r, ASM_FILL, ["Tür"])
    sh.finish()


def _plate_summary(ws, items):
    """Özet sayfasına plaka tablosu (yalnızca sac parçalar)."""
    plates = OrderedDict()
    for p in sorted(items, key=lambda x: (x["material"] or "~", x["thickness"] or 0)):
        if p["cls"]["kategori"] != SAC:
            continue
        s = plates.setdefault(p["plate"] or "Belirsiz", [p["material"], p["thickness"], 0, 0.0])
        s[2] += 1
        s[3] += p["total"]
    if not plates:
        return
    ws.ws.append([])
    _header_row(ws.ws, ["Plaka", "Malzeme", "Kalınlık (mm)", "Kalem", "Toplam Miktar"])
    for key, (mat, thk, n, qty) in plates.items():
        ws.row([key, mat, thk if thk is not None else "", n, qty])


def _section_summary(ws, items):
    """Özet sayfasına boru / profil kesit tablosu."""
    secs = OrderedDict()
    for p in sorted(items, key=lambda x: (x["tur"], x["kesit"])):
        if p["cls"]["kategori"] not in SECTION_CATS:
            continue
        s = secs.setdefault((p["tur"] or "Belirsiz", p["kesit"] or "Belirsiz"), [0, 0.0, 0.0])
        s[0] += 1
        s[1] += p["total"]
        s[2] += (p["boy"] or 0) * p["total"] / 1000
    if not secs:
        return
    ws.ws.append([])
    _header_row(ws.ws, ["Kesit", "Tür", "Kalem", "Toplam Miktar", "Toplam Boy (m)"])
    for (tur, kesit), (n, qty, boy) in secs.items():
        ws.row([kesit, tur, n, qty, round(boy, 3) if boy else ""])


# --------------------------------------------------------------------------- #
#  Tek ürün ağacı
# --------------------------------------------------------------------------- #
def write_bom_excel(path, an, files=None, meta=None, downloaded=(), images=True):
    parts = build_parts(an, files, meta, downloaded)
    wb = Workbook()
    order = an.classifier.order
    leaves = [p for p in parts.values() if p["is_leaf"]]

    ws = Sheet(wb, "Özet", ["Sınıf", "Kalem", "Toplam Miktar", "Kontrol Gereken", ""],
               [24, 18, 14, 16, 14], False, first=True)
    for cat, v in an.category_stats().items():
        r = ws.row([cat, v["cesit"], v["adet"], v["kontrol"] or ""])
        if v["kontrol"]:
            ws.fill(r, CHECK_FILL, ["Kontrol Gereken"])
    _plate_summary(ws, leaves)
    _section_summary(ws, leaves)
    missing = missing_pdf(parts.values(), an.classifier.manufactured)
    asm = sum(1 for p in parts.values() if not p["is_leaf"]) - (1 if an.kind == "product" else 0)
    excluded = len(an.all_rows) - len(an.rows)
    ws.ws.append([])
    for k, v in [({"order": "Sipariş", "custom": "Özel Montaj"}.get(an.kind, "Ürün"), f"{an.label}  {an.title}"),
                 ("Miktar", an.qty), ("Alt Montaj", max(asm, 0)), ("Eksik PDF", len(missing)),
                 ("Hariç Tutulan Satır", excluded or ""),
                 ("Oluşturma", datetime.now().strftime("%Y-%m-%d %H:%M")),
                 ("Sürüm", __version__)]:
        ws.row([k, v])

    cols = ["Görsel", "Seviye", "Poz", "İç Referans", "Ürün Adı", "Miktar", "Birim", "Toplam Miktar",
            "Sınıf", "Malzeme / Kesit", "Kalınlık (mm) / Boy", "Kontrol Notu"] + FOLDERS + ["Uyarı"]
    sh = Sheet(wb, "BOM Listesi", cols,
               [6, 7, 11, 20, 46, 9, 7, 13, 18, 14, 16, 34] + [18] * len(FOLDERS) + [30], images)
    sh.ws.sheet_properties.outlinePr.summaryBelow = False
    row_cols = cols[1:cols.index("Kontrol Notu")]
    for row in an.rows:
        p = parts[row["pid"]]
        c = p["cls"]
        r = sh.row(["", row["level"], row["pos"], row["code"], ("    " * row["level"]) + row["name"],
                    row["qty"], row["uom"], row["total"],
                    "DÖNGÜ!" if row["kind"] == "DÖNGÜ!" else c["kategori"],
                    p["material"] or p["kesit"],
                    p["thickness"] if p["thickness"] is not None else (p["boy"] if p["boy"] is not None else ""),
                    _check_text(c)]
                   + [", ".join(p["files"][f]) for f in FOLDERS] + ["; ".join(p["warns"])])
        if row["level"]:
            sh.ws.row_dimensions[r].outline_level = min(row["level"], 7)
        is_asm = not row["is_leaf"]
        sh.fill(r, fill_of(level_color(row["level"], row["is_leaf"])), row_cols)
        if is_asm:
            for n in row_cols:
                sh.ws.cell(row=r, column=sh.col(n)).font = Font(bold=True)
        sh.link(r, "İç Referans", p["link"], bold=is_asm)
        if c["kontrol"]:
            sh.fill(r, CHECK_FILL, ["Kontrol Notu"])
        if p["warns"]:
            sh.fill(r, WARN_FILL, ["Uyarı"])
        sh.image(r, row["pid"], p["image"])
    sh.finish()

    for cat in order:
        items = [p for p in leaves if p["cls"]["kategori"] == cat]
        if items:
            _category_sheet(wb, cat, items, images, projects=False)

    _check_sheet(wb, [p for p in leaves if p["cls"]["kontrol"]], images)

    _missing_sheet(wb, missing)
    _save(wb, path)
    return path


def _category_sheet(wb, cat, items, images, projects):
    title = cat.replace("/", "-")[:31]
    where = "Ürün Ağaçları" if projects else "Üst Montaj"
    if cat == SAC:
        cols = ["Görsel", "İç Referans", "Ürün Adı", "Plaka", "Malzeme", "Kalınlık (mm)", "Toplam Miktar",
                "Birim", where, "PDF", "DXF", "Sınıflandırma Kaynağı", "Kontrol Notu", "Odoo Dosya Adı", "Uyarı"]
        widths = [6, 20, 46, 18, 12, 12, 13, 7, 36, 18, 40, 16, 34, 34, 30]
        key = lambda x: (x["plate"] or "~", (x["code"] or x["name"]).lower())  # noqa: E731
    elif cat in SECTION_CATS:
        cols = ["Görsel", "İç Referans", "Ürün Adı", "Tür", "Kesit", "Boy (mm)", "Toplam Miktar", "Toplam Boy (m)",
                "Birim", where, "PDF", "IGS", "Sınıflandırma Kaynağı", "Kontrol Notu", "Odoo Dosya Adı", "Uyarı"]
        widths = [6, 20, 46, 9, 14, 10, 13, 13, 7, 36, 18, 40, 16, 34, 34, 30]
        key = lambda x: (x["tur"] or "~", x["kesit"] or "~", x["boy"] or 0,  # noqa: E731
                         (x["code"] or x["name"]).lower())
    else:
        cols = ["Görsel", "İç Referans", "Ürün Adı", "Toplam Miktar", "Birim", where, "PDF",
                "Dosyalar",
                "Sınıflandırma Kaynağı", "Kontrol Notu", "Odoo Dosya Adı", "Uyarı"]
        widths = [6, 20, 46, 13, 7, 36, 18, 40, 16, 34, 34, 30]
        key = lambda x: (x["code"] or x["name"]).lower()  # noqa: E731
    sh = Sheet(wb, title, cols, widths, images)
    for p in sorted(items, key=key):
        c = p["cls"]
        place = p.get("projects_text") if projects else ", ".join(p["parents"])
        common = [", ".join(p["files"]["PDF"])]
        tail = [c["kaynak"], _check_text(c), ", ".join(p["origs"]), "; ".join(p["warns"])]
        if cat == SAC:
            vals = ["", p["code"], p["name"], p["plate"], p["material"],
                    p["thickness"] if p["thickness"] is not None else "", p["total"], p["uom"], place] \
                + common + [", ".join(p["files"]["DXF"])] + tail
        elif cat in SECTION_CATS:
            tb = round(p["boy"] * p["total"] / 1000, 3) if p["boy"] else ""
            vals = ["", p["code"], p["name"], p["tur"], p["kesit"], p["boy"] if p["boy"] is not None else "", p["total"],
                    tb, p["uom"], place] + common + [", ".join(p["files"]["IGS"])] + tail
        else:
            vals = ["", p["code"], p["name"], p["total"], p["uom"], place] + common \
                + [", ".join(p["files"]["DXF"] + p["files"]["IGS"])] + tail
        r = sh.row(vals)
        sh.link(r, "İç Referans", p["link"])
        if c["kontrol"]:
            sh.fill(r, CHECK_FILL, ["Kontrol Notu"])
        if p["warns"]:
            sh.fill(r, WARN_FILL, ["Uyarı"])
        sh.image(r, p["pid"], p["image"])
    sh.finish()


def _check_sheet(wb, items, images, projects=False):
    cols = ["Görsel", "İç Referans", "Ürün Adı", "Atanan Sınıf", "Gerekçe", "Ürün Kategorisi (Odoo)",
            "Toplam Miktar", "Ürün Ağaçları" if projects else "Üst Montaj"]
    sh = Sheet(wb, "Kontrol Gereken", cols, [6, 20, 46, 20, 40, 28, 13, 36], images)
    for p in sorted(items, key=lambda x: (x["cls"]["kategori"], (x["code"] or "").lower())):
        r = sh.row(["", p["code"], p["name"], p["cls"]["kategori"], p["cls"]["neden"], p["categ"],
                    p["total"], p.get("projects_text") if projects else ", ".join(p["parents"])])
        sh.link(r, "İç Referans", p["link"])
        sh.fill(r, CHECK_FILL, ["Atanan Sınıf"])
        sh.image(r, p["pid"], p["image"])
    sh.finish()


# --------------------------------------------------------------------------- #
#  Toplu liste
# --------------------------------------------------------------------------- #
def write_combined_excel(path, analyses, images=True):
    merged, all_parts = OrderedDict(), OrderedDict()
    for an in analyses:
        for pid, p in build_parts(an).items():
            a = all_parts.setdefault(pid, dict(p, total=0.0, per_project=OrderedDict()))
            a["total"] += p["total"]
            a["per_project"][an.label] = a["per_project"].get(an.label, 0) + p["total"]
            if not p["is_leaf"]:
                continue
            m = merged.get(pid)
            if m is None:
                m = merged[pid] = dict(p, total=0.0, per_project=OrderedDict())
            m["total"] += p["total"]
            m["per_project"][an.label] = m["per_project"].get(an.label, 0) + p["total"]
            if not m["image"] and p["image"]:
                m["image"] = p["image"]
    for m in list(merged.values()) + list(all_parts.values()):
        m["projects_text"] = ", ".join(f"{k}: {fmt_qty(v)}" for k, v in m["per_project"].items())

    wb = Workbook()
    ws = Sheet(wb, "Özet", ["İç Referans", "Ürün Adı", "Miktar", "Parça Kalemi", ""], [24, 50, 14, 14, 14],
               False, first=True)
    for an in analyses:
        r = ws.row([an.label, an.title, an.qty, len(an.leaf_pids())])
        ws.link(r, "İç Referans", an.root_link())
    ws.ws.append([])
    _header_row(ws.ws, ["Sınıf", "Kalem", "Toplam Miktar", "Kontrol Gereken"])
    order = analyses[0].classifier.order if analyses else []
    stats = OrderedDict()
    for m in merged.values():
        s = stats.setdefault(m["cls"]["kategori"], [0, 0.0, 0])
        s[0] += 1
        s[1] += m["total"]
        s[2] += 1 if m["cls"]["kontrol"] else 0
    cats = order + [c for c in stats if c not in order]
    for cat in cats:
        if cat in stats:
            ws.row([cat] + stats[cat][:2] + [stats[cat][2] or ""])
    items = list(merged.values())
    _plate_summary(ws, items)
    _section_summary(ws, items)
    ws.ws.append([])
    ws.row(["Oluşturma", datetime.now().strftime("%Y-%m-%d %H:%M")])
    ws.row(["Sürüm", __version__])

    for cat in cats:
        sel = [m for m in items if m["cls"]["kategori"] == cat]
        if sel:
            _category_sheet(wb, cat, sel, images, projects=True)
    _check_sheet(wb, [m for m in items if m["cls"]["kontrol"]], images, projects=True)
    man = analyses[0].classifier.manufactured if analyses else set()
    _missing_sheet(wb, missing_pdf(all_parts.values(), man), projects=True)
    _save(wb, path)
    return path
