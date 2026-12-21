# -*- coding: utf-8 -*-
"""
Testler için sahte Odoo 15. Gerçek yapıyı taklit eder:
  - dosyalar product.template binary alanlarında (worksheet, x_studio_dxf_files, ...)
  - dosya adları *_file_name / *_filename char alanlarında
  - product.product.worksheet_other: şablon PDF'inin adsız kopyası
  - read(..., context={'bin_size': True}) -> boyut metni
"""
import base64
import io

try:
    from PIL import Image
except ImportError:      # görselsiz testler yine çalışır
    Image = None


def b64(b):
    return base64.b64encode(b).decode()


PDF = b"%PDF-1.4 sahte"
DXF = b"  0\r\nSECTION\r\n  2\r\nHEADER\r\n  0\r\nENDSEC\r\n  0\r\nEOF\r\n"
IGS = b"IGES sahte".ljust(72) + b"S      1\n"


def make_image(variant=0, size=128, fmt="PNG"):
    """Sac parça benzeri gri çizim."""
    if Image is None:
        return None
    from PIL import ImageDraw
    im = Image.new("RGB", (size, size), (248, 248, 248))
    d = ImageDraw.Draw(im)
    m, k = size // 8, size / 128
    w = size - 2 * m
    h = int(w * (0.55 if variant % 2 else 0.8))
    top = (size - h) // 2
    d.rectangle([m, top, m + w, top + h], fill=(176, 182, 190), outline=(90, 96, 104), width=max(1, int(2 * k)))
    if variant % 2 == 0:
        d.rectangle([m + w // 3, top + h // 3, m + 2 * w // 3, top + 2 * h // 3], fill=(248, 248, 248),
                    outline=(90, 96, 104), width=max(1, int(k)))
    r = max(2, int(5 * k))
    for cx in (m + 3 * r, m + w - 3 * r):
        for cy in (top + 3 * r, top + h - 3 * r):
            d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(248, 248, 248), outline=(90, 96, 104))
    buf = io.BytesIO()
    im.save(buf, fmt)
    return b64(buf.getvalue())


BIN_T = ["worksheet", "x_studio_dxf_dosyas", "x_studio_dxf_files", "x_studio_step_dosyas",
         "image_1920", "image_1024", "image_128", "x_studio_field_dODdZ"]
CHAR_T = ["worksheet_file_name", "x_studio_dxf_files_filename", "x_studio_step_dosyas_filename",
          "default_code", "name"]
TF = {n: {"type": "binary", "string": n} for n in BIN_T}
TF.update({n: {"type": "char", "string": n} for n in CHAR_T})
PF = dict(TF)
PF.update({
    "worksheet_other": {"type": "binary", "string": "Work Sheet For Variant"},
    "worksheet_file_name_other": {"type": "char", "string": "Worksheet File Name For Variant"},
    "image_variant_1920": {"type": "binary", "string": "Varyant Resmi"},
    "x_studio_related_field_cGHC6": {"type": "binary", "string": "New İlişkili Alan",
                                     "related": "product_tmpl_id.worksheet"},
})

CATEG = {1: "All", 2: "All / Bağlantı Elemanları", 3: "All / Sarf Malzemeler",
         4: "All / Genel", 5: "All / Yarı Mamul"}


class Data:
    def __init__(self):
        self.T = {"product.product": [], "product.template": [], "mrp.bom": [],
                  "mrp.bom.line": [], "ir.attachment": [], "sale.order": [], "sale.order.line": []}

    def prod(self, pid, code, name, categ=4, uom="Adet", variant=None, image=None, big=None, typ="product",
             **tmpl_fields):
        tid = 1000 + pid
        p = dict(id=pid, default_code=code, name=name, product_tmpl_id=[tid, name], type=typ,
                 uom_id=[1, uom], categ_id=[categ, CATEG[categ]],
                 worksheet_other=False, worksheet_file_name_other=False,
                 x_studio_related_field_cGHC6=False, image_variant_1920=False,
                 write_date="2026-12-01 10:00:00")
        p.update(variant or {})
        t = dict(id=tid, name=name, default_code=code, worksheet=False, worksheet_file_name=False,
                 x_studio_dxf_dosyas=False, x_studio_dxf_files=False,
                 x_studio_dxf_files_filename=False, x_studio_step_dosyas=False,
                 x_studio_step_dosyas_filename=False,
                 image_1920=big or image or False, image_1024=big or image or False,
                 image_128=image or False, x_studio_field_dODdZ=False)
        t.update(tmpl_fields)
        self.T["product.product"].append(p)
        self.T["product.template"].append(t)
        return pid

    def bom(self, bid, pid, lines, qty=1, typ="normal"):
        self.T["mrp.bom"].append(dict(id=bid, product_tmpl_id=[1000 + pid, ""], product_id=False,
                                      product_qty=qty, product_uom_id=[1, "Adet"], type=typ,
                                      code="", sequence=1))
        for i, (cpid, q) in enumerate(lines, 1):
            self.T["mrp.bom.line"].append(dict(id=bid * 100 + i, bom_id=[bid, ""],
                                               product_id=[cpid, ""], product_qty=q,
                                               product_uom_id=[1, "Adet"], sequence=i))


    def order(self, oid, name, partner, lines, state="sale"):
        """lines: [(pid, miktar)] veya ('bolum', metin)"""
        self.T["sale.order"].append(dict(id=oid, name=name, partner_id=[1, partner], client_order_ref=False,
                                         state=state))
        for i, ln in enumerate(lines, 1):
            if ln[0] == "bolum":
                rec = dict(product_id=False, product_uom_qty=0, display_type="line_section", name=ln[1])
            else:
                rec = dict(product_id=[ln[0], ""], product_uom_qty=ln[1], display_type=False)
            self.T["sale.order.line"].append(dict(rec, id=oid * 100 + i, order_id=[oid, name], sequence=i))


def durak_data():
    """Örnek durağına benzeyen örnek ağaç."""
    d = Data()
    pdf = lambda name: dict(worksheet=b64(PDF), worksheet_file_name=name)
    dxf = lambda name: dict(x_studio_dxf_files=b64(DXF), x_studio_dxf_files_filename=name)
    img_a, img_b = make_image(0), make_image(1, fmt="JPEG")
    big_a = make_image(0, 512)

    d.prod(1, "AS-0001", "Örnek Durak Komple", image=img_a, big=big_a, **pdf("AS-0001.pdf"))
    d.prod(2, "AS-3050", 'Örnek Durak 74" Dijital Ünite Modülü', image=img_b,
           variant=dict(worksheet_other=b64(PDF)),               # şablonla aynı, adsız kopya
           **pdf("AS-3050.pdf"))
    d.prod(3, "PR-3262", "Örnek Kasa Sol Kenar Sacı", image=img_a, big=big_a,
           **pdf("PR-3262.pdf"), **dxf("PR-3262-stnpsl304-2mm-2adet..DXF"))
    d.prod(4, "AS-3093", "Kapak Tutucu Sacı",
           **pdf("AS-3260-L-279-kapak-tutucu-makasi.pdf"), **dxf("AS-3093-st37-2mm-2adet.dxf"))
    d.prod(5, "FE-4010", "Kapı Fitil Kesiti", **pdf("x.pdf"), **dxf("FE-4010-epdm-4adet.dxf"))
    d.prod(6, "PR-4020", "Taşıyıcı Boru Ø42",
           x_studio_step_dosyas=b64(IGS))                        # adsız IGS -> içerikten
    d.prod(7, "CIV-0820", "Cıvata DIN 912 M8x20", categ=2)       # Odoo'da etiketli
    d.prod(8, "BE-0101", "Somun M8", categ=4)                    # etiketsiz -> tahmin
    d.prod(9, "BE-0201", "Rulman 6204 ZZ", categ=4)
    d.prod(10, "SM-0001", "EPDM Fitil 10x5", categ=4, uom="m")
    d.prod(11, "EL-0074", '74" LCD Ekran', categ=4)
    d.prod(12, "PR-5001", "Mil Ø20 Tornalı", **pdf("PR-5001.pdf"))
    d.prod(13, "PR-5002", "Kapak Burcu")                     # dosyası yok -> freze/tornalık + eksik
    d.prod(14, "PR-6001", "M6 Somun Kaynak Sacı", **dxf("PR-6001-dkp-1,5mm-4adet.dxf"))
    d.prod(15, "DR-M5-0001", "Kapak DR-M5 Plakası", **pdf("DR-M5-0001.pdf"))   # koddaki M5 sayılmamalı
    d.prod(16, "SM-0002", "Çift Taraflı Bant 19mm", categ=3, uom="m")           # Odoo'da sarf
    igs = lambda name: dict(x_studio_step_dosyas=b64(IGS), x_studio_step_dosyas_filename=name)
    d.prod(17, "PR-7001", "Dikme Profili", **pdf("PR-7001.pdf"), **igs("PR-7001-40x40x3mm L1500.igs"))
    d.prod(18, "PR-7002", "Taşıyıcı Boru", **igs("PR-7002-@60x4_L1200.IGS"))       # PDF yok -> eksik
    d.prod(19, "AE-0501", "Alüminyum Çerçeve Profili", **dxf("AE-0501-4adet.dxf"))

    d.prod(20, "HZ-0001", "Nakliye", typ="service")

    d.bom(1, 1, [(2, 1), (5, 4), (6, 2), (7, 16), (8, 16), (10, 3.5), (17, 4), (18, 2), (19, 2)])
    d.bom(2, 2, [(3, 2), (4, 2), (9, 2), (11, 1), (12, 1), (13, 2), (14, 1), (15, 1), (16, 2), (7, 8)])
    d.order(1, "SO2366", "Örnek Müşteri", [("bolum", "Duraklar"), (1, 2), (2, 1), (20, 1)])
    return d


def _match(rec, dom):
    for f, op, v in dom:
        x = rec.get(f)
        x = x[0] if isinstance(x, list) and x else x
        if op == "=" and x != v:
            return False
        if op == "!=" and x == v:
            return False
        if op == "in" and x not in v:
            return False
        if op == "=ilike" and str(x).lower() != str(v).lower():
            return False
        if op == "ilike" and str(v).lower() not in str(x or "").lower():
            return False
    return True


class FakeOdoo:
    url, db = "https://odoo.test", "vega"

    def __init__(self, data=None):
        self.d = data or durak_data()
        self.calls = []

    @property
    def T(self):
        return self.d.T

    def call(self, model, method, *a, **kw):
        if method == "fields_get":
            return {"product.template": TF, "product.product": PF}.get(model, {})
        if method == "read":
            return self.read(model, a[0], kw.get("fields"), kw.get("context"))
        raise NotImplementedError(method)

    def search_read(self, model, dom, fields, **kw):
        r = [dict(x) for x in self.T[model] if _match(x, dom)]
        return r[:kw["limit"]] if kw.get("limit") else r

    def read(self, model, ids, fields, ctx=None):
        bin_size = bool(ctx and ctx.get("bin_size"))
        self.calls.append((model, tuple(sorted(ids)), tuple(fields or ()), bin_size))
        ftypes = {"product.template": TF, "product.product": PF}.get(model, {})
        out = []
        for x in self.T[model]:
            if x["id"] not in ids:
                continue
            y = dict(x)
            if model == "product.product":     # _inherits: şablon alanları varyantta görünür
                t = next(t for t in self.T["product.template"] if t["id"] == x["product_tmpl_id"][0])
                y = {**t, **y, "id": x["id"]}
            if bin_size:
                y = {k: (f"{len(v) * 3 // 4} bytes" if ftypes.get(k, {}).get("type") == "binary"
                         and isinstance(v, str) else v) for k, v in y.items()}
            if fields:
                y = {k: y.get(k, False) for k in set(fields) | {"id"}}
            out.append(y)
        return out

    def content_reads(self):
        """Dosya içeriği (bin_size olmadan binary) okuyan çağrı sayısı."""
        n = 0
        for model, ids, fields, bs in self.calls:
            types = {"product.template": TF, "product.product": PF}.get(model, {})
            if not bs and any(types.get(f, {}).get("type") == "binary" and not f.startswith("image")
                              for f in fields):
                n += 1
        return n
