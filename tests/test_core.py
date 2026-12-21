# -*- coding: utf-8 -*-
"""Çekirdek davranış testleri:  python -m pytest tests   (veya python -m unittest discover tests)"""
import importlib.util
import os
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)

import odoo_bom_export as core  # noqa: E402
from fake_odoo import FakeOdoo  # noqa: E402


def quiet(*a, **k):
    pass


class TestNaming(unittest.TestCase):
    def test_override_qty(self):
        cases = {
            ("Dt00027-st37-2mm-2adet", 12): "Dt00027-st37-2mm-12adet",
            ("DT00027-ST37-2MM-2ADET", 4): "DT00027-ST37-2MM-4ADET",
            ("Dt00027-st37-1,5mm-10adet", 6): "Dt00027-st37-1,5mm-6adet",
            ("Dt00027_st37_2mm_2adet", 3): "Dt00027_st37_2mm_3adet",
            ("DT-00027-st37-2mm-2adet", 5): "DT-00027-st37-2mm-5adet",
        }
        for (stem, q), want in cases.items():
            self.assertEqual(core.override_qty(stem, q), (want, None), stem)

    def test_override_qty_no_qty_keeps_name(self):
        for stem in ("Dt00027-st37-2mm", "Dt00027", "civata-sablonu"):
            new, warn = core.override_qty(stem, 8)
            self.assertEqual(new, stem)
            self.assertIsNotNone(warn)

    def test_parse_plate(self):
        pp, pk = core.parse_plate, core.plate_key
        self.assertEqual(pp("PR-3262-stnpsl304-2mm-2adet..DXF"), ("stnpsl304", "2"))
        self.assertEqual(pp("AS-3093-ST37-2MM-2ADET.dxf"), ("st37", "2"))
        self.assertEqual(pp("PR-6001-dkp-1.5mm-4adet.dxf"), ("dkp", "1,5"))
        self.assertEqual(pp("DT-00027_al5754_3mm_1adet.dxf"), ("al5754", "3"))
        self.assertIsNone(pp("civata-sablonu.dxf"))
        self.assertEqual(pk("PR-6001-dkp-1,5mm-4adet.dxf"), "dkp-1,5mm")
        self.assertEqual(pk("FE-4010-epdm-4adet.dxf", [("FE-", "Fitil Kesiti")]), "Fitil Kesiti")
        self.assertEqual(pk("civata-sablonu.dxf"), core.PLATE_UNKNOWN)

    def test_parse_link(self):
        p = core.parse_odoo_link
        self.assertIsNone(p("AS-3050"))
        self.assertEqual(p("https://x.com/web#id=45&cids=1&model=product.template&view_type=form"),
                         ("product.template", 45))
        self.assertEqual(p("x.com/web#id=12&model=mrp.bom&view_type=form"), ("mrp.bom", 12))
        with self.assertRaises(core.ExportError):
            p("https://x.com/web#action=300&model=product.template&view_type=list")


class TestExport(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.odoo = FakeOdoo()

    def export(self, **kw):
        out = os.path.join(self.tmp, "AS-0001")
        return core.run_export(self.odoo, 1, "AS-0001", out, log=quiet, **kw), out

    def files(self, out, folder):
        p = os.path.join(out, folder)
        return sorted(os.listdir(p)) if os.path.isdir(p) else []

    def test_tree_quantities(self):
        ex = core.BomExplorer(self.odoo)
        ex.load_tree([1])
        rows = ex.flatten([1], 3)
        tot = {}
        for r in rows:
            tot[r["code"]] = tot.get(r["code"], 0) + r["total"]
        self.assertEqual(tot["PR-3262"], 6)      # 3 x 1 x 2
        self.assertEqual(tot["CIV-0820"], 72)        # 3x16 + 3x1x8
        self.assertEqual(tot["SM-0001"], 10.5)       # 3 x 3.5 m

    def test_file_names(self):
        res, out = self.export()
        pdfs, dxfs, igs = self.files(out, "PDF"), self.files(out, "DXF"), self.files(out, "IGS")
        # PDF = sadece iç referans
        self.assertIn("AS-3093.pdf", pdfs)
        self.assertIn("AS-3050.pdf", pdfs)
        self.assertFalse(any("kapak" in f for f in pdfs))
        # DXF: sadece adet değişir, uzantı ve kod aynen kalır
        self.assertIn("PR-3262-stnpsl304-2mm-2adet..DXF", dxfs)   # 1 x 2 = 2
        self.assertIn("AS-3093-st37-2mm-2adet.dxf", dxfs)
        # FE- / AE- kesitlerine dokunulmaz (montaj adedi farklı olsa da)
        self.assertIn("FE-4010-epdm-4adet.dxf", dxfs)
        self.assertIn("AE-0501-4adet.dxf", dxfs)
        # adsız IGS içerikten bulunur, parça koduyla kaydedilir; adlı IGS adı korunur
        self.assertEqual(igs, ["PR-4020.igs", "PR-7001-40x40x3mm L1500.igs", "PR-7002-@60x4_L1200.igs"])
        self.assertTrue(os.path.exists(res["xlsx"]))

    def test_categories_in_result(self):
        res, _ = self.export()
        cats = res["stats"]["categories"]
        self.assertEqual(cats["Sac/Plaka"]["cesit"], 3)            # 3262, 3093, 6001 (M6 adına rağmen)
        self.assertEqual(cats["Boru/Profil"]["cesit"], 3)    # profil, boru, adsız IGS
        self.assertEqual(cats["Boru/Profil"]["kontrol"], 1)
        self.assertEqual(cats["Fitil Kesiti"]["cesit"], 1)
        self.assertEqual(cats["Alüminyum Profil"]["cesit"], 1)
        self.assertEqual(cats["Bağlantı Elemanları"]["kontrol"], 2)   # somun + rulman tahmin, cıvata Odoo
        self.assertEqual(cats["Kategori Yok"]["cesit"], 4)          # kurala uymayanlar
        self.assertEqual(cats["Kategori Yok"]["kontrol"], 0)
        self.assertEqual(list(cats)[-1], "Kategori Yok")
        self.assertNotIn("Elektrik/Elektronik", cats)

    def test_excel_sheets_and_links(self):
        from openpyxl import load_workbook
        res, _ = self.export(image_cache=os.path.join(self.tmp, "cache"))
        wb = load_workbook(res["xlsx"])
        for name in ["Özet", "BOM Listesi", "Sac-Plaka", "Boru-Profil", "Bağlantı Elemanları", "Kategori Yok",
                     "Kontrol Gereken", "Eksik PDF"]:
            self.assertIn(name, wb.sheetnames)
        sac = wb["Sac-Plaka"]
        hdr = [c.value for c in sac[1]]
        self.assertEqual(hdr[3:6], ["Plaka", "Malzeme", "Kalınlık (mm)"])
        plates = [sac.cell(row=i, column=4).value for i in range(2, sac.max_row + 1)]
        self.assertEqual(plates, sorted(plates))
        self.assertIn("stnpsl304-2mm", plates)
        self.assertEqual(sac.cell(row=2, column=7).alignment.horizontal, "center")
        ws = wb["BOM Listesi"]
        self.assertTrue(ws["D2"].hyperlink.target.startswith("https://odoo.test/web#id=1001"))
        if importlib.util.find_spec("PIL"):
            self.assertGreater(len(ws._images), 0)

    def test_missing_pdf_sheet(self):
        from openpyxl import load_workbook
        t = next(t for t in self.odoo.T["product.template"] if t["default_code"] == "AS-3050")
        t["worksheet"] = t["worksheet_file_name"] = False            # montajın PDF'i yok
        next(p for p in self.odoo.T["product.product"] if p["id"] == 2)["worksheet_other"] = False
        res, _ = self.export(want={"BOM"})
        ws = load_workbook(res["xlsx"])["Eksik PDF"]
        rows = [(r[0], r[2]) for r in ws.iter_rows(min_row=2, values_only=True)]
        self.assertEqual(rows[0], ("AS-3050", "Montaj"))              # montajlar önce
        codes = [r[0] for r in rows]
        self.assertIn("PR-5002", codes)                               # freze/tornalık, PDF yok
        self.assertIn("PR-6001", codes)                               # sac, PDF yok
        self.assertNotIn("BE-0101", codes)                            # bağlantı elemanı aranmaz
        self.assertEqual(res["stats"]["missing_pdf"], len(rows))

    def test_missing_pdf_excludes_standard_parts(self):
        from openpyxl import load_workbook
        res, _ = self.export(want={"BOM"})
        codes = [r[0] for r in load_workbook(res["xlsx"])["Eksik PDF"].iter_rows(min_row=2, values_only=True)]
        for c in ("CIV-0820", "BE-0101", "BE-0201", "SM-0001", "SM-0002", "FE-4010", "AE-0501"):
            self.assertNotIn(c, codes)
        self.assertIn("PR-7002", codes)        # boru, PDF yok

    def test_section_columns(self):
        from openpyxl import load_workbook
        res, _ = self.export(want={"BOM"}, qty=2)
        wb = load_workbook(res["xlsx"])
        ws = wb["Boru-Profil"]
        self.assertEqual([c.value for c in ws[1]][3:8], ["Tür", "Kesit", "Boy (mm)", "Toplam Miktar", "Toplam Boy (m)"])
        rows = {r[1]: r[3:8] for r in ws.iter_rows(min_row=2, values_only=True)}
        self.assertEqual(rows["PR-7001"], ("Profil", "40x40x3", 1500, 8, 12))
        self.assertEqual(rows["PR-7002"], ("Boru", "Ø60x4", 1200, 4, 4.8))
        summary = [r for r in wb["Özet"].iter_rows(values_only=True) if r[0] == "Ø60x4"]
        self.assertEqual(summary[0][:5], ("Ø60x4", "Boru", 1, 4, 4.8))

    def test_hierarchy_colors(self):
        from openpyxl import load_workbook
        res, _ = self.export(want={"BOM"})
        ws = load_workbook(res["xlsx"])["BOM Listesi"]
        color = {r[1].value: r[2].fill.fgColor.rgb[-6:] for r in ws.iter_rows(min_row=2) if r[1].value is not None
                 and r[4].value and r[4].value.strip() in ("Örnek Durak Komple", 'Örnek Durak 74" Dijital Ünite Modülü')}
        self.assertEqual(color[0], core.ASM_LEVEL_COLORS[0])
        self.assertEqual(color[1], core.ASM_LEVEL_COLORS[1])
        part = next(r for r in ws.iter_rows(min_row=2) if r[3].value == "PR-5002")
        self.assertEqual(part[2].fill.fgColor.rgb[-6:], core.PART_COLOR)

    def test_manual_override_export(self):
        from openpyxl import load_workbook
        from siniflandirma import Classifier
        c = Classifier(overrides={"PR-5002": "Freze / Tornalık", "EL-0074": "Elektrik/Elektronik"})
        res, _ = self.export(want={"BOM"}, classifier=c)
        wb = load_workbook(res["xlsx"])
        codes = lambda n: [r[1] for r in wb[n].iter_rows(min_row=2, values_only=True)]  # noqa: E731
        self.assertIn("PR-5002", codes("Freze - Tornalık"))
        self.assertIn("EL-0074", codes("Elektrik-Elektronik"))
        self.assertNotIn("PR-5002", codes("Kategori Yok"))

    def test_image_cache_reused(self):
        cache = os.path.join(self.tmp, "cache")
        self.export(image_cache=cache)
        self.odoo.calls.clear()
        self.export(image_cache=cache)
        full_image_reads = [c for c in self.odoo.calls if "image_128" in c[2] and not c[3]]
        self.assertEqual(full_image_reads, [])

    def test_dxf_plate_subfolders(self):
        _, out = self.export(dxf_by_plate=True)
        dxf = os.path.join(out, "DXF")
        self.assertEqual(sorted(os.listdir(dxf)), ["Alüminyum Profil", "Fitil Kesiti", "dkp-1,5mm", "st37-2mm",
                                                   "stnpsl304-2mm"])
        self.assertEqual(os.listdir(os.path.join(dxf, "stnpsl304-2mm")), ["PR-3262-stnpsl304-2mm-2adet..DXF"])
        self.assertEqual(os.listdir(os.path.join(dxf, "Fitil Kesiti")), ["FE-4010-epdm-4adet.dxf"])

    def test_qty_multiplier(self):
        _, out = self.export(qty=5)
        self.assertIn("PR-3262-stnpsl304-2mm-10adet..DXF", self.files(out, "DXF"))
        self.assertIn("FE-4010-epdm-4adet.dxf", self.files(out, "DXF"))

    def test_variant_copy_skipped(self):
        _, out = self.export()
        self.assertEqual([f for f in self.files(out, "PDF") if f.startswith("AS-3050")],
                         ["AS-3050.pdf"])

    def test_bom_only_reads_only_nameless_files(self):
        # Sadece BOM istense de, adı olmayan dosyaların türü (sınıflandırma için) içerikten bulunur.
        # Örnek veride tek adsız dosya var (PR-4020 IGS); başka dosya içeriği okunmamalı.
        self.export(want={"BOM"})
        self.assertEqual(self.odoo.content_reads(), 1)

    def test_one_read_per_file(self):
        res, out = self.export()
        n_files = sum(res["counts"].values())
        self.assertEqual(self.odoo.content_reads(), n_files)


class TestOrderAndSelection(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.odoo = FakeOdoo()

    def dxfs(self, out):
        p = os.path.join(out, "DXF")
        return sorted(os.listdir(p)) if os.path.isdir(p) else []

    def test_resolve_order(self):
        src = core.resolve_source(self.odoo, "so2366")
        self.assertEqual(src["kind"], "order")
        self.assertEqual(src["label"], "SO2366")
        self.assertEqual(src["tops"], [(1, 2.0), (2, 1.0)])          # bölüm ve hizmet satırı atlanır
        self.assertIn("model=sale.order", src["url"])
        link = core.resolve_source(self.odoo, "https://odoo.test/web#id=1&model=sale.order&view_type=form")
        self.assertEqual(link["tops"], src["tops"])
        self.assertEqual(core.resolve_source(self.odoo, "AS-3050")["kind"], "product")
        with self.assertRaises(core.ExportError):
            core.resolve_source(self.odoo, "SO9999")

    def test_order_export(self):
        src = core.resolve_source(self.odoo, "SO2366")
        out = os.path.join(self.tmp, "SO2366")
        an = core.analyze(self.odoo, None, src["label"], source=src, log=quiet)
        self.assertEqual([r["code"] for r in an.rows if r["level"] == 0], ["AS-0001", "AS-3050"])
        self.assertEqual(an.info(1)["parent"], "SO2366")
        res = core.run_export(self.odoo, None, src["label"], out, want={"DXF", "BOM"}, analysis=an, log=quiet)
        self.assertIn("PR-3262-stnpsl304-2mm-6adet..DXF", self.dxfs(out))     # 2x1x2 + 1x2
        from openpyxl import load_workbook
        wb = load_workbook(res["xlsx"])
        self.assertEqual(wb["Özet"].cell(row=1, column=1).value, "Sınıf")
        vals = [c.value for row in wb["Özet"].iter_rows() for c in row]
        self.assertIn("Sipariş", vals)

    def test_excluded_subtree(self):
        an = core.analyze(self.odoo, 1, "AS-0001", log=quiet)
        pos = {r["code"]: r["pos"] for r in an.all_rows if r["level"] <= 1}
        an.set_excluded({pos["AS-3050"]})
        self.assertNotIn(3, an.agg)                                   # PR-3262 yalnızca AS-3050 altında
        self.assertEqual(an.agg[7]["total"], 16)                      # cıvata: yalnızca üst montajdaki 16
        self.assertIn(3, an.full_agg)
        out = os.path.join(self.tmp, "sec")
        res = core.run_export(self.odoo, 1, "AS-0001", out, want={"DXF", "BOM"}, analysis=an, log=quiet)
        self.assertFalse(any(f.startswith("PR-3262") for f in self.dxfs(out)))
        self.assertIn("FE-4010-epdm-4adet.dxf", self.dxfs(out))
        from openpyxl import load_workbook
        codes = [c.value for c in load_workbook(res["xlsx"])["BOM Listesi"]["D"][1:]]
        self.assertNotIn("PR-3262", codes)
        self.assertIn("AS-0001", codes)

    def test_excluded_kept_on_qty_change(self):
        an = core.analyze(self.odoo, 1, "AS-0001", log=quiet)
        leaf = next(r["pos"] for r in an.all_rows if r["code"] == "FE-4010")
        an.set_excluded({leaf})
        out = os.path.join(self.tmp, "q")
        res = core.run_export(self.odoo, 1, "AS-0001", out, want={"DXF"}, qty=2, analysis=an, log=quiet)
        self.assertEqual(res["analysis"].excluded, {leaf})
        self.assertNotIn("FE-4010-epdm-4adet.dxf", self.dxfs(out))

    def test_nothing_selected(self):
        an = core.analyze(self.odoo, 1, "AS-0001", log=quiet)
        an.set_excluded({"1"})
        with self.assertRaises(core.ExportError):
            core.run_export(self.odoo, 1, "AS-0001", os.path.join(self.tmp, "x"), want={"BOM"}, analysis=an,
                            log=quiet)


class TestCustomAssembly(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.odoo = FakeOdoo()

    def build(self, *items):
        entries = []
        for text, n in items:
            new, _ = core.expand_entries(self.odoo, text, n)
            entries = core.merge_entries(entries, new)
        return entries

    def test_entries(self):
        e = self.build(("AS-3050", 2), ("SO2366", 1), ("AS-3050", 1))
        self.assertEqual([(x["pid"], x["qty"], x["origin"]) for x in e],
                         [(2, 3, ""), (1, 2.0, "SO2366"), (2, 1.0, "SO2366")])

    def test_custom_export(self):
        e = self.build(("AS-3050", 2), ("PR-7001", 5))
        src = core.custom_source("Yeni Montaj 1", e, "2 kalem")
        an = core.analyze(self.odoo, None, src["label"], source=src, log=quiet)
        self.assertEqual([r["code"] for r in an.all_rows if r["level"] == 0], ["AS-3050", "PR-7001"])
        self.assertEqual(an.full_agg[3]["total"], 4)                 # 2 x 2
        out = os.path.join(self.tmp, src["label"])
        res = core.run_export(self.odoo, None, src["label"], out, want={"DXF", "BOM"}, analysis=an, log=quiet)
        self.assertIn("PR-3262-stnpsl304-2mm-4adet..DXF", sorted(os.listdir(os.path.join(out, "DXF"))))
        from openpyxl import load_workbook
        vals = [c.value for row in load_workbook(res["xlsx"])["Özet"].iter_rows() for c in row]
        self.assertIn("Özel Montaj", vals)

    def test_empty_custom(self):
        src = core.custom_source("Bos", [])
        an = core.analyze(self.odoo, None, "Bos", source=src, log=quiet)
        self.assertEqual(an.all_rows, [])
        with self.assertRaises(core.ExportError):
            core.run_export(self.odoo, None, "Bos", os.path.join(self.tmp, "b"), want={"BOM"}, analysis=an,
                            log=quiet)

    def test_explorer_reused(self):
        e = self.build(("AS-3050", 1))
        an = core.analyze(self.odoo, None, "M", source=core.custom_source("M", e), log=quiet)
        n_calls = len(self.odoo.calls)
        e[0]["qty"] = 4
        an2 = core.analyze(self.odoo, None, "M", source=core.custom_source("M", e), log=quiet, explorer=an.ex)
        self.assertEqual(len(self.odoo.calls), n_calls)              # adet değişimi Odoo'ya gitmez
        self.assertEqual(an2.full_agg[3]["total"], 8)
        self.assertEqual(len(an2.ex.atts[3]), len(an.ex.atts[3]))    # ekler tekrarlanmaz


if __name__ == "__main__":
    unittest.main()
