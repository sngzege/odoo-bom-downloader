# -*- coding: utf-8 -*-
"""Çekirdek davranış testleri:  python -m pytest tests   (veya python -m unittest discover tests)"""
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
        # FE- profil kesitine dokunulmaz (montajda 4 adet olsa da adı aynı)
        self.assertIn("FE-80x40x3-4adet.dxf", dxfs)
        # adsız IGS içerikten bulunur, parça koduyla kaydedilir
        self.assertEqual(igs, ["PR-4020.igs"])
        self.assertTrue(os.path.exists(res["xlsx"]))

    def test_qty_multiplier(self):
        _, out = self.export(qty=5)
        self.assertIn("PR-3262-stnpsl304-2mm-10adet..DXF", self.files(out, "DXF"))
        self.assertIn("FE-80x40x3-4adet.dxf", self.files(out, "DXF"))

    def test_variant_copy_skipped(self):
        _, out = self.export()
        self.assertEqual([f for f in self.files(out, "PDF") if f.startswith("AS-3050")],
                         ["AS-3050.pdf"])

    def test_bom_only_reads_no_content(self):
        self.export(want={"BOM"})
        self.assertEqual(self.odoo.content_reads(), 0)

    def test_one_read_per_file(self):
        res, out = self.export()
        n_files = sum(res["counts"].values())
        self.assertEqual(self.odoo.content_reads(), n_files)


if __name__ == "__main__":
    unittest.main()
