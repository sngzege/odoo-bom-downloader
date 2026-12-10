# -*- coding: utf-8 -*-
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from siniflandirma import Classifier, norm, parse_section  # noqa: E402

C = Classifier()
BE, SARF, ELK, YOK = "Bağlantı Elemanları", "Sarf Malzemeler", "Elektrik/Elektronik", "Kategori Yok"


def cls(name, categ="All / Genel", **kw):
    return C.classify(name, categ, **kw)


class TestNorm(unittest.TestCase):
    def test_turkish(self):
        self.assertEqual(norm("CIVATA"), "civata")
        self.assertEqual(norm("Cıvata"), "civata")
        self.assertEqual(norm("İNSERT ŞERİT"), "insert serit")


class TestPriority(unittest.TestCase):
    def test_assembly(self):
        self.assertEqual(cls("Durak", has_bom=True)["kategori"], "Montaj")
        self.assertEqual(cls("Kit", has_bom=True, bom_type="phantom")["kategori"], "Kit")

    def test_dxf_is_sheet_even_with_fastener_words(self):
        r = cls("M6 Somun Kaynak Sacı", file_names={"DXF": ["DR-1-dkp-1,5mm-4adet.dxf"]})
        self.assertEqual((r["kategori"], r["kontrol"]), ("Sac/Plaka", False))

    def test_prefix_classes(self):
        r = cls("Kapı Fitili", code="FE-4010", file_names={"DXF": ["FE-4010-epdm.dxf"]})
        self.assertEqual((r["kategori"], r["kontrol"]), ("Fitil Kesiti", False))
        self.assertEqual(cls("Çerçeve", code="AE-0501")["kategori"], "Alüminyum Profil")
        self.assertEqual(cls("Kesit", code="X-1", file_names={"DXF": ["ae-0501.DXF"]})["kategori"],
                         "Alüminyum Profil")

    def test_igs_profile_and_pipe(self):
        r = cls("Dikme", file_names={"IGS": ["PR-1-40x40x3mm L1500.igs"]})
        self.assertEqual((r["kategori"], r["kontrol"]), ("Boru/Profil", False))
        self.assertEqual(cls("Boru", file_names={"IGS": ["PR-2-@60x4_L1500.igs"]})["neden"], "IGS boru: Ø60x4")
        r = cls("Boru", file_names={"IGS": ["x.igs"]})
        self.assertEqual((r["kategori"], r["kontrol"]), ("Boru/Profil", True))

    def test_parse_section(self):
        ps = parse_section
        self.assertEqual(ps("PR-1-40x40x3mm L1500.igs"), {"tur": "Profil", "kesit": "40x40x3", "boy": 1500})
        self.assertEqual(ps("PR-1-80x40x2,5mm_L600.IGS"), {"tur": "Profil", "kesit": "80x40x2,5", "boy": 600})
        self.assertEqual(ps("PR-2-@60x4_L1500.igs"), {"tur": "Boru", "kesit": "Ø60x4", "boy": 1500})
        self.assertEqual(ps("PR-3-Ø42,4x2 L900.igs"), {"tur": "Boru", "kesit": "Ø42,4x2", "boy": 900})
        self.assertEqual(ps("PR-4-@60x52x1500.igs"), {"tur": "Boru", "kesit": "Ø60x52", "boy": 1500})
        self.assertIsNone(ps("PR-5-taşıyıcı.igs"))
        self.assertIsNone(ps("PR-6-2x3x4.igs"))          # mm / L yoksa kesit sayılmaz

    def test_odoo_category_no_check(self):
        r = cls("Herhangi bir şey", "All / Bağlantı Elemanları")
        self.assertEqual((r["kategori"], r["kaynak"], r["kontrol"]), (BE, "Odoo kategorisi", False))
        r = cls("Çift taraflı bant", "All / Sarf Malzemeler")
        self.assertEqual((r["kategori"], r["kontrol"]), (SARF, False))


class TestFastenerGuess(unittest.TestCase):
    def assertCat(self, name, cat, check=True):
        r = cls(name)
        self.assertEqual(r["kategori"], cat, f"{name}: {r}")
        self.assertEqual(r["kontrol"], check, name)

    def test_metric(self):
        for n in ["Somun M8", "Allen Cıvata M10X30", "Paslanmaz Saplama M12", "M5 Pul",
                  "Gömme Başlı M6x16", "Vidalı Ayak M10", "Pullu Somun M10", "DIN 7991 M4x10",
                  "ISO 7380 M6×12", "Kelebek M8 x 25"]:
            self.assertCat(n, BE)

    def test_standard_words(self):
        for n in ["Rulman 6204 ZZ", "Perçin 4x10 Alü", "CIVATA 8.8 GALVANIZ", "Setskur",
                  "Dübel 8mm", "Segman Ø20", "Kopilya", "Bilya"]:
            self.assertCat(n, BE)

    def test_no_false_positive(self):
        # kod içindeki M5, 3+ haneli model numarası, 'pul' ile başlayan başka kelime
        for n in ["Kapak DR-M5 Plakası", "Model M200 Taşıyıcı", "Pulverize Kapak", "Pimli Kapak",
                  "Mil Ø20 Tornalı", "Kapak Burcu", "Ön Panel 1250 mm", "Örnek Tavan Plakası"]:
            self.assertNotEqual(cls(n)["kategori"], BE, n)


class TestOtherGuesses(unittest.TestCase):
    def test_consumables(self):
        for n in ["EPDM Fitil 10x5", "Kauçuk Şerit 20mm", "Conta U Profil", "Sünger Bant",
                  "Silikon Şeffaf", "Fırça Fitil"]:
            r = cls(n)
            self.assertEqual((r["kategori"], r["kontrol"]), (SARF, True), n)

    def test_electronics_only_from_odoo_category(self):
        # adından elektrik tahmini yapılmaz ('Led Montaj Askısı' sac olabilir)
        for n in ["Led Montaj Askısı", '74" LCD Ekran', "Güç Kaynağı 24V 10A", "Fan Kapağı"]:
            self.assertNotEqual(cls(n)["kategori"], ELK, n)
        r = cls("Herhangi", "All / Elektrik Malzemeleri")
        self.assertEqual((r["kategori"], r["kontrol"]), (ELK, False))

    def test_default_machined(self):
        r = cls("Mil Ø20 Tornalı")
        self.assertEqual((r["kategori"], r["kontrol"]), (YOK, False))

    def test_manual_override(self):
        c = Classifier(overrides={"pr-5002": "Freze / Tornalık"})
        r = c.classify("Kapak Burcu", "All / Genel", code="PR-5002")
        self.assertEqual((r["kategori"], r["kaynak"], r["kontrol"]), ("Freze / Tornalık", "Manuel", False))
        self.assertEqual(c.classify("Montaj", has_bom=True, code="PR-5002")["kategori"], "Montaj")
        self.assertEqual(c.order[:4], ["Boru/Profil", "Sac/Plaka", "Bağlantı Elemanları", "Sarf Malzemeler"])
        self.assertEqual(c.order[-1], "Kategori Yok")
        self.assertNotIn("Kategori Yok", c.assignable)

    def test_migrate_v2(self):
        import siniflandirma as sn
        d = sn.migrate({"surum": 2, "kategoriler": {"Bağlantı Elemanı": {"tam_kelime": ["pul"]}},
                        "varsayilan_kategori": "Freze / Tornalık"})
        self.assertEqual(list(d["kategoriler"]), ["Bağlantı Elemanları", "Freze / Tornalık"])
        self.assertEqual(d["varsayilan_kategori"], "Kategori Yok")

    def test_reason_text(self):
        self.assertIn("m6x16", cls("Gömme Başlı M6x16")["neden"].lower())
        self.assertIn("somun", cls("Somun M8")["neden"].lower())

    def test_keyword_beats_metric(self):
        self.assertEqual(cls("EPDM Kauçuk Ayak M8")["kategori"], SARF)   # kelime > metrik desen
        self.assertEqual(cls("Gömme Başlı M6x16")["kategori"], BE)

if __name__ == "__main__":
    unittest.main()
