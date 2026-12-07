# -*- coding: utf-8 -*-
"""
Parça sınıflandırma.

Öncelik sırası (ilk tutan kural kazanır):
  1. Montaj / Kit          kendi BOM'u var
  2. Sac                   DXF dosyası var
  3. Boru/Profil           IGS dosyası var veya DXF adı 'FE-' ile başlıyor
  4. Odoo kategorisi       ürün kategorisi kurallardaki bir ifadeyi içeriyor   (kesin, ⚠ yok)
  5. Ad tahmini            ad, kategorinin kelime/desenlerine uyuyor           (⚠ kontrol et)
  6. Varsayılan            hiçbiri değilse 'Talaşlı İmalat'                    (⚠ kontrol et)

Kurallar kurallar.json'dan okunur; kullanıcı kendi kopyasını düzenleyebilir.
"""
import json
import os
import re
import sys

MONTAJ, KIT, SAC, PROFIL = "Montaj", "Kit", "Sac", "Boru/Profil"
KAYNAK_BOM, KAYNAK_DOSYA, KAYNAK_ODOO, KAYNAK_TAHMIN = "BOM", "Dosya", "Odoo kategorisi", "Tahmin"

_TR_CHARS = {"ı": "i", "İ": "i", "ş": "s", "Ş": "s", "ç": "c", "Ç": "c", "ğ": "g", "Ğ": "g",
             "ö": "o", "Ö": "o", "ü": "u", "Ü": "u", "â": "a", "î": "i", "×": "x"}
_TR = str.maketrans(dict(_TR_CHARS, I="i"))
_TR_RX = str.maketrans(_TR_CHARS)          # desenler: \S, \D gibi büyük harf kaçışlar bozulmasın


def norm(text):
    """Küçük harf + Türkçe karakter sadeleştirme: 'CIVATA', 'Cıvata', 'cıvata' -> 'civata'."""
    return (text or "").translate(_TR).lower()


def norm_rx(pattern):
    return pattern.translate(_TR_RX)


def bundled_rules_path():
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "kurallar.json")


def load_rules(user_path=None):
    """Önce kullanıcının dosyası, yoksa programla gelen kurallar.json."""
    for p in (user_path, bundled_rules_path()):
        if p and os.path.isfile(p):
            with open(p, encoding="utf-8") as fh:
                return json.load(fh)
    return {"profil_dxf_on_ekleri": ["FE-"], "kategoriler": {}, "varsayilan_kategori": "Talaşlı İmalat"}


class Classifier:
    def __init__(self, rules=None):
        self.rules = rules or load_rules()
        self.profile_prefixes = [norm(p) for p in self.rules.get("profil_dxf_on_ekleri", ["FE-"])]
        self.default = self.rules.get("varsayilan_kategori", "Talaşlı İmalat")
        self.cats = []      # [(ad, odoo_ifadeler, [(derlenmiş desen, açıklama)])]
        for name, r in self.rules.get("kategoriler", {}).items():
            words, rxs = [], []
            for w in r.get("tam_kelime", []):
                words.append((re.compile(rf"(?<![a-z0-9]){re.escape(norm(w))}(?![a-z0-9])"), w))
            for w in r.get("kelime_baslangici", []):
                words.append((re.compile(rf"(?<![a-z0-9]){re.escape(norm(w))}"), w))
            for rx in r.get("regex", []):
                rxs.append((re.compile(norm_rx(rx), re.IGNORECASE), None))
            self.cats.append((name, [norm(x) for x in r.get("odoo_kategori", [])], words, rxs))

    @property
    def order(self):
        """Excel sayfa / filtre sırası."""
        names = [SAC, PROFIL] + [c[0] for c in self.cats]
        if self.default not in names:
            names.append(self.default)
        return names

    def classify(self, name, odoo_categ="", has_bom=False, bom_type="normal", file_names=None,
                 has_dxf=False, has_igs=False):
        """Dönüş: {'kategori', 'kaynak', 'neden', 'kontrol'}"""
        if has_bom:
            return self._r(KIT if bom_type == "phantom" else MONTAJ, KAYNAK_BOM, "Kendi BOM'u var")
        dxf_names = [n for n in (file_names or {}).get("DXF", [])]
        if has_dxf or dxf_names:
            if dxf_names and all(any(norm(n).startswith(p) for p in self.profile_prefixes)
                                 for n in dxf_names):
                return self._r(PROFIL, KAYNAK_DOSYA, "DXF adı profil kesiti (FE-)")
            return self._r(SAC, KAYNAK_DOSYA, "DXF dosyası var")
        if has_igs or (file_names or {}).get("IGS"):
            return self._r(PROFIL, KAYNAK_DOSYA, "IGS dosyası var")

        nc = norm(odoo_categ)
        for cname, odoo_words, _, _ in self.cats:
            for w in odoo_words:
                if w and w in nc:
                    return self._r(cname, KAYNAK_ODOO, f"Odoo kategorisi: {odoo_categ}")

        # önce kelimeler (tüm kategorilerde), sonra desenler: 'Konnektör M12' -> elektrik
        nn = norm(name)
        for idx in (2, 3):
            for cat in self.cats:
                for rx, label in cat[idx]:
                    m = rx.search(nn)
                    if m:
                        hit = label or m.group(0).strip()
                        return self._r(cat[0], KAYNAK_TAHMIN, f"Adında '{hit}' geçiyor", check=True)
        return self._r(self.default, KAYNAK_TAHMIN,
                       "DXF/IGS yok, standart parça değil — tornalık/frezelik olabilir", check=True)

    @staticmethod
    def _r(cat, src, why, check=False):
        return {"kategori": cat, "kaynak": src, "neden": why, "kontrol": check}
