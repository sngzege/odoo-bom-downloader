# -*- coding: utf-8 -*-
"""
Parça sınıflandırma.

Sıra: Montaj > önek (FE-, AE-) > Sac (DXF) > Boru / Profil (IGS) > Odoo kategorisi >
ad kelimeleri (kontrol) > desenler (kontrol) > varsayılan (kontrol). Kurallar: kurallar.json.
"""
import json
import os
import re
import shutil
import sys

MONTAJ, KIT, SAC = "Montaj", "Kit", "Sac"
BORU, PROFIL, BORU_PROFIL = "Boru", "Profil", "Boru/Profil"
KAYNAK_BOM, KAYNAK_DOSYA, KAYNAK_ONEK, KAYNAK_ODOO, KAYNAK_TAHMIN = (
    "BOM", "Dosya", "Önek", "Odoo kategorisi", "Tahmin")
RULES_VERSION = 2
DEFAULT_PREFIXES = {"FE-": "Fitil Kesiti", "AE-": "Alüminyum Profil"}

_TR_CHARS = {"ı": "i", "İ": "i", "ş": "s", "Ş": "s", "ç": "c", "Ç": "c", "ğ": "g", "Ğ": "g",
             "ö": "o", "Ö": "o", "ü": "u", "Ü": "u", "â": "a", "î": "i", "×": "x"}
_TR = str.maketrans(dict(_TR_CHARS, I="i"))
_TR_RX = str.maketrans(_TR_CHARS)          # regex: büyük harf kaçışları korunur


def norm(text):
    """Küçük harf, Türkçe karakterler sadeleştirilmiş."""
    return (text or "").translate(_TR).lower()


def norm_rx(pattern):
    return pattern.translate(_TR_RX)


# --------------------------------------------------------------------------- #
#  IGS kesit ayrıştırma
# --------------------------------------------------------------------------- #
_N = r"\d+(?:[.,]\d+)?"
_X = r"\s*[x×*]\s*"
_L = rf"(?:[\s_\-]*L\s*=?\s*(?P<boy>{_N}))?"
PIPE_RE = re.compile(rf"[@Øø⌀]\s*(?P<a>{_N}){_X}(?P<b>{_N})(?:{_X}(?P<c>{_N}))?\s*(?:mm)?{_L}", re.IGNORECASE)
PROFILE_RE = re.compile(rf"(?<![\d.,])(?P<a>{_N}){_X}(?P<b>{_N}){_X}(?P<c>{_N})\s*(?P<mm>mm)?{_L}",
                        re.IGNORECASE)


def _num(v):
    return float(v.replace(",", ".")) if v else None


def _fmt(v):
    return f"{v:g}".replace(".", ",")


def parse_section(name):
    """IGS dosya adından kesit. '...40x40x3mm L1500' -> Profil, '...@60x4_L1500' -> Boru.
    Dönüş: {'tur', 'kesit', 'boy'} veya None."""
    stem = re.sub(r"\.+(igs|iges)$", "", (name or "").strip(), flags=re.IGNORECASE)
    pipes = list(PIPE_RE.finditer(stem))
    if pipes:
        m = pipes[-1]
        a, b, c, boy = _num(m["a"]), _num(m["b"]), _num(m["c"]), _num(m["boy"])
        if boy is None and c is not None:          # Ø dış x iç x boy
            boy, c = c, None
        kesit = f"Ø{_fmt(a)}x{_fmt(b)}" + (f"x{_fmt(c)}" if c is not None else "")
        return {"tur": BORU, "kesit": kesit, "boy": boy}
    profs = [m for m in PROFILE_RE.finditer(stem) if m["mm"] or m["boy"]]
    if profs:
        m = profs[-1]
        kesit = "x".join(_fmt(_num(m[k])) for k in "abc")
        return {"tur": PROFIL, "kesit": kesit, "boy": _num(m["boy"])}
    return None


# --------------------------------------------------------------------------- #
#  Kurallar
# --------------------------------------------------------------------------- #
def bundled_rules_path():
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "kurallar.json")


def _read(path):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def load_rules(user_path=None):
    """Kullanıcı dosyası, yoksa paketteki kurallar.json.
    Eski sürüm kullanıcı dosyası yedeklenir, paketteki kurallar kullanılır."""
    if user_path and os.path.isfile(user_path):
        try:
            data = _read(user_path)
        except (OSError, ValueError):
            data = None
        if data is not None and data.get("surum", 1) >= RULES_VERSION:
            return data
        try:
            shutil.copyfile(user_path, os.path.splitext(user_path)[0] + ".yedek.json")
        except OSError:
            pass
    p = bundled_rules_path()
    if os.path.isfile(p):
        return _read(p)
    return {"surum": RULES_VERSION, "on_ek_siniflari": dict(DEFAULT_PREFIXES), "kategoriler": {},
            "varsayilan_kategori": "Freze / Tornalık"}


class Classifier:
    def __init__(self, rules=None):
        self.rules = rules or load_rules()
        prefixes = self.rules.get("on_ek_siniflari")
        if prefixes is None:     # eski biçim
            prefixes = dict(DEFAULT_PREFIXES)
        self.prefixes = [(p, c) for p, c in prefixes.items() if p]
        self.default = self.rules.get("varsayilan_kategori", "Freze / Tornalık")
        self.cats = []      # [(ad, odoo_ifadeler, kelimeler, desenler)]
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
    def prefix_classes(self):
        return list(dict.fromkeys(c for _, c in self.prefixes))

    @property
    def order(self):
        """Sınıf sırası."""
        names = [SAC, BORU, PROFIL, BORU_PROFIL] + self.prefix_classes + [c[0] for c in self.cats]
        if self.default not in names:
            names.append(self.default)
        return list(dict.fromkeys(names))

    @property
    def manufactured(self):
        """Teknik resmi (PDF) aranan sınıflar."""
        return {SAC, BORU, PROFIL, BORU_PROFIL, self.default}

    def prefix_class(self, text):
        t = (text or "").upper()
        for p, c in self.prefixes:
            if t.startswith(p.upper()):
                return p, c
        return None

    def classify(self, name, odoo_categ="", has_bom=False, bom_type="normal", file_names=None,
                 code=""):
        """Dönüş: {'kategori', 'kaynak', 'neden', 'kontrol'}"""
        if has_bom:
            return self._r(KIT if bom_type == "phantom" else MONTAJ, KAYNAK_BOM, "Kendi BOM'u var")
        files = file_names or {}
        dxf, igs = files.get("DXF", []), files.get("IGS", [])

        hit = self.prefix_class(code)
        if not hit and dxf and all(self.prefix_class(n) for n in dxf):
            hit = self.prefix_class(dxf[0])
        if hit:
            return self._r(hit[1], KAYNAK_ONEK, f"Önek: {hit[0]}")
        if dxf:
            return self._r(SAC, KAYNAK_DOSYA, "DXF dosyası var")
        if igs:
            for n in igs:
                sec = parse_section(n)
                if sec:
                    return self._r(sec["tur"], KAYNAK_DOSYA, f"IGS kesit: {sec['kesit']}")
            return self._r(BORU_PROFIL, KAYNAK_DOSYA, "IGS adında kesit bilgisi yok", check=True)

        nc = norm(odoo_categ)
        for cname, odoo_words, _, _ in self.cats:
            for w in odoo_words:
                if w and w in nc:
                    return self._r(cname, KAYNAK_ODOO, f"Odoo kategorisi: {odoo_categ}")

        nn = norm(name)
        for idx in (2, 3):
            for cat in self.cats:
                for rx, label in cat[idx]:
                    m = rx.search(nn)
                    if m:
                        return self._r(cat[0], KAYNAK_TAHMIN, f"Ad eşleşmesi: {label or m.group(0).strip()}",
                                       check=True)
        return self._r(self.default, KAYNAK_TAHMIN, "Dosya ve ad eşleşmesi yok", check=True)

    @staticmethod
    def _r(cat, src, why, check=False):
        return {"kategori": cat, "kaynak": src, "neden": why, "kontrol": check}
