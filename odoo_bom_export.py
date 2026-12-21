#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Odoo 15 ürün ağacı ve teknik dosya dışa aktarımı (çekirdek + komut satırı).

  python odoo_bom_export.py --kesif <iç referans>
  python odoo_bom_export.py --urun <iç referans> [--adet N] [--zip]

Bağlantı: --url --db --user --key veya ODOO_URL, ODOO_DB, ODOO_USER, ODOO_KEY.
"""

__version__ = "0.6.0"

import argparse
import base64
import getpass
import os
import re
import shutil
import sys
import urllib.parse
import xmlrpc.client
from collections import OrderedDict, defaultdict
from datetime import datetime

EXT_MAP = OrderedDict([
    (".pdf", "PDF"),
    (".dxf", "DXF"),
    (".igs", "IGS"),
    (".iges", "IGS"),
])
FOLDERS = list(OrderedDict.fromkeys(EXT_MAP.values()))  # ['PDF','DXF','IGS']
MIME_MAP = {"application/pdf": ".pdf"}

PRODUCT_FIELDS = ["id", "default_code", "name", "product_tmpl_id", "uom_id", "categ_id"]
BOM_FIELDS = ["id", "product_tmpl_id", "product_id", "product_qty", "product_uom_id",
              "type", "code", "sequence"]
LINE_FIELDS = ["id", "bom_id", "product_id", "product_qty", "product_uom_id", "sequence"]
ATT_FIELDS = ["id", "name", "mimetype", "res_model", "res_id", "create_date", "file_size"]

CHUNK = 200

# Hiyerarşi renkleri (Excel ve arayüz): montaj seviyesi koyudan açığa, parça soluk sarı
ASM_LEVEL_COLORS = ["9DC3E6", "BDD7EE", "DDEBF7", "EAF3FB", "F3F8FD"]
PART_COLOR = "FFF8D6"


def level_color(level, is_leaf):
    if is_leaf:
        return PART_COLOR
    return ASM_LEVEL_COLORS[min(level, len(ASM_LEVEL_COLORS) - 1)]


class ExportError(Exception):
    """Kullanıcıya gösterilen hata."""


# --------------------------------------------------------------------------- #
#  Odoo bağlantısı
# --------------------------------------------------------------------------- #
class Odoo:
    def __init__(self, url, db, user, key, lang=None):
        url = (url or "").strip()
        if not url:
            raise ExportError("Odoo adresi boş. Ayarlar'dan gir.")
        if not re.match(r"^https?://", url):
            url = "https://" + url
        p = urllib.parse.urlsplit(url)
        self.url = f"{p.scheme}://{p.netloc}"          # sadece domain kısmı
        self.key = key
        self.ctx = {"lang": lang} if lang else {}
        try:
            if not db:
                dbs = xmlrpc.client.ServerProxy(f"{self.url}/xmlrpc/2/db", allow_none=True).list()
                if len(dbs) != 1:
                    raise ExportError("Veritabanı adı otomatik bulunamadı, Ayarlar'a elle yaz. "
                                      f"Bulunanlar: {', '.join(dbs) or '-'}")
                db = dbs[0]
            self.db = db
            common = xmlrpc.client.ServerProxy(f"{self.url}/xmlrpc/2/common", allow_none=True)
            self.uid = common.authenticate(db, user, key, {})
        except ExportError:
            raise
        except xmlrpc.client.Fault as e:
            raise ExportError(f"Odoo hatası: {e.faultString.strip().splitlines()[-1]}")
        except Exception as e:  # ağ, DNS, SSL...
            raise ExportError(f"Odoo'ya bağlanılamadı ({self.url}): {e}")
        if not self.uid:
            raise ExportError("Odoo girişi başarısız: kullanıcı, şifre / API anahtarı veya veritabanı hatalı.")
        self.models = xmlrpc.client.ServerProxy(f"{self.url}/xmlrpc/2/object", allow_none=True)

    def call(self, model, method, *args, **kw):
        if self.ctx:
            kw.setdefault("context", self.ctx)
        return self.models.execute_kw(self.db, self.uid, self.key, model, method, list(args), kw)

    def search_read(self, model, domain, fields, **kw):
        return self.call(model, "search_read", domain, fields=fields, **kw)

    def read(self, model, ids, fields, ctx=None):
        out = []
        ids = list(ids)
        kw = {"context": dict(self.ctx, **ctx)} if ctx else {}
        for i in range(0, len(ids), CHUNK):
            out += self.call(model, "read", ids[i:i + CHUNK], fields=fields, **kw)
        return out


# --------------------------------------------------------------------------- #
#  Yardımcılar
# --------------------------------------------------------------------------- #
def m2o_id(v):
    return v[0] if isinstance(v, (list, tuple)) and v else (v or False)


def m2o_name(v):
    return v[1] if isinstance(v, (list, tuple)) and len(v) > 1 else ""


def fmt_qty(q):
    return f"{q:g}"


def safe_name(s):
    s = re.sub(r'[\\/:*?"<>|\r\n\t]+', "_", str(s)).strip(" .")
    return s or "dosya"


def file_ext(att):
    if att.get("ext"):
        return att["ext"]
    name = (att.get("name") or "").lower()
    for ext in sorted(EXT_MAP, key=len, reverse=True):
        if name.endswith(ext):
            return ext
    return att.get("hint") or MIME_MAP.get(att.get("mimetype") or "")


IMAGE_FIELD_RE = re.compile(r"^(image_|image_variant_|avatar_)")


def field_hint(field_name):
    """Alan adından dosya türü (dosya adı yoksa)."""
    f = field_name.lower()
    if "dxf" in f:
        return ".dxf"
    if "igs" in f or "iges" in f:
        return ".igs"
    return None


def sniff_ext(raw):
    """İçerikten dosya türü."""
    if raw[:4] == b"%PDF":
        return ".pdf"
    if raw[:18] == b"AutoCAD Binary DXF":
        return ".dxf"
    head = raw[:4000].decode("latin-1", "replace")
    if re.match(r"\s*0\s*\r?\n\s*SECTION", head) or re.match(r"\s*999\s*\r?\n", head):
        return ".dxf"
    first = head.splitlines()[0] if head else ""
    if len(first) >= 73 and first[72] == "S":
        return ".igs"
    return None


def fetch_data(odoo, att):
    """Dosyanın base64 içeriği."""
    if att.get("_data"):
        return att["_data"]
    if att.get("field"):
        r = odoo.read(att["model"], [att["res_id"]], [att["field"]])
        return r[0].get(att["field"]) if r else None
    r = odoo.read("ir.attachment", [att["id"]], ["datas"])
    return r[0].get("datas") if r else None


# --------------------------------------------------------------------------- #
#  BOM ağacı
# --------------------------------------------------------------------------- #
class BomExplorer:
    def __init__(self, odoo, extra_fields=(), chatter=False):
        self.o = odoo
        self.extra_fields = list(extra_fields)
        self.chatter = chatter
        self.unknown = defaultdict(list)    # türü indirmeden anlaşılamayan dosyalar
        self.file_fields = None
        self.products = {}      # product.product id -> dict
        self.bom_of = {}        # product.product id -> bom dict | None
        self.lines = {}         # bom id -> [line dict]
        self.atts = defaultdict(list)   # product.product id -> [att dict]
        self._att_done = set()          # ekleri okunmuş ürünler

    # ---- toplu okuma (az RPC çağrısı için) ----
    def ensure_products(self, pids):
        missing = [p for p in set(pids) if p not in self.products]
        if not missing:
            return
        for p in self.o.read("product.product", missing, PRODUCT_FIELDS):
            self.products[p["id"]] = p

    def ensure_boms(self, pids):
        missing = [p for p in set(pids) if p not in self.bom_of]
        if not missing:
            return
        found = {}
        # 1) varyanta özel BOM
        for b in self.o.search_read("mrp.bom", [("product_id", "in", missing)],
                                    BOM_FIELDS, order="sequence, id"):
            found.setdefault(m2o_id(b["product_id"]), b)
        # 2) şablon BOM (product_id boş)
        rest = [p for p in missing if p not in found]
        if rest:
            tmpl_to_pids = defaultdict(list)
            for p in rest:
                tmpl_to_pids[m2o_id(self.products[p]["product_tmpl_id"])].append(p)
            by_tmpl = {}
            for b in self.o.search_read("mrp.bom",
                                        [("product_tmpl_id", "in", list(tmpl_to_pids)),
                                         ("product_id", "=", False)],
                                        BOM_FIELDS, order="sequence, id"):
                by_tmpl.setdefault(m2o_id(b["product_tmpl_id"]), b)
            for t, ps in tmpl_to_pids.items():
                for p in ps:
                    if t in by_tmpl:
                        found[p] = by_tmpl[t]
        for p in missing:
            self.bom_of[p] = found.get(p)

    def ensure_lines(self, bom_ids):
        missing = [b for b in set(bom_ids) if b not in self.lines]
        if not missing:
            return
        for b in missing:
            self.lines[b] = []
        for ln in self.o.search_read("mrp.bom.line", [("bom_id", "in", missing)],
                                     LINE_FIELDS, order="sequence, id"):
            self.lines[m2o_id(ln["bom_id"])].append(ln)

    def load_tree(self, top_pids):
        """Ağacı seviye seviye okur."""
        frontier, seen = list(top_pids), set()
        while frontier:
            self.ensure_products(frontier)
            self.ensure_boms(frontier)
            seen.update(frontier)
            bom_ids = [self.bom_of[p]["id"] for p in frontier if self.bom_of[p]]
            self.ensure_lines(bom_ids)
            nxt = set()
            for b in bom_ids:
                for ln in self.lines[b]:
                    pid = m2o_id(ln["product_id"])
                    if pid and pid not in seen:
                        nxt.add(pid)
            frontier = list(nxt)

    def discover_file_fields(self):
        """[(model, binary alan, dosya adı alanı | None, etiket)]"""
        if self.file_fields is not None:
            return self.file_fields
        attrs = ["type", "string", "related"]
        tf = self.o.call("product.template", "fields_get", attributes=attrs)
        pf = self.o.call("product.product", "fields_get", attributes=attrs)

        def is_file(name, f):
            return f.get("type") == "binary" and not IMAGE_FIELD_RE.match(name)

        def name_field(fields, b):
            cands = [b + "_file_name", b + "_filename", b + "_name", b + "_fname"]
            if b.endswith("_other"):
                cands.append(b[:-len("_other")] + "_file_name_other")
            for c in cands:
                if fields.get(c, {}).get("type") == "char":
                    return c
            return None

        out = [("product.template", n, name_field(tf, n), f.get("string"))
               for n, f in sorted(tf.items()) if is_file(n, f)]
        # varyanta özgü alanlar (şablondan gelenler ve 'related' kopyalar hariç)
        out += [("product.product", n, name_field(pf, n), f.get("string"))
                for n, f in sorted(pf.items())
                if is_file(n, f) and n not in tf and not f.get("related")]
        self.file_fields = out
        return out

    def load_attachments(self):
        """Yalnızca ekleri henüz okunmamış ürünler için çalışır."""
        pids = [p for p in self.products if p not in self._att_done]
        if not pids:
            return
        self._att_done.update(pids)
        tmpl_to_pids = defaultdict(list)
        for p in pids:
            tmpl_to_pids[m2o_id(self.products[p]["product_tmpl_id"])].append(p)
        tids = list(tmpl_to_pids)
        seen = set()

        tmpl_sizes = defaultdict(set)   # pid -> şablon dosyalarının boyutları

        def add(att, targets):
            ext = file_ext(att)
            for p in targets:
                key = (p, att["id"])
                if key in seen:
                    continue
                seen.add(key)
                if att.get("model") == "product.template" and att.get("size"):
                    tmpl_sizes[p].add(att["size"])
                elif att.get("model") == "product.product" and att.get("size") in tmpl_sizes[p]:
                    continue        # varyant alanı şablondaki dosyanın kopyası -> atla
                if ext:
                    self.atts[p].append(att)
                elif att.get("field"):
                    self.unknown[p].append(att)

        # a) ürün kartındaki dosya alanları (worksheet, x_studio_dxf_..., vb.)
        by_model = defaultdict(list)
        for model, fld, nfld, label in self.discover_file_fields():
            by_model[model].append((fld, nfld, label))
        for model, flds in by_model.items():
            ids = tids if model == "product.template" else pids
            if not ids:
                continue
            read_fields = [f for f, _, _ in flds] + [n for _, n, _ in flds if n]
            for rec in self.o.read(model, ids, read_fields, ctx={"bin_size": True}):
                targets = tmpl_to_pids[rec["id"]] if model == "product.template" else [rec["id"]]
                for fld, nfld, label in flds:
                    if not rec.get(fld):
                        continue
                    add({"id": f"{model}:{rec['id']}:{fld}", "model": model, "res_id": rec["id"],
                         "field": fld, "label": label, "name": (rec.get(nfld) if nfld else "") or "",
                         "hint": field_hint(fld), "size": rec.get(fld), "create_date": ""},
                        targets)

        # b) sohbet / ek kayıtları (isteğe bağlı)
        if self.chatter:
            for model, ids, tgt in (("product.product", pids, lambda rid: [rid]),
                                    ("product.template", tids, lambda rid: tmpl_to_pids[rid])):
                for i in range(0, len(ids), CHUNK):
                    for a in self.o.search_read("ir.attachment",
                                                [("res_model", "=", model),
                                                 ("res_id", "in", ids[i:i + CHUNK])], ATT_FIELDS):
                        if file_ext(a):
                            add(a, tgt(a["res_id"]))

        # c) özel many2many ek alanları
        for fld in self.extra_fields:
            model, _, fname = fld.rpartition(".")
            model = model or "product.template"
            if model == "product.template":
                recs = self.o.read(model, tids, ["id", fname])
                rec_targets = {r["id"]: tmpl_to_pids[r["id"]] for r in recs}
            else:
                recs = self.o.read(model, pids, ["id", fname])
                rec_targets = {r["id"]: [r["id"]] for r in recs}
            att_ids = sorted({a for r in recs for a in (r.get(fname) or [])})
            att_by_id = {a["id"]: a for a in self.o.read("ir.attachment", att_ids, ATT_FIELDS)}
            for r in recs:
                for aid in r.get(fname) or []:
                    if aid in att_by_id and file_ext(att_by_id[aid]):
                        add(att_by_id[aid], rec_targets[r["id"]])
        self._prefer_variant()
        for p in self.atts:
            self.atts[p].sort(key=lambda a: (a.get("create_date") or "", str(a["id"])))

    def _prefer_variant(self):
        """Varyant dosyası varsa aynı türdeki şablon dosyası atlanır."""
        for p, items in self.atts.items():
            var_types = {file_ext(a) for a in items if a.get("model") == "product.product"}
            if var_types:
                self.atts[p] = [a for a in items if not (a.get("model") == "product.template"
                                                         and file_ext(a) in var_types)]

    def resolve_unknown(self, log=print, should_stop=None):
        """Adsız dosyaların türünü içerikten belirler."""
        for p, items in self.unknown.items():
            for a in items:
                if should_stop and should_stop():
                    raise ExportError("İşlem iptal edildi.")
                data = fetch_data(self.o, a)
                if not data:
                    continue
                ext = sniff_ext(base64.b64decode(data[:8000] + "=" * (-len(data[:8000]) % 4)))
                if ext:
                    a["ext"], a["_data"] = ext, data
                    self.atts[p].append(a)
                    log(f"  tür içerikten bulundu: {a['label']} -> {ext}")
        self.unknown.clear()
        self._prefer_variant()

    # ---- ağacı satırlara dök ----
    def flatten(self, top_pids, top_qty=1.0, top_parent=""):
        """top_pids: [pid], [(pid, miktar)] veya [(pid, miktar, üst)]. top_qty: çarpan."""
        rows = []

        def walk(pid, qty, total, level, pos, path, parent_code):
            prod = self.products[pid]
            bom = self.bom_of.get(pid)
            cyc = pid in path
            rows.append({
                "level": level, "pos": pos, "pid": pid,
                "code": prod.get("default_code") or "",
                "name": prod.get("name") or "",
                "categ": m2o_name(prod.get("categ_id")),
                "qty": qty, "total": total,
                "uom": m2o_name(prod.get("uom_id")),
                "kind": ("DÖNGÜ!" if cyc else
                         ("Kit" if bom and bom["type"] == "phantom" else
                          ("Montaj" if bom else "Parça"))),
                "is_leaf": not bom or cyc,
                "parent": parent_code,
            })
            if not bom or cyc:
                return
            bom_qty = bom.get("product_qty") or 1.0
            for i, ln in enumerate(self.lines.get(bom["id"], []), 1):
                cpid = m2o_id(ln["product_id"])
                if not cpid:
                    continue
                lq = ln["product_qty"] / bom_qty
                walk(cpid, lq, total * lq, level + 1, f"{pos}.{i}",
                     path | {pid}, prod.get("default_code") or prod.get("name"))

        for i, top in enumerate(top_pids, 1):
            top = tuple(top) if isinstance(top, (tuple, list)) else (top, 1.0)
            pid, q = top[0], top[1]
            walk(pid, q, q * top_qty, 0, str(i), frozenset(), top[2] if len(top) > 2 else top_parent)
        return rows


# --------------------------------------------------------------------------- #
#  Dosya indirme
# --------------------------------------------------------------------------- #
# DXF adı: <kod>-<malzeme>-<kalınlık>mm-<adet>adet. Yalnızca adet değişir.
_NUM = r"\d+(?:[.,]\d+)?"
DXF_QTY_RE = re.compile(
    rf"^(?P<prefix>.+?[-_]{_NUM}\s*mm)(?P<sep>[-_])(?P<qty>{_NUM})(?P<suffix>\s*(?:adet|ad|pcs)?)$",
    re.IGNORECASE)
# 'mm' yoksa: en az 4 parça ve sonda 'adet'
DXF_QTY_RE_LOOSE = re.compile(
    rf"^(?P<prefix>[^-_]+(?:[-_][^-_]+){{2,}})(?P<sep>[-_])(?P<qty>{_NUM})(?P<suffix>\s*(?:adet|ad))$",
    re.IGNORECASE)


PLATE_RE = re.compile(rf"[-_](?P<mat>[^-_\s]+)[-_](?P<thk>{_NUM})\s*mm(?=[-_]|$)", re.IGNORECASE)
PLATE_UNKNOWN = "Belirsiz"


def dxf_stem(name):
    return re.sub(r"\.+dxf$", "", (name or "").strip(), flags=re.IGNORECASE)


def parse_plate(name):
    """DXF adından (malzeme, kalınlık). Ör: X-stnpsl304-2mm-2adet.dxf -> ('stnpsl304', '2')"""
    found = list(PLATE_RE.finditer(dxf_stem(name)))
    if not found:
        return None
    m = found[-1]
    return m.group("mat").lower(), m.group("thk").replace(".", ",")


def match_prefix(text, prefixes):
    """prefixes: [(önek, sınıf)] -> sınıf veya None"""
    t = (text or "").upper()
    return next((c for p, c in prefixes if t.startswith(p.upper())), None)


def plate_key(name, prefixes=()):
    """DXF klasör adı: 'stnpsl304-2mm'; önekli dosyada sınıf adı; ayrıştırılamazsa 'Belirsiz'."""
    cls = match_prefix(name, prefixes)
    if cls:
        return safe_name(cls)
    p = parse_plate(name)
    return f"{p[0]}-{p[1]}mm" if p else PLATE_UNKNOWN


def override_qty(stem, qty):
    """Yalnızca adet kısmını değiştirir. Dönüş: (ad, uyarı | None)"""
    for rx in (DXF_QTY_RE, DXF_QTY_RE_LOOSE):
        m = rx.match(stem)
        if m:
            return f"{m['prefix']}{m['sep']}{fmt_qty(qty)}{m['suffix']}", None
    return stem, "Adda adet kısmı bulunamadı, ad değiştirilmedi"


def download_files(odoo, explorer, rows, outdir, qty_in_name=False, latest_only=False,
                   dxf_qty=True, folders=None, log=print, progress=None, should_stop=None,
                   dxf_by_plate=False, prefixes=(), prefix_pids=None):
    """Dönüş: (pid -> {klasör: [dosya]}, dosya -> {'orig', 'warn', 'sub'})"""
    totals = defaultdict(float)
    for r in rows:
        totals[r["pid"]] += r["total"]

    folders = [f for f in FOLDERS if folders is None or f in folders]
    for f in folders:
        os.makedirs(os.path.join(outdir, f), exist_ok=True)

    used_names = {f: set() for f in FOLDERS}
    result = defaultdict(lambda: defaultdict(list))
    meta = {}
    done_pids = list(OrderedDict.fromkeys(r["pid"] for r in rows))

    def pick(pid):
        atts = [a for a in explorer.atts.get(pid, []) if EXT_MAP[file_ext(a)] in folders]
        if latest_only:   # her klasörden sadece en yeni dosya
            last = OrderedDict()
            for a in atts:
                last[EXT_MAP[file_ext(a)]] = a
            atts = list(last.values())
        return atts

    plan = [(pid, pick(pid)) for pid in done_pids]
    n_total = sum(len(at) for _, at in plan)
    n = 0
    for pid, atts in plan:
        prod = explorer.products[pid]
        code = prod.get("default_code") or safe_name(prod.get("name"))
        for a in atts:
            if should_stop and should_stop():
                raise ExportError("İşlem iptal edildi.")
            n += 1
            if progress:
                progress(n, n_total)
            ext = file_ext(a)
            folder = EXT_MAP[ext]
            warn = None
            ext_out = ext
            if folder == "PDF":
                # PDF adı = iç referans
                stem = safe_name(code)
                if qty_in_name:
                    stem = f"{stem}_{fmt_qty(totals[pid])}adet"
            elif folder == "DXF" and a.get("name"):
                # DXF adı korunur; yalnızca adet güncellenir
                orig = safe_name(a["name"])
                m = re.match(r"^(.*?)(\.+dxf)$", orig, re.IGNORECASE)
                stem, ext_out = (m.group(1), m.group(2)) if m else (orig, "")
                if (prefix_pids or {}).get(pid) or match_prefix(stem, prefixes):
                    pass                      # önekli kesit (FE-, AE-): değiştirilmez
                elif dxf_qty:
                    stem, warn = override_qty(stem, totals[pid])
            elif folder == "DXF":
                stem = safe_name(code)        # dosya adı yok
                warn = "Odoo'da dosya adı yok, parça koduyla kaydedildi"
            else:
                stem = safe_name(os.path.splitext(a["name"] or "")[0] or code)
                if code and code.lower() not in stem.lower():
                    stem = f"{safe_name(code)}-{stem}"
                if qty_in_name:
                    stem = f"{stem}_{fmt_qty(totals[pid])}adet"
            fname, k = f"{stem}{ext_out}", 2
            while fname.lower() in used_names[folder]:
                fname, k = f"{stem}_KOPYA{k}{ext_out}", k + 1
                warn = "Aynı parçada aynı isimli birden çok dosya (revizyon kontrol et)"
            used_names[folder].add(fname.lower())

            data = fetch_data(odoo, a)
            a.pop("_data", None)
            if not data:
                log(f"  ! boş dosya atlandı: {a.get('name') or a.get('label')}")
                continue
            sub = ""
            if folder == "DXF" and dxf_by_plate:
                pcls = (prefix_pids or {}).get(pid)
                sub = safe_name(pcls) if pcls else plate_key(a.get("name"), prefixes)
            target = os.path.join(outdir, folder, sub) if sub else os.path.join(outdir, folder)
            os.makedirs(target, exist_ok=True)
            with open(os.path.join(target, fname), "wb") as fh:
                fh.write(base64.b64decode(data))
            result[pid][folder].append(fname)
            orig = a.get("name") or f"[{a.get('label') or a.get('field')} alanı, dosya adı yok]"
            meta[fname] = {"orig": orig, "warn": warn, "sub": sub}
            rel = f"{folder}/{sub}/{fname}" if sub else f"{folder}/{fname}"
            shown = rel + (f"   (Odoo: {orig})" if fname != orig else "")
            log(f"  [{n}/{n_total}] {shown}" + (f"   ! {warn}" if warn else ""))
    return result, meta


# --------------------------------------------------------------------------- #
#  Keşif modu
# --------------------------------------------------------------------------- #
def discover(odoo, code):
    prods = odoo.search_read("product.product", [("default_code", "=", code)], PRODUCT_FIELDS, limit=1)
    if not prods:
        raise ExportError(f"'{code}' kodlu ürün bulunamadı.")
    p = prods[0]
    pid, tid = p["id"], m2o_id(p["product_tmpl_id"])
    print(f"\nÜrün: [{code}] {p['name']}  product.product={pid}  product.template={tid}\n")

    print("== Ürün modellerinde dosya/ek olabilecek alanlar ==")
    for model in ("product.template", "product.product"):
        fields = odoo.call(model, "fields_get", attributes=["string", "type", "relation"])
        for fname, f in sorted(fields.items()):
            rel = f.get("relation") or ""
            if f["type"] == "binary" or rel in ("ir.attachment", "mrp.document") or \
                    "worksheet" in fname.lower() or "sheet" in (f.get("string") or "").lower():
                print(f"  {model}.{fname:35s} {f['type']:10s} {rel:18s} '{f.get('string')}'")

    print("\n== Bu üründe DOLU olan dosya alanları (script bunları okur) ==")
    ex = BomExplorer(odoo)
    for model, fld, nfld, label in ex.discover_file_fields():
        rid = tid if model == "product.template" else pid
        rec = odoo.read(model, [rid], [fld] + ([nfld] if nfld else []), ctx={"bin_size": True})[0]
        if rec.get(fld):
            fname = rec.get(nfld) if nfld else None
            print(f"  {model}.{fld:28s} '{label}'  dosya: {fname or '(ad alanı yok)'}  boyut: {rec[fld]}"
                  f"  ad alanı: {nfld or '-'}")

    print("\n== Bu ürüne bağlı ekler (ir.attachment) ==")
    for model, rid in (("product.product", pid), ("product.template", tid)):
        for a in odoo.search_read("ir.attachment", [("res_model", "=", model), ("res_id", "=", rid)],
                                  ATT_FIELDS + ["res_field"]):
            print(f"  {model:17s} #{a['id']:<7} {a['name']}  ({a['mimetype']})")

    print(f"\n== Adında '{code}' geçen ekler (nereye bağlandıklarını gösterir) ==")
    for dom in ([("name", "ilike", code)], [("name", "ilike", code), ("res_field", "!=", False)]):
        for a in odoo.search_read("ir.attachment", dom, ATT_FIELDS + ["res_field"], limit=30):
            print(f"  #{a['id']:<7} {a['name']:40s} -> {a['res_model']}#{a['res_id']}"
                  f" alan={a.get('res_field') or '-'}")

    print("\n== BOM operasyonları (standart MRP worksheet) ==")
    try:
        boms = odoo.search_read("mrp.bom", [("product_tmpl_id", "=", tid)], ["id", "operation_ids"])
        for b in boms:
            for op in odoo.read("mrp.routing.workcenter", b["operation_ids"],
                                ["name", "worksheet_type"]):
                print(f"  BOM#{b['id']} operasyon '{op['name']}' worksheet_type={op['worksheet_type']}")
        if not boms:
            print("  (bu ürünün kendi BOM'u yok)")
    except Exception as e:  # noqa
        print(f"  okunamadı: {e}")
    print("\nScript 'DOLU olan dosya alanları' bölümündeki alanları otomatik okur.\n"
          "Dosya adı alanı olmayan dosyaların türü içerikten bulunur.\n")


# --------------------------------------------------------------------------- #
#  Girdi çözümleme
# --------------------------------------------------------------------------- #
def parse_odoo_link(text):
    """Odoo form bağlantısı -> (model, id). Bağlantı değilse None."""
    text = text.strip()
    if not (re.match(r"^(https?://|www\.)", text) or re.search(r"/web[#?]|/odoo/", text)):
        return None
    p = urllib.parse.urlsplit(text if "://" in text else "https://" + text)
    params = {}
    for part in (p.query, p.fragment):
        for k, v in urllib.parse.parse_qs(part).items():
            params[k] = v[0]
    if "model" in params and params.get("id", "").isdigit():
        return params["model"], int(params["id"])
    m = re.search(r"/odoo/(?:action-[^/]+/)?([a-z_]+\.[a-z_.]+)/(\d+)", p.path)   # Odoo 17+ biçimi
    if m:
        return m.group(1), int(m.group(2))
    raise ExportError("Linkte ürün bilgisi bulunamadı. Ürünün form sayfasını açıp adres çubuğundaki "
                      "linki kopyala (içinde 'id=' ve 'model=' olmalı).")


ORDER_FIELDS = ["id", "name", "partner_id", "client_order_ref", "state"]


def order_url(base_url, oid):
    return f"{base_url}/web#id={oid}&model=sale.order&view_type=form"


def product_url(base_url, tid):
    return f"{base_url}/web#id={tid}&model=product.template&view_type=form"


def _find_order(odoo, text):
    try:
        r = odoo.search_read("sale.order", [("name", "=ilike", text)], ORDER_FIELDS, limit=1)
    except xmlrpc.client.Fault:
        return None                    # satış modülü yok veya yetki yok
    return r[0] if r else None


def order_tops(odoo, order):
    """Sipariş satırları -> [(product.product id, miktar)]; bölüm, not ve hizmet satırları atlanır."""
    lines = odoo.search_read("sale.order.line", [("order_id", "=", order["id"])],
                             ["product_id", "product_uom_qty", "display_type", "sequence"],
                             order="sequence, id")
    lines = [ln for ln in lines if ln.get("product_id") and not ln.get("display_type")
             and (ln.get("product_uom_qty") or 0) > 0]
    pids = list(OrderedDict.fromkeys(m2o_id(ln["product_id"]) for ln in lines))
    types = {p["id"]: p.get("type") for p in odoo.read("product.product", pids, ["type"])}
    return [(m2o_id(ln["product_id"]), float(ln["product_uom_qty"])) for ln in lines
            if types.get(m2o_id(ln["product_id"])) != "service"]


def _order_source(odoo, order):
    tops = order_tops(odoo, order)
    if not tops:
        raise ExportError(f"{order['name']} siparişinde ürün satırı yok.")
    title = " / ".join(x for x in (m2o_name(order.get("partner_id")), order.get("client_order_ref") or "") if x)
    warn = "Sipariş iptal edilmiş." if order.get("state") == "cancel" else None
    return {"kind": "order", "pid": None, "bom": None, "warn": warn, "tops": tops,
            "label": safe_name(order["name"]), "title": title or order["name"], "order_id": order["id"],
            "url": order_url(odoo.url, order["id"])}


def resolve_source(odoo, text):
    """Ürün kodu, sipariş numarası veya Odoo bağlantısı ->
    {kind: product|order, pid, label, title, bom, warn, tops: [(pid, miktar)], url}"""
    text = (text or "").strip()
    if not text:
        raise ExportError("Ürün kodu, sipariş numarası veya bağlantı boş.")
    link = parse_odoo_link(text)
    warn, bom = None, None
    if link is None:
        r = odoo.search_read("product.product", [("default_code", "=", text)], ["id"], limit=1)
        if not r:
            order = _find_order(odoo, text)
            if order:
                return _order_source(odoo, order)
            r = odoo.search_read("product.product", [("default_code", "=ilike", text)], ["id"], limit=1)
        if not r:
            raise ExportError(f"'{text}' kodlu ürün veya sipariş bulunamadı.")
        pid = r[0]["id"]
    else:
        model, rid = link
        if model == "sale.order":
            o = odoo.read("sale.order", [rid], ORDER_FIELDS)
            if not o:
                raise ExportError(f"Sipariş #{rid} bulunamadı.")
            return _order_source(odoo, o[0])
        if model == "product.product":
            pid = rid
        elif model == "product.template":
            r = odoo.search_read("product.product", [("product_tmpl_id", "=", rid)], ["id"])
            if not r:
                raise ExportError("Bu ürün şablonunun varyantı yok / arşivlenmiş.")
            if len(r) > 1:
                warn = f"Ürünün {len(r)} varyantı var, ilki kullanıldı."
            pid = r[0]["id"]
        elif model == "mrp.bom":
            b = odoo.read("mrp.bom", [rid], BOM_FIELDS)
            if not b:
                raise ExportError(f"BOM #{rid} bulunamadı.")
            bom = b[0]
            pid = m2o_id(bom["product_id"])
            if not pid:
                r = odoo.search_read("product.product",
                                     [("product_tmpl_id", "=", m2o_id(bom["product_tmpl_id"]))], ["id"], limit=1)
                pid = r[0]["id"]
        else:
            raise ExportError(f"Bu link bir ürün, BOM veya sipariş sayfası değil ({model}).")
    p = odoo.read("product.product", [pid], ["default_code", "name", "product_tmpl_id"])
    if not p:
        raise ExportError("Ürün bulunamadı veya erişim yetkin yok.")
    p = p[0]
    return {"kind": "product", "pid": pid, "bom": bom, "warn": warn, "tops": [(pid, 1.0)],
            "label": safe_name(p.get("default_code") or p.get("name")), "title": p.get("name") or "",
            "url": product_url(odoo.url, m2o_id(p["product_tmpl_id"]))}


def resolve_input(odoo, text):
    """-> (product.product id, etiket, BOM | None, uyarı | None). Yalnızca ürün."""
    src = resolve_source(odoo, text)
    if src["kind"] != "product":
        raise ExportError(f"'{text}' bir sipariş; ürün kodu bekleniyor.")
    return src["pid"], src["label"], src["bom"], src["warn"]


def expand_entries(odoo, text, qty):
    """Özel montaja eklenecek kalemler: ürün / montaj tek kalem, sipariş satırları ayrı kalem."""
    src = resolve_source(odoo, text)
    if src["kind"] == "order":
        return [{"pid": p, "qty": q * qty, "origin": src["label"], "bom": None} for p, q in src["tops"]], src
    return [{"pid": src["pid"], "qty": qty, "origin": "", "bom": src["bom"]}], src


def merge_entries(entries, new):
    """Aynı ürün ve aynı kaynak tek kalemde toplanır."""
    out = [dict(e) for e in entries]
    for n in new:
        key = (n["pid"], n["origin"], (n["bom"] or {}).get("id"))
        hit = next((e for e in out if (e["pid"], e["origin"], (e["bom"] or {}).get("id")) == key), None)
        if hit:
            hit["qty"] += n["qty"]
        else:
            out.append(dict(n))
    return out


def custom_source(label, entries, title="Özel montaj"):
    return {"kind": "custom", "pid": None, "bom": None, "warn": None, "label": safe_name(label),
            "title": title, "url": "", "entries": [dict(e) for e in entries],
            "tops": [(e["pid"], e["qty"], e["origin"]) for e in entries],
            "boms": {e["pid"]: e["bom"] for e in entries if e.get("bom")}}


# --------------------------------------------------------------------------- #
#  Analiz
# --------------------------------------------------------------------------- #
def aggregate(rows):
    """pid -> {r, total, parents}"""
    agg = OrderedDict()
    for r in rows:
        a = agg.setdefault(r["pid"], {"r": r, "total": 0.0, "parents": []})
        a["total"] += r["total"]
        if r["parent"] and r["parent"] not in a["parents"]:
            a["parents"].append(r["parent"])
    return agg


class Analysis:
    """Okunmuş ürün ağacı; önizleme ve indirmede ortak kullanılır."""

    def __init__(self, odoo, pid, label, qty, ex, rows, classifier, kind="product", title="", url="",
                 tops=None):
        self.odoo, self.pid, self.label, self.qty = odoo, pid, label, qty
        self.kind, self.title, self.url = kind, title, url
        self.tops = tops if tops is not None else [(pid, 1.0)]
        self.ex = ex
        self.all_rows = rows
        self.full_agg = aggregate(rows)
        self.classifier = classifier
        self.cls = {}
        self.images = {}          # pid -> ham görsel baytları
        self.base_url = getattr(odoo, "url", "")
        self.set_excluded(())

    # ---- seçim: dışa aktarma yalnızca işaretli satırları kapsar
    def set_excluded(self, positions):
        """positions: işareti kaldırılmış satırların konumları ('1.2.3'). Alt satırlar da hariç tutulur."""
        self.excluded = set(positions)
        self.rows = [r for r in self.all_rows if not self.is_excluded(r["pos"])]
        self.agg = aggregate(self.rows)

    def is_excluded(self, pos):
        if not self.excluded:
            return False
        parts = pos.split(".")
        return any(".".join(parts[:k]) in self.excluded for k in range(1, len(parts) + 1))

    def info(self, pid):
        return self.full_agg[pid]["r"]

    def file_names(self, pid):
        out = defaultdict(list)
        for a in self.ex.atts.get(pid, []):
            out[EXT_MAP[file_ext(a)]].append(a.get("name") or "")
        return out

    def plate(self, pid):
        """Sac parça için (malzeme, kalınlık, plaka); değilse None."""
        from siniflandirma import SAC
        if self.cls.get(pid, {}).get("kategori") != SAC:
            return None
        for name in self.file_names(pid).get("DXF", []):
            p = parse_plate(name)
            if p:
                return p[0], p[1], f"{p[0]}-{p[1]}mm"
        return None

    def section(self, pid):
        """Boru / profil parça için {'tur', 'kesit', 'boy'}; değilse None."""
        from siniflandirma import BORU_PROFIL, parse_section
        if self.cls.get(pid, {}).get("kategori") != BORU_PROFIL:
            return None
        for name in self.file_names(pid).get("IGS", []):
            sec = parse_section(name)
            if sec:
                return sec
        return None

    def prefix_pids(self):
        pc = set(self.classifier.prefix_classes)
        return {p: c["kategori"] for p, c in self.cls.items() if c["kategori"] in pc}

    def missing_pdf_pids(self, selected_only=True):
        man = self.classifier.manufactured
        agg = self.agg if selected_only else self.full_agg
        return [p for p, ag in agg.items() if not self.file_names(p).get("PDF")
                and (not ag["r"]["is_leaf"] or self.cls[p]["kategori"] in man)]

    def link(self, pid):
        return product_url(self.base_url, m2o_id(self.ex.products[pid]["product_tmpl_id"]))

    def root_link(self):
        return self.url or (self.link(self.pid) if self.pid else "")

    def classify_all(self):
        for pid, a in self.full_agg.items():
            r = a["r"]
            bom = self.ex.bom_of.get(pid)
            self.cls[pid] = self.classifier.classify(
                r["name"], r["categ"], has_bom=not r["is_leaf"],
                bom_type=(bom or {}).get("type", "normal"), file_names=self.file_names(pid),
                code=r["code"])

    def leaf_pids(self):
        return [p for p, a in self.agg.items() if a["r"]["is_leaf"]]

    def category_stats(self):
        st = OrderedDict((c, {"cesit": 0, "adet": 0.0, "kontrol": 0}) for c in self.classifier.order)
        for p in self.leaf_pids():
            c = self.cls[p]
            s = st.setdefault(c["kategori"], {"cesit": 0, "adet": 0.0, "kontrol": 0})
            s["cesit"] += 1
            s["adet"] += self.agg[p]["total"]
            s["kontrol"] += 1 if c["kontrol"] else 0
        return OrderedDict((k, v) for k, v in st.items() if v["cesit"])


def analyze(odoo, pid, label, qty=1.0, extra_fields=(), chatter=False, forced_bom=None,
            classifier=None, images=False, image_cache=None, log=print, should_stop=None,
            source=None, excluded=(), explorer=None):
    """source: resolve_source çıktısı (sipariş için gerekli). excluded: işaretsiz satır konumları."""
    from siniflandirma import Classifier
    src = source or {}
    kind = src.get("kind", "product")
    tops = src["tops"] if "tops" in src else [(pid, 1.0)]
    ex = explorer or BomExplorer(odoo, extra_fields, chatter)
    if forced_bom and pid:
        ex.bom_of[pid] = forced_bom
    for bpid, bom in (src.get("boms") or {}).items():
        ex.bom_of[bpid] = bom
    log(f"[{label}] BOM ağacı okunuyor...")
    ex.load_tree([t[0] for t in tops])
    rows = ex.flatten(tops, qty, top_parent=label if kind == "order" else "")
    log(f"  {len(rows)} satır, {len(ex.products)} benzersiz ürün")
    log("  Dosya alanları okunuyor...")
    ex.load_attachments()
    if ex.unknown:
        log(f"  {sum(len(v) for v in ex.unknown.values())} dosyanın adı yok, içeriğinden türü bulunuyor...")
        ex.resolve_unknown(log, should_stop)
    if pid and not src.get("title"):
        src = dict(src, title=ex.products[pid].get("name") or "")
    an = Analysis(odoo, pid, label, qty, ex, rows, classifier or Classifier(), kind=kind,
                  title=src.get("title", ""), url=src.get("url", ""), tops=tops)
    an.set_excluded(excluded)
    an.classify_all()
    if images:
        import gorsel
        if gorsel.available():
            an.images = gorsel.fetch_images(odoo, list(an.full_agg), image_cache, log, should_stop)
        else:
            log("  (Pillow kurulu değil, görseller atlandı)")
    return an


def run_export(odoo, pid, label, outdir, want=("PDF", "DXF", "IGS", "BOM"), qty=1.0,
               latest_only=False, dxf_qty=True, qty_in_name=False, extra_fields=(), clean=False,
               forced_bom=None, log=print, progress=None, should_stop=None, chatter=False,
               analysis=None, images=True, image_cache=None, classifier=None, dxf_by_plate=False,
               source=None):
    """want: {PDF, DXF, IGS, BOM} alt kümesi. analysis: önceden okunmuş ağaç (isteğe bağlı)."""
    want = set(want)
    folders = [f for f in FOLDERS if f in want]
    if not folders and "BOM" not in want:
        raise ExportError("İndirilecek hiçbir şey seçilmedi.")
    os.makedirs(outdir, exist_ok=True)
    if clean:
        for f in folders:
            shutil.rmtree(os.path.join(outdir, f), ignore_errors=True)

    an = analysis
    if an is None or an.qty != qty:
        an = analyze(odoo, pid, label, qty, extra_fields, chatter, forced_bom, classifier,
                     images and "BOM" in want, image_cache, log, should_stop, source,
                     analysis.excluded if analysis is not None else ())
    elif images and "BOM" in want and not an.images:
        import gorsel
        if gorsel.available():
            an.images = gorsel.fetch_images(odoo, list(an.full_agg), image_cache, log, should_stop)
    ex, rows = an.ex, an.rows
    if not rows:
        raise ExportError("İşaretli satır yok.")
    warnings = []
    cycles = [r for r in rows if r["kind"] == "DÖNGÜ!"]
    if cycles:
        warnings.append(f"{len(cycles)} döngüsel BOM referansı var (Excel'de 'DÖNGÜ!')")
        log("  UYARI: " + warnings[-1])

    files, meta = {}, {}
    if folders:
        log("Dosyalar indiriliyor...")
        files, meta = download_files(odoo, ex, rows, outdir, qty_in_name, latest_only, dxf_qty,
                                     folders, log, progress, should_stop, dxf_by_plate,
                                     an.classifier.prefixes, an.prefix_pids())
        n_warn = sum(1 for v in meta.values() if v["warn"])
        if n_warn:
            warnings.append(f"{n_warn} dosyada isim sorunu var (Excel'de turuncu satırlar)")
            log("  UYARI: " + warnings[-1])

    xlsx = None
    if "BOM" in want:
        xlsx = os.path.join(outdir, f"BOM_{label}.xlsx")
        try:
            import excel_rapor
            excel_rapor.write_bom_excel(xlsx, an, files, meta, folders, images=images)
        except PermissionError:
            raise ExportError(f"Excel yazılamadı, dosya açık olabilir: {xlsx}")
        log(f"Excel: {xlsx}")

    counts = {f: sum(len(v.get(f, [])) for v in files.values()) for f in folders}

    # özet
    totals, leaf = defaultdict(float), set()
    for r in rows:
        totals[r["pid"]] += r["total"]
        if r["is_leaf"]:
            leaf.add(r["pid"])
    asm = {r["pid"] for r in rows if not r["is_leaf"] and (r["level"] > 0 or an.kind != "product")}
    stats = {"parts_unique": len(leaf), "parts_qty": sum(totals[p] for p in leaf),
             "assemblies": len(asm), "files": {}, "categories": an.category_stats()}
    n_check = sum(v["kontrol"] for v in stats["categories"].values())
    for f in folders:
        pids = [p for p, v in files.items() if v.get(f)]
        stats["files"][f] = {"count": counts[f], "qty": sum(totals[p] for p in pids)}

    log("─" * 44)
    log(f"Toplam parça : {stats['parts_unique']} çeşit, {fmt_qty(stats['parts_qty'])} adet")
    log(f"Alt montaj   : {stats['assemblies']}")
    for f in folders:
        st = stats["files"][f]
        extra = "" if f == "PDF" else f"  (toplam {fmt_qty(st['qty'])} adet)"
        log(f"{f:<13}: {st['count']} dosya{extra}")
    log("· Kategoriler")
    for c, v in stats["categories"].items():
        mark = f"   ⚠ {v['kontrol']} kontrol" if v["kontrol"] else ""
        log(f"  {c:<20}: {v['cesit']} çeşit, {fmt_qty(v['adet'])} adet{mark}")
    n_missing = len(an.missing_pdf_pids())
    stats["missing_pdf"] = n_missing
    if n_missing:
        log(f"Eksik PDF    : {n_missing} (Excel: Eksik PDF)")
    log("─" * 44)
    if n_check:
        warnings.append(f"Kontrol gereken sınıflandırma: {n_check} (Excel: Kontrol Gereken)")

    return {"outdir": outdir, "xlsx": xlsx, "counts": counts, "rows": len(rows),
            "warnings": warnings, "stats": stats, "analysis": an}


# --------------------------------------------------------------------------- #
#  main (komut satırı)
# --------------------------------------------------------------------------- #
def resolve_tops(odoo, codes, bom_ids):
    pids, labels = [], []
    for c in codes:
        r = odoo.search_read("product.product", [("default_code", "=", c)], ["id"], limit=1)
        if not r:
            raise ExportError(f"'{c}' kodlu ürün bulunamadı.")
        pids.append(r[0]["id"])
        labels.append(c)
    for bid in bom_ids:
        b = odoo.read("mrp.bom", [bid], ["product_id", "product_tmpl_id"])
        if not b:
            raise ExportError(f"BOM #{bid} bulunamadı.")
        b = b[0]
        pid = m2o_id(b["product_id"])
        if not pid:
            r = odoo.search_read("product.product",
                                 [("product_tmpl_id", "=", m2o_id(b["product_tmpl_id"]))], ["id"], limit=1)
            pid = r[0]["id"]
        pids.append(pid)
        labels.append(f"BOM{bid}")
    return pids, labels


def main(argv=None, odoo=None):
    ap = argparse.ArgumentParser(description="Odoo 15 hiyerarşik BOM + PDF/DXF/IGS dışa aktarıcı")
    ap.add_argument("--url", default=os.getenv("ODOO_URL"))
    ap.add_argument("--db", default=os.getenv("ODOO_DB"))
    ap.add_argument("--user", default=os.getenv("ODOO_USER"))
    ap.add_argument("--key", default=os.getenv("ODOO_KEY"), help="Şifre veya API anahtarı")
    ap.add_argument("--lang", default="tr_TR")
    ap.add_argument("--urun", action="append", default=[], help="Üst ürün iç referansı (tekrarlanabilir)")
    ap.add_argument("--bom-id", action="append", type=int, default=[], help="Üst BOM id (tekrarlanabilir)")
    ap.add_argument("--adet", type=float, default=1.0, help="Üst ürün adedi (toplamlar bununla çarpılır)")
    ap.add_argument("--cikti", default="cikti", help="Çıktı ana klasörü")
    ap.add_argument("--ek-alan", action="append", default=[],
                    help="Ekleri tutan özel m2m alan, ör. product.template.x_worksheet_ids")
    ap.add_argument("--adet-dosya-adina", action="store_true",
                    help="PDF/IGS dosya adlarına da toplam adedi ekle (DXF'te zaten varsayılan)")
    ap.add_argument("--dxf-plaka", action="store_true", help="DXF dosyalarını plaka alt klasörlerine ayır")
    ap.add_argument("--dxf-adet-koru", action="store_true",
                    help="DXF adındaki adedi değiştirme (varsayılan: montaj adediyle değiştirilir)")
    ap.add_argument("--son-dosya", action="store_true", help="Her türden sadece en yeni dosyayı al")
    ap.add_argument("--sohbet-ekleri", action="store_true",
                    help="Ürünün sohbet/ek kayıtlarındaki dosyaları da al (varsayılan: sadece dosya alanları)")
    ap.add_argument("--sadece-liste", action="store_true", help="Dosya indirmeden sadece Excel üret")
    ap.add_argument("--zip", action="store_true", help="Çıktı klasörünü ayrıca zip'le")
    ap.add_argument("--kesif", metavar="KOD", help="Dosyaların Odoo'da nerede durduğunu göster")
    a = ap.parse_args(argv)

    if odoo is None:
        missing = [n for n in ("url", "db", "user") if not getattr(a, n)]
        if missing:
            ap.error("Eksik bağlantı bilgisi: " + ", ".join(missing) + " (argüman veya ODOO_* ortam değişkeni)")
        key = a.key or getpass.getpass("Odoo şifresi / API anahtarı: ")
        odoo = Odoo(a.url, a.db, a.user, key, a.lang)

    if a.kesif:
        discover(odoo, a.kesif)
        return None

    if not a.urun and not a.bom_id:
        ap.error("--urun veya --bom-id ver (ya da --kesif KOD)")

    tops, labels = resolve_tops(odoo, a.urun, a.bom_id)
    want = {"BOM"} if a.sadece_liste else {"PDF", "DXF", "IGS", "BOM"}
    last = None
    for pid, label in zip(tops, labels):
        label = safe_name(label)
        outdir = os.path.join(a.cikti, f"{label}_{datetime.now():%Y%m%d_%H%M}")
        res = run_export(odoo, pid, label, outdir, want, a.adet, a.son_dosya,
                         not a.dxf_adet_koru, a.adet_dosya_adina, a.ek_alan,
                         chatter=a.sohbet_ekleri, dxf_by_plate=a.dxf_plaka)
        if a.zip:
            print(f"Zip:   {shutil.make_archive(outdir, 'zip', outdir)}")
        print(f"Bitti -> {outdir}\n")
        last = res["outdir"]
    return last


if __name__ == "__main__":
    try:
        main()
    except ExportError as e:
        sys.exit(f"HATA: {e}")
