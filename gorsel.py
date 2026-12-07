# -*- coding: utf-8 -*-
"""
Ürün görselleri: Odoo'dan toplu okuma, diskte önbellek, küçük resim üretimi.

Önbellek mantığı: önce tüm ürünlerin image_128 *boyutu* okunur (bin_size, çok hafif).
Boyutu önbellektekiyle aynı olan görsel tekrar indirilmez.
"""
import base64
import io
import json
import os

try:
    from PIL import Image
except ImportError:          # Pillow yoksa görseller atlanır, program çalışmaya devam eder
    Image = None

FIELD = "image_128"
BATCH = 50


def available():
    return Image is not None


def fetch_images(odoo, pids, cache_dir=None, log=print, should_stop=None):
    """pid -> ham görsel baytları (yoksa anahtar hiç olmaz)."""
    pids = list(dict.fromkeys(pids))
    if not pids:
        return {}
    sizes = {}
    for i in range(0, len(pids), 200):
        for r in odoo.read("product.product", pids[i:i + 200], [FIELD], ctx={"bin_size": True}):
            if r.get(FIELD):
                sizes[r["id"]] = str(r[FIELD])

    index, idx_path = {}, None
    if cache_dir:
        os.makedirs(cache_dir, exist_ok=True)
        idx_path = os.path.join(cache_dir, "index.json")
        try:
            with open(idx_path, encoding="utf-8") as fh:
                index = json.load(fh)
        except (OSError, ValueError):
            index = {}

    def key(pid):
        return f"{getattr(odoo, 'db', '')}:{pid}"

    def path(pid):
        return os.path.join(cache_dir, f"{getattr(odoo, 'db', 'db')}_{pid}.img")

    out, todo = {}, []
    for pid, size in sizes.items():
        if cache_dir and index.get(key(pid)) == size and os.path.isfile(path(pid)):
            with open(path(pid), "rb") as fh:
                out[pid] = fh.read()
        else:
            todo.append(pid)

    if todo:
        log(f"  {len(todo)} ürün görseli indiriliyor"
            + (f" ({len(out)} tanesi önbellekten)" if out else "") + "...")
    for i in range(0, len(todo), BATCH):
        if should_stop and should_stop():
            break
        for r in odoo.read("product.product", todo[i:i + BATCH], [FIELD]):
            data = r.get(FIELD)
            if not data:
                continue
            try:
                raw = base64.b64decode(data)
            except (ValueError, TypeError):
                continue
            out[r["id"]] = raw
            if cache_dir:
                with open(path(r["id"]), "wb") as fh:
                    fh.write(raw)
                index[key(r["id"])] = sizes.get(r["id"], "")
    if cache_dir and todo:
        try:
            with open(idx_path, "w", encoding="utf-8") as fh:
                json.dump(index, fh)
        except OSError:
            pass
    return out


def thumbnail_png(raw, size=32):
    """Ham görsel -> kare PNG küçük resim baytları (Pillow yoksa / bozuksa None)."""
    if Image is None or not raw:
        return None
    try:
        im = Image.open(io.BytesIO(raw))
        im = im.convert("RGBA")
        im.thumbnail((size, size))
        canvas = Image.new("RGBA", (size, size), (255, 255, 255, 0))
        canvas.paste(im, ((size - im.width) // 2, (size - im.height) // 2), im)
        buf = io.BytesIO()
        canvas.save(buf, "PNG")
        return buf.getvalue()
    except Exception:  # noqa: bozuk / desteklenmeyen görsel (ör. SVG)
        return None


def odoo_product_url(base_url, tmpl_id):
    return f"{base_url.rstrip('/')}/web#id={tmpl_id}&model=product.template&view_type=form"
