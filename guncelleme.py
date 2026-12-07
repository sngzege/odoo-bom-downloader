# -*- coding: utf-8 -*-
"""GitHub Releases üzerinden sürüm kontrolü ve kurulum dosyasıyla güncelleme."""
import json
import os
import re
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request

REPO = "sngzege/odoo-bom-downloader"
ASSET_RE = re.compile(r"^BOM_Indirici_Setup_.*\.exe$", re.IGNORECASE)
UA = {"User-Agent": "bom-indirici", "Accept": "application/vnd.github+json"}


class UpdateError(Exception):
    pass


def parse_version(v):
    """'v0.2.10' -> (0, 2, 10). Sayı olmayan ekler yok sayılır."""
    nums = re.findall(r"\d+", (v or "").split("-")[0])
    return tuple(int(n) for n in nums[:3]) + (0,) * (3 - len(nums[:3]))


def is_newer(remote, local):
    return parse_version(remote) > parse_version(local)


def is_installed():
    """Kurulu (PyInstaller) sürüm mü; kaynak koddan çalışırken güncelleme yapılmaz."""
    return bool(getattr(sys, "frozen", False))


def _get(url, timeout):
    req = urllib.request.Request(url, headers=UA)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code == 404:
            raise UpdateError("Yayınlanmış sürüm bulunamadı.")
        raise UpdateError(f"GitHub yanıtı: HTTP {e.code}")
    except (urllib.error.URLError, OSError) as e:
        raise UpdateError(f"GitHub'a bağlanılamadı: {e}")


def latest_release(repo=REPO, timeout=15):
    """-> {'version', 'tag', 'name', 'notes', 'asset_url', 'asset_name', 'size'}"""
    data = _get(f"https://api.github.com/repos/{repo}/releases/latest", timeout)
    asset = next((a for a in data.get("assets", []) if ASSET_RE.match(a.get("name", ""))), None)
    if not asset:
        raise UpdateError(f"{data.get('tag_name')} sürümünde kurulum dosyası yok.")
    return {
        "version": data.get("tag_name", "").lstrip("vV"),
        "tag": data.get("tag_name", ""),
        "name": data.get("name") or data.get("tag_name", ""),
        "notes": (data.get("body") or "").strip(),
        "asset_url": asset["browser_download_url"],
        "asset_name": asset["name"],
        "size": asset.get("size", 0),
    }


def download(url, name, progress=None, should_stop=None, timeout=60):
    dest = os.path.join(tempfile.gettempdir(), name)
    req = urllib.request.Request(url, headers={"User-Agent": UA["User-Agent"]})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r, open(dest + ".part", "wb") as fh:
            total = int(r.headers.get("Content-Length") or 0)
            done = 0
            while True:
                if should_stop and should_stop():
                    raise UpdateError("İndirme iptal edildi.")
                chunk = r.read(256 * 1024)
                if not chunk:
                    break
                fh.write(chunk)
                done += len(chunk)
                if progress:
                    progress(done, total)
    except (urllib.error.URLError, OSError) as e:
        raise UpdateError(f"İndirme başarısız: {e}")
    os.replace(dest + ".part", dest)
    return dest


def run_installer(path):
    """Kurulumu sessiz başlatır; kurulum programı kapatır, dosyaları yeniler, programı yeniden açar."""
    flags = 0
    if sys.platform.startswith("win"):
        flags = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
    subprocess.Popen([path, "/SILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/CLOSEAPPLICATIONS"],
                     close_fds=True, creationflags=flags)
