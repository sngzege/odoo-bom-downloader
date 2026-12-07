# -*- coding: utf-8 -*-
import os
import pathlib
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import guncelleme as g  # noqa: E402

RELEASE = {
    "tag_name": "v0.3.0", "name": "v0.3.0", "body": "- Değişiklik",
    "assets": [{"name": "kaynak.zip", "browser_download_url": "x", "size": 1},
               {"name": "BOM_Indirici_Setup_0.3.0.exe", "browser_download_url": "https://e/setup.exe",
                "size": 1234}],
}


class TestVersion(unittest.TestCase):
    def test_parse(self):
        self.assertEqual(g.parse_version("v0.2.10"), (0, 2, 10))
        self.assertEqual(g.parse_version("0.2.0-dev"), (0, 2, 0))
        self.assertEqual(g.parse_version("1.2"), (1, 2, 0))

    def test_newer(self):
        self.assertTrue(g.is_newer("0.2.10", "0.2.9"))
        self.assertTrue(g.is_newer("v1.0.0", "0.9.9"))
        self.assertFalse(g.is_newer("0.2.0", "0.2.0"))
        self.assertFalse(g.is_newer("0.1.9", "0.2.0"))


class TestRelease(unittest.TestCase):
    def test_latest_release_picks_setup_asset(self):
        with mock.patch.object(g, "_get", return_value=RELEASE):
            info = g.latest_release()
        self.assertEqual(info["version"], "0.3.0")
        self.assertEqual(info["asset_name"], "BOM_Indirici_Setup_0.3.0.exe")
        self.assertEqual(info["size"], 1234)

    def test_missing_asset(self):
        with mock.patch.object(g, "_get", return_value=dict(RELEASE, assets=[])):
            with self.assertRaises(g.UpdateError):
                g.latest_release()

    def test_download(self):
        src = os.path.join(tempfile.mkdtemp(), "src.bin")
        with open(src, "wb") as fh:
            fh.write(b"x" * 300000)
        seen = []
        path = g.download(pathlib.Path(src).as_uri(), "BOM_Indirici_Setup_test.exe", progress=lambda d, t: seen.append(d))
        self.assertEqual(os.path.getsize(path), 300000)
        self.assertEqual(seen[-1], 300000)
        os.remove(path)


if __name__ == "__main__":
    unittest.main()
