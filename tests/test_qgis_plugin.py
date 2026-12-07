"""Pure-Python QGIS plugin structure, metadata, icon, and ZIP packaging tests.

Run from the project folder:
    python -B -m unittest tests/test_qgis_plugin.py -v
"""

import ast
import configparser
from pathlib import Path
import shutil
import struct
import sys
import tempfile
import unittest
import zipfile

ROOT = Path(__file__).resolve().parent.parent
PLUGIN_DIR = ROOT / "qgis_plugin" / "dms_dd_converter"
TOOLS_ROOT = ROOT / "tools"
sys.path.insert(0, str(TOOLS_ROOT))

import build_qgis_plugin  # noqa: E402


class TestQgisPluginPackage(unittest.TestCase):
    def test_metadata_and_assets(self):
        meta_path = PLUGIN_DIR / "metadata.txt"
        self.assertTrue(meta_path.is_file())
        cp = configparser.ConfigParser()
        cp.read(meta_path, encoding="utf-8")
        g = cp["general"]
        self.assertEqual(g["name"], "DMS-DD Converter")
        self.assertEqual(g["qgisMinimumVersion"], "3.34")
        self.assertEqual(g["qgisMaximumVersion"], "4.99")
        self.assertEqual(g["version"], "1.0.0")
        self.assertEqual(g["hasProcessingProvider"], "yes")
        self.assertEqual(g["license"], "MIT")

        icon_png = PLUGIN_DIR / "icon.png"
        self.assertTrue(icon_png.is_file())
        raw = icon_png.read_bytes()
        self.assertTrue(raw.startswith(b"\x89PNG\r\n\x1a\n"))
        w, h = struct.unpack(">II", raw[16:24])
        self.assertEqual((w, h), (128, 128))

        self.assertTrue((PLUGIN_DIR / "LICENSE").is_file())
        self.assertTrue((PLUGIN_DIR / "icon.svg").is_file())

    def test_all_plugin_python_files_parse_cleanly(self):
        py_files = list(PLUGIN_DIR.rglob("*.py"))
        self.assertGreaterEqual(len(py_files), 11)
        for p in py_files:
            ast.parse(p.read_text(encoding="utf-8"), filename=str(p))

    def test_build_zip_strict(self):
        tmp = Path(tempfile.mkdtemp(prefix="dmsdd-zip-"))
        try:
            zip_out = tmp / "dms_dd_converter.zip"
            version, count, size, warnings = build_qgis_plugin.build_zip(
                src_dir=str(PLUGIN_DIR),
                zip_path=str(zip_out),
                strict=True,
            )
            self.assertEqual(version, "1.0.0")
            self.assertEqual(warnings, [])
            self.assertGreaterEqual(count, 14)
            self.assertLess(size, 1024 * 1024)
            with zipfile.ZipFile(zip_out, "r") as zf:
                names = zf.namelist()
                self.assertIn("dms_dd_converter/__init__.py", names)
                self.assertIn("dms_dd_converter/metadata.txt", names)
                self.assertIn("dms_dd_converter/LICENSE", names)
                self.assertIn("dms_dd_converter/icon.png", names)
                self.assertIn("dms_dd_converter/plugin.py", names)
                self.assertIn("dms_dd_converter/core/engine.py", names)
                self.assertIn("dms_dd_converter/core/readers.py", names)
                self.assertIn("dms_dd_converter/gui/compat.py", names)
                self.assertIn("dms_dd_converter/gui/dock.py", names)
                self.assertIn("dms_dd_converter/gui/layer_out.py", names)
                self.assertIn("dms_dd_converter/processing/provider.py", names)
                self.assertIn("dms_dd_converter/processing/alg_parse_fields.py", names)
                self.assertIn("dms_dd_converter/processing/alg_points_from_text.py", names)
                self.assertTrue(all(n.startswith("dms_dd_converter/") for n in names))
                self.assertFalse(any("__pycache__" in n or n.endswith(".pyc") for n in names))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
