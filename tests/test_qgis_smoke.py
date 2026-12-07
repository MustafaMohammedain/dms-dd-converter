"""Live QGIS 3/4 headless smoke tests (plugin load, dock UI, memory layer, Processing on CSV & XLSX).

Run with QGIS Python, e.g.:
    C:\\OSGeo4W\\bin\\python-qgis.bat -B -m unittest tests/test_qgis_smoke.py -v
"""

import io
import os
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
import zipfile

ROOT = Path(__file__).resolve().parent.parent
PLUGIN_ROOT = ROOT / "qgis_plugin"
sys.path.insert(0, str(PLUGIN_ROOT))

from qgis.core import (  # noqa: E402
    Qgis,
    QgsApplication,
    QgsProcessingFeedback,
    QgsProject,
    QgsVectorLayer,
)
from qgis.analysis import QgsNativeAlgorithms  # noqa: E402
from qgis.PyQt.QtCore import QT_VERSION_STR, PYQT_VERSION_STR  # noqa: E402
from qgis.PyQt.QtWidgets import QMainWindow  # noqa: E402

from dms_dd_converter import classFactory  # noqa: E402
from dms_dd_converter.core.engine import EXAMPLE_TEXT  # noqa: E402
from dms_dd_converter.gui.layer_out import build_memory_layer  # noqa: E402

_PROCESSING = None
_ProcessingCls = None


def _ensure_processing():
    global _PROCESSING, _ProcessingCls
    if _PROCESSING is None:
        plugins_dir = str(Path(QgsApplication.pkgDataPath()) / "python" / "plugins")
        if plugins_dir not in sys.path:
            sys.path.insert(0, plugins_dir)
        import processing as proc_mod
        from processing.core.Processing import Processing as ProcCls

        _PROCESSING = proc_mod
        _ProcessingCls = ProcCls
    return _PROCESSING, _ProcessingCls


def _make_sample_xlsx(path: Path) -> None:
    """Create a real .xlsx table with coordinate text rows for QGIS/OGR Processing tests."""
    strings = [
        "ID", "LAT_TXT", "LON_TXT", "ELEV", "NOTE",
        "X1", "22\xb0 07' 55.69\" N", "55\xb0 55' 38.13\" E", "ok row",
        "X2", "22.1453871", "55.9081142", "dd row",
        "X3", "22\xb0 63' 10.5\" N", "55\xb0 56' 20.1\" E", "bad min",
    ]
    # Include numeric column D (ELEV) so GDAL's OGR_XLSX_HEADERS=AUTO recognizes row 1 as headers
    rows_xml_list = [
        '<row r="1">'
        '<c r="A1" t="s"><v>0</v></c>'
        '<c r="B1" t="s"><v>1</v></c>'
        '<c r="C1" t="s"><v>2</v></c>'
        '<c r="D1" t="s"><v>3</v></c>'
        '<c r="E1" t="s"><v>4</v></c>'
        "</row>",
        '<row r="2">'
        '<c r="A2" t="s"><v>5</v></c>'
        '<c r="B2" t="s"><v>6</v></c>'
        '<c r="C2" t="s"><v>7</v></c>'
        '<c r="D2" t="n"><v>105.5</v></c>'
        '<c r="E2" t="s"><v>8</v></c>'
        "</row>",
        '<row r="3">'
        '<c r="A3" t="s"><v>9</v></c>'
        '<c r="B3" t="s"><v>10</v></c>'
        '<c r="C3" t="s"><v>11</v></c>'
        '<c r="D3" t="n"><v>112.0</v></c>'
        '<c r="E3" t="s"><v>12</v></c>'
        "</row>",
        '<row r="4">'
        '<c r="A4" t="s"><v>13</v></c>'
        '<c r="B4" t="s"><v>14</v></c>'
        '<c r="C4" t="s"><v>15</v></c>'
        '<c r="D4" t="n"><v>98.4</v></c>'
        '<c r="E4" t="s"><v>16</v></c>'
        "</row>",
    ]
    row_xml = rows_xml_list

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(row_xml)}</sheetData></worksheet>'
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheets><sheet name="Points" sheetId="1" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'r:id="rId1"/></sheets></workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/></Relationships>'
    )
    ss_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        + "".join(f"<si><t>{s}</t></si>" for s in strings)
        + "</sst>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        "</Types>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/sharedStrings.xml", ss_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    path.write_bytes(buf.getvalue())


class _FakeMessageBar:
    def __init__(self):
        self.messages = []

    def pushMessage(self, title, text, level=None, duration=0):
        self.messages.append((title, text, level))


class _FakeIface:
    def __init__(self):
        self._win = QMainWindow()
        self._bar = _FakeMessageBar()
        self.toolbar_actions = []
        self.menu_actions = []
        self.docks = []

    def mainWindow(self):
        return self._win

    def messageBar(self):
        return self._bar

    def mapCanvas(self):
        return None

    def addToolBarIcon(self, action):
        self.toolbar_actions.append(action)

    def removeToolBarIcon(self, action):
        if action in self.toolbar_actions:
            self.toolbar_actions.remove(action)

    def addPluginToVectorMenu(self, name, action):
        self.menu_actions.append((name, action))

    def removePluginVectorMenu(self, name, action):
        pair = (name, action)
        if pair in self.menu_actions:
            self.menu_actions.remove(pair)

    def addDockWidget(self, area, dock):
        self.docks.append(dock)
        self._win.addDockWidget(area, dock)

    def removeDockWidget(self, dock):
        if dock in self.docks:
            self.docks.remove(dock)
        self._win.removeDockWidget(dock)


class _ListFeedback(QgsProcessingFeedback):
    def __init__(self):
        super().__init__()
        self.infos = []
        self.warnings = []

    def pushInfo(self, info):
        self.infos.append(info)

    def pushWarning(self, warning):
        self.warnings.append(warning)


class TestQgisSmoke(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
        cls.qgs = QgsApplication([], False)
        cls.qgs.initQgis()
        print(f"\n[QGIS {Qgis.QGIS_VERSION} / Qt {QT_VERSION_STR} / PyQt {PYQT_VERSION_STR}]")
        _, Processing = _ensure_processing()
        Processing.initialize()
        if QgsApplication.processingRegistry().providerById("native") is None:
            QgsApplication.processingRegistry().addProvider(QgsNativeAlgorithms())
        cls.iface = _FakeIface()
        cls.plugin = classFactory(cls.iface)
        cls.plugin.initGui()
        cls.tmpdir = Path(tempfile.mkdtemp(prefix="dmsdd-qgis-smoke-"))

    @classmethod
    def tearDownClass(cls):
        cls.plugin.unload()
        QgsProject.instance().removeAllMapLayers()
        cls.qgs.exitQgis()
        shutil.rmtree(cls.tmpdir, ignore_errors=True)

    def test_plugin_registered_and_dock_converts_example(self):
        prov = QgsApplication.processingRegistry().providerById("dms_dd_converter")
        self.assertIsNotNone(prov)
        alg_ids = {a.id() for a in prov.algorithms()}
        self.assertEqual(
            alg_ids,
            {
                "dms_dd_converter:parse_coordinate_fields",
                "dms_dd_converter:points_from_coordinate_text",
            },
        )
        self.assertEqual(len(self.iface.toolbar_actions), 1)
        self.assertEqual(len(self.iface.menu_actions), 3)
        # Dock is registered eagerly during initGui (for View -> Panels) and starts hidden
        self.assertIsNotNone(self.plugin.dock)
        self.assertFalse(self.plugin.dock.isVisible())

        self.plugin.toggle_dock(True)
        dock = self.plugin.dock
        self.assertIsNotNone(dock)
        dock.set_input_text(EXAMPLE_TEXT, from_example=True)
        self.assertIsNotNone(dock._result)
        self.assertEqual(dock._result.info.counts.ok, 8)
        self.assertEqual(dock._result.info.counts.err, 1)
        self.assertEqual(dock.table.rowCount(), 9)

        layer, count = build_memory_layer(dock._result, dock._opts, layer_name="ExamplePoints")
        self.assertIsNotNone(layer)
        self.assertTrue(layer.isValid())
        self.assertEqual(layer.crs().authid(), "EPSG:4326")
        self.assertEqual(count, 8)
        self.assertEqual(layer.featureCount(), 8)
        field_names = [f.name() for f in layer.fields()]
        self.assertEqual(field_names[:6], ["id", "line", "lat_dd", "lon_dd", "lat_dms", "lon_dms"])
        first_feat = next(layer.getFeatures())
        self.assertEqual(first_feat["id"], "Great Pyramid of Giza")

    def test_processing_on_csv_two_field_and_combined(self):
        csv_two = self.tmpdir / "two_fields.csv"
        csv_two.write_text(
            "ID,LAT_STR,LON_STR\n"
            "P1,22° 07' 55.69\" N,55° 55' 38.13\" E\n"
            "P2,22.1453871,55.9081142\n"
            "P3,95° 00' 00\" N,55° 00' 00\" E\n",
            encoding="utf-8",
        )
        lyr = QgsVectorLayer(str(csv_two), "two_fields", "ogr")
        self.assertTrue(lyr.isValid())

        processing, _ = _ensure_processing()
        fb1 = _ListFeedback()
        res1 = processing.run(
            "dms_dd_converter:parse_coordinate_fields",
            {
                "INPUT": lyr,
                "LAT_FIELD": "LAT_STR",
                "LON_FIELD": "LON_STR",
                "DECIMAL_MARK": 0,
                "OUTPUT": "memory:",
            },
            feedback=fb1,
        )
        out_tbl = res1["OUTPUT"]
        feats = list(out_tbl.getFeatures())
        self.assertEqual(len(feats), 3)
        self.assertAlmostEqual(feats[0]["lat_dd"], 22.132136, places=6)
        self.assertAlmostEqual(feats[0]["lon_dd"], 55.927258, places=6)
        self.assertEqual(feats[0]["parse_status"], "ok")
        self.assertEqual(feats[2]["parse_status"], "err")
        self.assertIn("90", feats[2]["parse_note"])

        # Combined field mode
        csv_comb = self.tmpdir / "combined.csv"
        csv_comb.write_text(
            "ID,COORD\n"
            "C1,55.927259 22.132136\n"
            "C2,100.000000 23.000000\n",
            encoding="utf-8",
        )
        lyr_c = QgsVectorLayer(str(csv_comb), "combined", "ogr")
        self.assertTrue(lyr_c.isValid())
        fb2 = _ListFeedback()
        res2 = processing.run(
            "dms_dd_converter:points_from_coordinate_text",
            {
                "INPUT": lyr_c,
                "LAT_FIELD": "COORD",
                "DECIMAL_MARK": 0,
                "COMBINED_ORDER": 0,
                "OUTPUT": "memory:",
            },
            feedback=fb2,
        )
        pts = list(res2["OUTPUT"].getFeatures())
        self.assertEqual(len(pts), 2)
        self.assertAlmostEqual(pts[0]["lat_dd"], 22.132136, places=6)
        self.assertAlmostEqual(pts[0]["lon_dd"], 55.927259, places=6)
        self.assertAlmostEqual(pts[0].geometry().asPoint().x(), 55.927259, places=6)
        self.assertAlmostEqual(pts[0].geometry().asPoint().y(), 22.132136, places=6)

    def test_processing_on_xlsx_layer(self):
        xlsx_path = self.tmpdir / "coords.xlsx"
        _make_sample_xlsx(xlsx_path)
        lyr = QgsVectorLayer(f"{xlsx_path}|layername=Points", "xlsx_points", "ogr")
        self.assertTrue(lyr.isValid(), f"OGR should load .xlsx worksheet: {lyr.error().message()}")

        processing, _ = _ensure_processing()
        fb = _ListFeedback()
        res = processing.run(
            "dms_dd_converter:points_from_coordinate_text",
            {
                "INPUT": lyr,
                "LAT_FIELD": "LAT_TXT",
                "LON_FIELD": "LON_TXT",
                "DECIMAL_MARK": 0,
                "OUTPUT": "memory:",
            },
            feedback=fb,
        )
        out_lyr = res["OUTPUT"]
        self.assertEqual(out_lyr.crs().authid(), "EPSG:4326")
        feats = list(out_lyr.getFeatures())
        self.assertEqual(len(feats), 2)
        self.assertEqual([f["ID"] for f in feats], ["X1", "X2"])
        self.assertTrue(any("Skipped feature" in w for w in fb.warnings))
        self.assertTrue(any("Created 2 point(s)" in i for i in fb.infos))


if __name__ == "__main__":
    unittest.main()
