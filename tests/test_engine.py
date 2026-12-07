"""Pure-Python engine parity, regex, and reader tests (no QGIS dependency).

Run from the project folder:
    python -B -m unittest tests/test_engine.py -v
"""

import ast
import io
import json
from pathlib import Path
import sys
import unittest
import zipfile

ROOT = Path(__file__).resolve().parent.parent
PLUGIN_ROOT = ROOT / "qgis_plugin"
sys.path.insert(0, str(PLUGIN_ROOT))

from dms_dd_converter.core import engine as py_eng  # noqa: E402
from dms_dd_converter.core import readers as py_read  # noqa: E402

CORPUS_DIR = ROOT / "tests" / "corpus"
EXPECTED_PATH = CORPUS_DIR / "expected.json"


def _build_minimal_xlsx(
    sheets_xml: list[tuple[str, str]],
    shared_strings: list[str] | None = None,
) -> bytes:
    """Create a synthetic .xlsx workbook in memory using stdlib zipfile."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        sheet_tags = []
        rel_tags = []
        for idx, (name, xml_body) in enumerate(sheets_xml, start=1):
            rid = f"rId{idx}"
            sheet_tags.append(
                f'<sheet name="{name}" sheetId="{idx}" '
                f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                f'r:id="{rid}"/>'
            )
            rel_tags.append(
                f'<Relationship Id="{rid}" '
                f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{idx}.xml"/>'
            )
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", xml_body)

        wb_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheets>{"".join(sheet_tags)}</sheets>'
            "</workbook>"
        )
        rels_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{"".join(rel_tags)}'
            "</Relationships>"
        )
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)

        if shared_strings is not None:
            si_xml = "".join(shared_strings)
            ss_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f"{si_xml}</sst>"
            )
            zf.writestr("xl/sharedStrings.xml", ss_xml)
    return buf.getvalue()


class TestEngineParity(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open(EXPECTED_PATH, "r", encoding="utf-8") as fh:
            cls.expected = json.load(fh)

    def _source_text_for_case(self, case: dict) -> str:
        name = case["name"]
        if name.startswith("inline_plain_pair"):
            return "P1 22 07 55.69 55 55 38.13\nP2 22 08 12.40 55 56 03.77\nP3 22 65 10.00 55 56 20.00\n"
        if name.startswith("inline_shrunk_warn"):
            return "101 22 07 55.69 N 55 55 38.13 E\n102 22 65 55.69 N 55 55 38.13 E\n"
        if name.startswith("roundtrip_style_"):
            st = name.removeprefix("roundtrip_style_")
            f09 = (CORPUS_DIR / "09_desktop_example.txt").read_text(encoding="utf-8")
            r09 = py_eng.convert(f09, {})
            tbl = py_eng.build_table(
                r09,
                {
                    "format": "DMS",
                    "ddDp": "auto",
                    "secDp": "auto",
                    "minDp": "auto",
                    "style": st,
                    "order": "latlon",
                    "delim": "match",
                    "header": "off",
                    "id": True,
                    "source": False,
                    "extras": False,
                },
            )
            return py_eng.to_text(tbl, "\t")
        fname = name.split(" [", 1)[0]
        return (CORPUS_DIR / fname).read_text(encoding="utf-8")

    def _assert_coord_equal(self, py_c, js_c, dp, label):
        if js_c is None:
            self.assertIsNone(py_c, label)
            return
        self.assertIsNotNone(py_c, label)
        self.assertEqual(py_c.v.neg, js_c["v"]["neg"], f"{label}.v.neg")
        self.assertEqual(str(py_c.v.num), js_c["v"]["num"], f"{label}.v.num")
        self.assertEqual(str(py_c.v.den), js_c["v"]["den"], f"{label}.v.den")
        self.assertEqual(py_c.kind, js_c["kind"], f"{label}.kind")
        self.assertEqual(py_c.dec, js_c["dec"], f"{label}.dec")
        self.assertEqual(py_c.parts, js_c["parts"], f"{label}.parts")
        self.assertEqual(py_c.packed, js_c["packed"], f"{label}.packed")
        self.assertEqual(py_c.colon, js_c["colon"], f"{label}.colon")
        self.assertEqual(py_c.marker, js_c["marker"], f"{label}.marker")
        self.assertEqual(py_c.hemi, js_c["hemi"], f"{label}.hemi")
        self.assertEqual(py_c.signed, js_c["signed"], f"{label}.signed")
        self.assertEqual(py_c.axis, js_c["axis"], f"{label}.axis")
        self.assertEqual(py_c.axis_final, js_c["axisFinal"], f"{label}.axisFinal")
        self.assertEqual(py_c.errs, js_c["errs"], f"{label}.errs")
        self.assertEqual(py_c.notes, js_c["notes"], f"{label}.notes")
        self.assertEqual(py_c.src, js_c["src"], f"{label}.src")
        self.assertEqual(py_eng.dd_str(py_c.v, dp["DD"]), js_c["ddAuto"], f"{label}.ddAuto")
        self.assertEqual(py_eng.dd_str(py_c.v, 10), js_c["dd10"], f"{label}.dd10")
        for st, js_val in js_c["dmsByStyle"].items():
            self.assertEqual(
                py_eng.fmt_dms(py_c.v, py_c.axis_final, dp["DMS"], st),
                js_val,
                f"{label}.dms[{st}]",
            )
        for st, js_val in js_c["ddmByStyle"].items():
            self.assertEqual(
                py_eng.fmt_ddm(py_c.v, py_c.axis_final, dp["DDM"], st),
                js_val,
                f"{label}.ddm[{st}]",
            )

    def test_full_js_python_parity(self):
        self.assertGreaterEqual(len(self.expected["cases"]), 15)
        for case in self.expected["cases"]:
            with self.subTest(case=case["name"]):
                text = self._source_text_for_case(case)
                res = py_eng.convert(text, case["convertOpt"])
                dp = py_eng.resolve_dp(res, case["tableOpt"])
                tbl = py_eng.build_table(res, case["tableOpt"])
                delim = (
                    (res.info.delim or ",")
                    if case["tableOpt"]["delim"] == "match"
                    else case["tableOpt"]["delim"]
                )

                ji = case["info"]
                pi = res.info
                self.assertEqual(pi.delim, ji["delim"])
                self.assertEqual(pi.dec_comma, ji["decComma"])
                self.assertEqual(pi.has_header, ji["hasHeader"])
                self.assertEqual(pi.header, ji["header"])
                self.assertEqual(pi.column_mode, ji["columnMode"])
                self.assertEqual(pi.layout, ji["layout"])
                self.assertEqual(pi.shape, ji["shape"])
                self.assertEqual(pi.order, ji["order"])
                self.assertEqual(pi.order_note, ji["orderNote"])
                self.assertEqual(pi.header_order, ji["headerOrder"])
                self.assertEqual(pi.header_lat, ji["headerLat"])
                self.assertEqual(pi.header_lon, ji["headerLon"])
                self.assertEqual(pi.suggest, ji["suggest"])
                self.assertEqual(pi.kinds, ji["kinds"])
                self.assertEqual(pi.single_name, ji["singleName"])
                self.assertEqual(pi.id_name, ji["idName"])
                self.assertEqual(
                    [{"idx": e.idx, "name": e.name} for e in pi.extra_cols],
                    ji["extraCols"],
                )
                self.assertEqual(pi.has_id, ji["hasId"])
                self.assertEqual(
                    {"dd": pi.auto.dd, "sec": pi.auto.sec, "min": pi.auto.min},
                    ji["auto"],
                )
                self.assertEqual(
                    {
                        "ok": pi.counts.ok,
                        "warn": pi.counts.warn,
                        "err": pi.counts.err,
                        "skip": pi.counts.skip,
                        "header": pi.counts.header,
                        "data": pi.counts.data,
                    },
                    ji["counts"],
                )
                self.assertEqual(pi.symbols, ji["symbols"])
                self.assertEqual(pi.colon, ji["colon"])
                self.assertEqual(pi.packed, ji["packed"])
                self.assertEqual(pi.plain, ji["plain"])
                self.assertEqual(pi.letters, ji["letters"])
                self.assertEqual(pi.signs, ji["signs"])
                self.assertEqual(pi.lon_first, ji["lonFirst"])

                self.assertEqual(len(res.rows), len(case["rows"]))
                for pr, jr in zip(res.rows, case["rows"]):
                    ctx = f"{case['name']} line {jr['line']}"
                    self.assertEqual(pr.line, jr["line"], ctx)
                    self.assertEqual(pr.raw, jr["raw"], ctx)
                    self.assertEqual(pr.fields, jr["fields"], ctx)
                    self.assertEqual(pr.status, jr["status"], ctx)
                    self.assertEqual(pr.id, jr["id"], ctx)
                    self.assertEqual(
                        [{"idx": e.idx, "text": e.text} for e in pr.extras],
                        jr["extras"],
                        ctx,
                    )
                    self.assertEqual(pr.errs, jr["errs"], ctx)
                    self.assertEqual(pr.notes, jr["notes"], ctx)
                    self.assertEqual(pr.lon_first, jr["lonFirst"], ctx)
                    self.assertEqual(pr.far, jr["far"], ctx)
                    self._assert_coord_equal(pr.lat, jr["lat"], dp, f"{ctx}.lat")
                    self._assert_coord_equal(pr.lon, jr["lon"], dp, f"{ctx}.lon")
                    self._assert_coord_equal(pr.single, jr["single"], dp, f"{ctx}.single")

                self.assertEqual(py_eng.to_text(tbl, delim), case["textOut"])
                self.assertEqual(py_eng.to_csv(tbl), case["csvOut"])
                self.assertEqual(py_eng.to_geojson(res, case["tableOpt"]), case["geojsonOut"])
                self.assertEqual(py_eng.to_kml(res, case["tableOpt"], case["name"]), case["kmlOut"])


class TestRegexAndCoreModules(unittest.TestCase):
    def test_stdlib_only_and_no_xml_import(self):
        core_dir = PLUGIN_ROOT / "dms_dd_converter" / "core"
        allowed = set(sys.stdlib_module_names) | {"__future__", "typing"}
        for pyfile in core_dir.glob("*.py"):
            tree = ast.parse(pyfile.read_text(encoding="utf-8"), filename=str(pyfile))
            for node in ast.walk(tree):
                if isinstance(node, ast.Import):
                    for alias in node.names:
                        top = alias.name.split(".")[0]
                        self.assertIn(top, allowed, f"{pyfile.name}: non-stdlib {top}")
                        self.assertNotEqual(top, "xml", f"{pyfile.name}: forbidden xml import")
                elif isinstance(node, ast.ImportFrom) and node.module:
                    top = node.module.split(".")[0]
                    self.assertIn(top, allowed, f"{pyfile.name}: non-stdlib {top}")
                    self.assertNotEqual(top, "xml", f"{pyfile.name}: forbidden xml import")

    def test_regex_and_unicode_rules(self):
        # Length-preserving normalization
        raw = "22\xba 07\u2032 55.69\u2033 N\u00a0\u221255\u02da 55\u2019 38.13'' E"
        norm = py_eng.normalize(raw)
        self.assertEqual(len(norm), len(raw))
        self.assertIn("22\xb0 07' 55.69\" N -55\xb0 55' 38.13\"  E", norm)

        # UNITRE is sticky and case-sensitive as in JS
        self.assertIsNotNone(py_eng.UNITRE.match("22Deg", 2))
        self.assertIsNone(py_eng.UNITRE.match("22DEG", 2))
        self.assertIsNone(py_eng.UNITRE.match("22Min", 2))
        self.assertIsNone(py_eng.UNITRE.match("22mN", 2))
        self.assertEqual(py_eng.UNITRE.match("22m55", 2).group(0), "m")

        # ASCII-only digits in tokenization (Arabic-Indic digits must not match)
        toks = py_eng.tokenize("\u0662\u0662.\u0665 \u0665\u0665.\u0665", 0, False)
        self.assertTrue(all(t.t == "brk" for t in toks))

        # Fullmatch avoids trailing newline trap in $ anchors
        self.assertTrue(py_eng.is_lat_name("Lat"))
        self.assertIsNone(py_eng._LAT_NAME_RE.fullmatch("lat\n"))
        self.assertFalse(py_eng.is_lat_name("Lat_EXTRA"))
        self.assertTrue(py_eng.is_lon_name("LONG_WGS84"))
        self.assertTrue(py_eng.is_id_name("BoreholeID"))
        self.assertEqual(py_eng.clean_id("Lat: P-01\u2013"), "P-01")

    def test_convenience_helpers(self):
        c_lat, errs, notes = py_eng.parse_single_coordinate("22° 07' 55.69\" N", axis="lat")
        self.assertIsNotNone(c_lat)
        self.assertEqual(errs, [])
        self.assertEqual(notes, [])
        self.assertEqual(py_eng.dd_str(c_lat.v, 6), "22.132136")

        c_bad, errs_bad, _ = py_eng.parse_single_coordinate("95° 00' 00\" N", axis="lat")
        self.assertIsNotNone(c_bad)
        self.assertTrue(any("90" in e for e in errs_bad))

        lat, lon, errs_comb, _ = py_eng.parse_combined_coordinate("22°07'55.69\"N 55°55'38.13\"E")
        self.assertEqual(errs_comb, [])
        self.assertIsNotNone(lat)
        self.assertIsNotNone(lon)
        self.assertEqual(py_eng.dd_str(lat.v, 6), "22.132136")
        self.assertEqual(py_eng.dd_str(lon.v, 6), "55.927258")

        self.assertIn("mm", py_eng.ground_resolution("DD", 8))
        self.assertIn("m", py_eng.ground_resolution("DMS", 2))

    def test_readers_decode_and_xlsx(self):
        self.assertEqual(py_read.decode_text("\ufeff22\xb0N".encode("utf-8")), "22\xb0N")
        self.assertEqual(py_read.decode_text("22\xb0N".encode("utf-16")), "22\xb0N")
        self.assertEqual(py_read.decode_text("22\xb0N".encode("cp1252")), "22\xb0N")

        sheet1 = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            "<sheetData>"
            '<row r="1">'
            '<c r="A1" t="s"><v>0</v></c>'
            '<c r="B1" t="s"><v>1</v></c>'
            '<c r="C1" t="inlineStr"><is><t>Note &amp; Tag</t></is></c>'
            "</row>"
            '<row r="2">'
            '<c r="A2" t="s"><v>2</v></c>'
            '<c r="B2" t="n"><v>22.132136464000001</v></c>'
            '<c r="C2" t="b"><v>1</v></c>'
            "</row>"
            "</sheetData></worksheet>"
        )
        shared = [
            "<si><t>ID</t></si>",
            "<si><r><t>Lat</t></r><r><t>_DD</t></r></si>",
            "<si><t><![CDATA[PT-01]]></t></si>",
        ]
        xlsx_bytes = _build_minimal_xlsx([("Coords", sheet1), ("Extra", "<worksheet/>")], shared)
        out = py_read.read_xlsx(xlsx_bytes)
        self.assertEqual(out["sheet"], "Coords")
        self.assertEqual(out["sheets"], ["Coords", "Extra"])
        self.assertEqual(
            out["text"],
            "ID\tLat_DD\tNote & Tag\nPT-01\t22.132136464\tTRUE",
        )

        # XXE / DOCTYPE rejection
        bad_sheet = '<!DOCTYPE foo [<!ENTITY xxe "bad">]><worksheet/>'
        bad_xlsx = _build_minimal_xlsx([("S1", bad_sheet)])
        with self.assertRaises(ValueError):
            py_read.read_xlsx(bad_xlsx)

        # Corrupt zip rejection
        with self.assertRaises(ValueError):
            py_read.read_xlsx(b"not a zip")


if __name__ == "__main__":
    unittest.main()
