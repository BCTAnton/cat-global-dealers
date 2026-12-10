import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import Workbook
from shapely.geometry import box

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import fill_counties as fc  # noqa: E402

HEADERS = ["Manufacturer", "Dealer Name", "City", "County", "State/Province", "Country", "Latitude", "Longitude"]


def tiny_layer():
    # Two 1x1 degree squares at the equator, 1 degree apart; no network or cached files used.
    return fc.Layer([box(0, 0, 1, 1), box(2, 0, 3, 1)], ["Alpha County", "Beta County"], ["Kansas", "Texas"])


class LookupTests(unittest.TestCase):
    def setUp(self):
        self.layer = tiny_layer()

    def test_inside(self):
        self.assertEqual(self.layer.lookup(0.5, 0.5), ("Alpha County", "Kansas", "inside", 0.0))
        self.assertEqual(self.layer.lookup(0.5, 2.5)[:3], ("Beta County", "Texas", "inside"))

    def test_nearest_within_limit(self):
        # 0.01 degree east of Alpha's edge at the equator is about 1.1 km.
        name, state, method, metres = self.layer.lookup(0.5, 1.01)
        self.assertEqual((name, state, method), ("Alpha County", "Kansas", "nearest"))
        self.assertAlmostEqual(metres, 1112, delta=5)

    def test_none_beyond_limit(self):
        name, state, method, metres = self.layer.lookup(0.5, 1.5)
        self.assertEqual((name, state, method), ("", "", "none"))
        self.assertGreater(metres, 50_000)

    def test_nearest_limit_is_configurable(self):
        with mock.patch.object(fc, "NEAREST_LIMIT_M", 60_000.0):
            self.assertEqual(self.layer.lookup(0.5, 1.5)[2], "nearest")


class ProcessSheetTests(unittest.TestCase):
    def make_sheet(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "All Dealers"
        ws.append(HEADERS)
        ws.append(["Cat", "Has County", "A", "Existing County", "Kansas", "United States", 0.5, 0.5])
        ws.append(["Cat", "Blank Inside", "B", None, "Kansas", "United States", 0.5, 0.5])
        ws.append(["Cat", "Blank Nearest", "C", "  ", "Kansas", "United States", 0.5, 1.01])
        ws.append(["Cat", "Blank Far", "D", None, "Kansas", "United States", 0.5, 1.5])
        ws.append(["Cat", "Wrong State", "E", None, "Kansas", "United States", 0.5, 2.5])
        ws.append(["Cat", "No Coords", "F", None, "Kansas", "United States", None, None])
        ws.append(["Cat", "No Layer", "G", None, "X", "Brazil", 0.5, 0.5])
        return ws

    def test_fills_only_blank_cells(self):
        ws = self.make_sheet()
        before = [[c.value for c in row] for row in ws.iter_rows()]
        log = []
        filled = fc.process_sheet(ws, {"United States": tiny_layer()}, log, {})
        after = [[c.value for c in row] for row in ws.iter_rows()]
        county = HEADERS.index("County")
        self.assertEqual(filled, 3)
        self.assertEqual([r[county] for r in after[1:]],
                         ["Existing County", "Alpha County", "Alpha County", None, "Beta County", None, None])
        for old, new in zip(before, after):  # no other column changes
            self.assertEqual([v for i, v in enumerate(old) if i != county], [v for i, v in enumerate(new) if i != county])
        self.assertEqual(len(log), 6)  # the row with an existing County is not logged
        methods = {e["dealer"]: e["method"] for e in log}
        self.assertEqual(methods, {"Blank Inside": "inside", "Blank Nearest": "nearest", "Blank Far": "none",
                                   "Wrong State": "inside", "No Coords": "none", "No Layer": "none"})

    def test_state_mismatch_flagged_and_filled(self):
        ws = self.make_sheet()
        log = []
        fc.process_sheet(ws, {"United States": tiny_layer()}, log, {})
        flagged = [e for e in log if e["Coordinate Check"]]
        self.assertEqual([e["dealer"] for e in flagged], ["Wrong State"])
        self.assertEqual(flagged[0]["county_filled"], "Beta County")
        self.assertEqual(flagged[0]["mismatch_flag"], "boundary state Texas")
        self.assertIn("Texas", flagged[0]["Coordinate Check"])
        self.assertIn("Kansas", flagged[0]["Coordinate Check"])


    def test_canada_province_check_ignores_unrecognised_values(self):
        wb = Workbook()
        ws = wb.active
        ws.append(HEADERS)
        ws.append(["Cat", "Wrong Province", "A", None, "Alberta", "Canada", 0.5, 0.5])
        ws.append(["Cat", "Abbreviation", "B", None, "O.N.", "Canada", 0.5, 0.5])
        ws.append(["Cat", "City In State", "C", None, "Chambly, Qc", "Canada", 0.5, 0.5])
        layer = fc.Layer([box(0, 0, 1, 1)], ["Toronto"], ["Ontario"])
        log = []
        self.assertEqual(fc.process_sheet(ws, {"Canada": layer}, log, {}), 3)
        self.assertEqual([e["dealer"] for e in log if e["Coordinate Check"]], ["Wrong Province"])


class CanadaCacheTests(unittest.TestCase):
    def test_load_canada_reads_cdname_and_province(self):
        collection = {"type": "FeatureCollection", "source": "test", "features": [
            {"type": "Feature", "geometry": box(-80, 43, -79, 44).__geo_interface__,
             "properties": {"CDUID": "3520", "CDNAME": "Toronto", "PRUID": "35"}},
            {"type": "Feature", "geometry": box(-124, 49, -122, 50).__geo_interface__,
             "properties": {"CDUID": "5915", "CDNAME": "Greater Vancouver", "PRUID": "59"}},
        ]}
        with tempfile.TemporaryDirectory() as tmp:
            cache = Path(tmp) / "CAN_cd_2021.geojson"
            cache.write_text(json.dumps(collection), encoding="utf-8")
            with mock.patch.object(fc, "CAN_CD_CACHE", cache):
                layer = fc.load_canada()
        self.assertEqual(layer.lookup(43.7, -79.4)[:3], ("Toronto", "Ontario", "inside"))
        self.assertEqual(layer.lookup(49.25, -123.1)[:3], ("Greater Vancouver", "British Columbia", "inside"))


if __name__ == "__main__":
    unittest.main()
