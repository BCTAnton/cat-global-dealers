import sys
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import collect_ground_maintenance as gm  # noqa: E402


def dealer(lat, lon, name="D"):
    return gm.make_row("Test", name, "1 Main St", "Town", "IA", "US", "50000", lat, lon)


def workbook_row(lat, lon, postal="50000", country="United States"):
    return {"Latitude": lat, "Longitude": lon, "ZIP/Postal Code": postal, "Country": country}


class SweepTests(unittest.TestCase):
    def setUp(self):
        self.regions = {"test": (40.0, 44.0, -96.0, -92.0)}
        patcher = mock.patch.dict(gm.REGIONS, self.regions, clear=True)
        patcher.start()
        self.addCleanup(patcher.stop)
        delay = mock.patch.object(gm, "REQUEST_DELAY", 0)
        delay.start()
        self.addCleanup(delay.stop)

    def make_sweep(self, query, pool_rows, **kwargs):
        pool = gm.SeedPool(pool_rows)
        options = dict(cap=2, radius_miles=None, needs_postal=False,
                       countries={"United States"}, regions=("test",))
        options.update(kwargs)
        return gm.Sweep("Test", query, pool, **options)

    def test_capped_search_close_to_center_subdivides_cell(self):
        calls = []

        def query(lat, lon, postal, country):
            calls.append((lat, lon))
            # Two dealers right at the search point: capped and covers almost nothing.
            return [dealer(lat, lon), dealer(lat + 0.001, lon)], 2

        sweep = self.make_sweep(query, [workbook_row(41.1, -95.1), workbook_row(43.9, -92.1)])
        sweep.run()
        self.assertGreater(len(calls), 1)
        self.assertGreater(sweep.stats["capped_calls"], 1)

    def test_uncapped_search_with_known_radius_covers_cell(self):
        calls = []

        def query(lat, lon, postal, country):
            calls.append((lat, lon))
            return [dealer(lat, lon)], 1

        sweep = self.make_sweep(query, [workbook_row(41.1, -95.1)], radius_miles=500)
        sweep.run()
        self.assertEqual(len(calls), 1)

    def test_empty_uncapped_search_without_radius_is_not_treated_as_complete(self):
        def query(lat, lon, postal, country):
            return [], 0

        sweep = self.make_sweep(query, [workbook_row(41.1, -95.1)])
        sweep.run()
        # No radius and no results: nothing is known to be covered, so it keeps splitting.
        self.assertGreater(sweep.stats["calls"], 1)

    def test_cells_without_workbook_locations_are_not_searched(self):
        query = mock.Mock(return_value=([], 0))
        sweep = self.make_sweep(query, [workbook_row(10.0, -50.0)])
        sweep.run()
        query.assert_not_called()

    def test_postal_sweep_uses_nearest_workbook_postal_code(self):
        seen = []

        def query(lat, lon, postal, country):
            seen.append((postal, country))
            return [dealer(lat, lon)], 1

        sweep = self.make_sweep(query, [workbook_row(42.0, -94.0, "50010-1234")],
                                needs_postal=True, radius_miles=500)
        sweep.run()
        self.assertEqual(seen, [("50010", "United States")])


class FinalizeRowsTests(unittest.TestCase):
    def test_dealer_tiers_are_removed_from_products(self):
        rows = [{"Products": "Platinum", "State/Province": "Texas", "Country": "United States",
                 "ZIP/Postal Code": "75001"}]
        self.assertEqual(gm.finalize_rows("TYM", rows)[0]["Products"], "")

    def test_state_with_postal_is_split(self):
        rows = [{"Products": "Blue Diamond Dealer", "State/Province": "Ab T4H 1M5",
                 "Country": "Canada", "ZIP/Postal Code": ""}]
        row = gm.finalize_rows("LS Tractor", rows)[0]
        self.assertEqual(row["State/Province"], "Alberta")
        self.assertEqual(row["ZIP/Postal Code"], "T4H 1M5")
        self.assertEqual(row["Products"], "")

    def test_polaris_codes(self):
        rows = [{"Products": "UTV; KOL; SLG; Snowmobiles", "State/Province": "Ohio",
                 "Country": "United States", "ZIP/Postal Code": "43001"}]
        products = gm.finalize_rows("Polaris", rows)[0]["Products"]
        self.assertEqual(products, "UTV; Slingshot; Snowmobiles")

    def test_finalize_is_idempotent(self):
        rows = [{"Products": "Lawn Mowers; Vehicle; Loader", "State/Province": "Iowa",
                 "Country": "United States", "ZIP/Postal Code": "50001"}]
        once = gm.finalize_rows("Gravely", [dict(rows[0])])[0]
        twice = gm.finalize_rows("Gravely", [dict(once)])[0]
        self.assertEqual(once, twice)
        self.assertIn("UTV", once["Products"])


class ParserTests(unittest.TestCase):
    def test_kioti_card_parsing(self):
        page = (
            '<div\n  id="dealer_0_dealermap_x" data-name="Ronson Equipment" '
            'data-available-lines="tractors,zero-turn-mowers">'
            '"streetAddress": "18030 Wicker Ave ", "addressLocality": "Lowell", '
            '"addressRegion": "IN", "postalCode": "46356", "addressCountry": "US", '
            '"latitude": 41.290395, "longitude": -87.469564'
        )
        with mock.patch.object(gm, "http", return_value=page):
            rows, raw = gm.kioti_query(41.0, -87.0, "", "")
        self.assertEqual(raw, 1)
        self.assertEqual(rows[0]["Dealer Name"], "Ronson Equipment")
        self.assertEqual(rows[0]["State/Province"], "Indiana")
        self.assertEqual(rows[0]["Latitude"], 41.290395)
        self.assertIn("Zero Turn Mower", rows[0]["Products"])

    def test_ariens_excludes_national_retailers(self):
        data = [
            {"name": "Home Depot 1", "nationalRetailer": 1, "dealerClass": "NRT",
             "country": "US", "latitude": "41", "longitude": "-87"},
            {"name": "Local Dealer", "nationalRetailer": 0, "dealerClass": "DLR",
             "address1": "1 Main", "locality": "Town", "administrativeAreaLevel1": "IL",
             "postalCode": "60000", "country": "US", "latitude": "41", "longitude": "-87",
             "productTypes": ["LAWN", "SNOW"]},
        ]
        query = gm.ariens_family_query("ariens", "Ariens")
        with mock.patch.object(gm, "http_json", return_value=data):
            rows, raw = query(0, 0, "60000", "United States")
        self.assertEqual(raw, 2)
        self.assertEqual([r["Dealer Name"] for r in rows], ["Local Dealer"])
        self.assertEqual(rows[0]["Products"], "Lawn Mowers; Snow Blowers")

    def test_tym_combines_repeated_fetches(self):
        def record(rid, country="United States"):
            return {"id": rid, "properties": {
                "company": f"Dealer {rid}", "address": "1 Main", "city": "Town",
                "state": "Texas", "zip": "75001", "country": country,
                "google_maps_location": "32.1,-96.2,3a,75y", "dealer_category": "Gold"}}

        responses = [{"data": [record("1")]}, {"data": [record("1"), record("2"),
                                                        record("3", "Germany")]}]
        with mock.patch.object(gm, "http_json", side_effect=responses + [{"data": []}] * 10), \
                mock.patch.object(gm.time, "sleep"):
            rows, meta = gm.tym_rows()
        self.assertEqual(sorted(r["Dealer Name"] for r in rows), ["Dealer 1", "Dealer 2"])
        self.assertEqual(meta["records_returned"], 3)
        self.assertEqual(rows[0]["Latitude"], 32.1)


if __name__ == "__main__":
    unittest.main()
