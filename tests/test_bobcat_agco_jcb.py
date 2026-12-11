import unittest

import collect_bobcat_agco_jcb as collectors


class AddressParsingTests(unittest.TestCase):
    def test_splits_north_american_address_and_normalizes_region(self):
        record = collectors.bobcat_record(
            {
                "sfmailing_label__c": "Example Bobcat",
                "bobc_address": "123 Main Street, Ann Arbor, MI, 48103, US",
                "sfmdm_id__c": "dealer-1",
                "bobc_latitude": 42.28,
                "bobc_longitude": -83.74,
                "bobc_accountproduct_dict": ["Compact Track Loader", "Tractor"],
            }
        )
        self.assertIsNotNone(record)
        self.assertEqual(record["Address"], "123 Main Street")
        self.assertEqual(record["City"], "Ann Arbor")
        self.assertEqual(record["State/Province"], "Michigan")
        self.assertEqual(record["Country"], "United States")
        self.assertEqual(
            record["Products"], "Compact Track Loader; Tractor"
        )

    def test_filters_bobcat_records_outside_north_america(self):
        record = collectors.bobcat_record(
            {
                "sfmailing_label__c": "Example Dealer",
                "bobc_address": "1 Main Street, Paris, IDF, 75001, France",
            }
        )
        self.assertIsNone(record)

    def test_rejects_unrecognized_postal_address(self):
        with self.assertRaises(ValueError):
            collectors.split_postal_address("Not a complete address")

    def test_tolerates_double_comma_typo_in_feed(self):
        street, city, region, postal, country = collectors.split_postal_address(
            "2822 Us 68 South, Bellefontaine,, OH, 43311, US"
        )
        self.assertEqual((street, city, region, postal), ("2822 Us 68 South", "Bellefontaine", "OH", "43311"))
        self.assertEqual(country, "United States")

    def test_still_rejects_empty_address(self):
        with self.assertRaises(ValueError):
            collectors.split_postal_address(", , , , ")

    def test_splits_address_with_missing_province(self):
        record = collectors.bobcat_record(
            {
                "sfmailing_label__c": "Example Canadian Dealer",
                "bobc_address": "16 Royce Ct, London, , N6E 1L1, CA",
            }
        )
        self.assertIsNotNone(record)
        self.assertEqual(record["City"], "London")
        self.assertEqual(record["State/Province"], "")
        self.assertEqual(record["ZIP/Postal Code"], "N6E 1L1")


class BobcatPaginationTests(unittest.TestCase):
    def test_repeats_passes_until_nothing_new_and_merges_them(self):
        def row(name):
            return {"Source Dealer ID": name, "Address": f"{name} Street", "Dealer Name": name}

        passes = [["a", "b"], ["b", "c"], ["a", "c"]]  # pass 2 finds c; pass 3 finds nothing new
        calls = []

        def fake_pass(token, org_id, delay, records, failures):
            names = passes[len(calls)]
            calls.append(token)
            for name in names:
                r = row(name)
                records.setdefault((r["Source Dealer ID"], r["Address"]), r)
            failures.append({"search_seed": "x", "error": "same error"})

        originals = collectors._bobcat_session, collectors._bobcat_pass
        collectors._bobcat_session = lambda: (f"token{len(calls)}", "org")
        collectors._bobcat_pass = fake_pass
        try:
            rows, failures = collectors.bobcat_rows(0)
        finally:
            collectors._bobcat_session, collectors._bobcat_pass = originals
        self.assertEqual(sorted(r["Dealer Name"] for r in rows), ["a", "b", "c"])
        self.assertEqual(len(calls), 3)
        self.assertEqual(calls, ["token0", "token1", "token2"])  # fresh token every pass
        self.assertEqual(len(failures), 1)  # repeated failures are reported once


class ManufacturerRecordTests(unittest.TestCase):
    def test_normalizes_agco_response_fields(self):
        row = collectors.agco_record(
            {
                "dealer_name": "Example Fendt Dealer",
                "dealer_code": "F-100",
                "address": {
                    "street": "5 Farm Road",
                    "city": "Wichita",
                    "state_code": "KS",
                    "state": "Kansas",
                    "postal_code": "67202",
                    "country_code": "US",
                    "latitude": 37.7,
                    "longitude": -97.3,
                },
                "website": "https://example.com",
                "phone": {"main": "555-0100"},
            },
            "Fendt (AGCO)",
            {"Country": "United States", "ZIP/Postal Code": "67202"},
            "https://locator.agcocorp.com/Fendt/en_us.html",
            99,
        )
        self.assertEqual(row["Manufacturer"], "Fendt (AGCO)")
        self.assertEqual(row["State/Province"], "Kansas")
        self.assertEqual(row["Latitude"], 37.7)
        self.assertEqual(row["Search Radius Miles"], 99)

    def test_normalizes_jcb_response_fields(self):
        row = collectors.jcb_record(
            {
                "id": "jcb-1",
                "name": "Example JCB",
                "address": "123 Main Street, Ann Arbor, MI, 48103, United States",
                "latlng": {"lat": 42.28, "lng": -83.74},
                "phone": "555-0100",
            },
            {"Country": "United States", "ZIP/Postal Code": "48103"},
        )
        self.assertIsNotNone(row)
        self.assertEqual(row["State/Province"], "Michigan")
        self.assertEqual(row["Source Dealer ID"], "jcb-1")
        self.assertEqual(row["Products"], "JCB dealer locator")


class OverlapTests(unittest.TestCase):
    def test_finds_close_cross_manufacturer_candidates_once(self):
        existing = [
            {
                "Manufacturer": "Caterpillar",
                "Dealer Name": "Cat Dealer",
                "Address": "1 Main Street",
                "City": "Ann Arbor",
                "Country": "United States",
                "Latitude": 42.28,
                "Longitude": -83.74,
            }
        ]
        new = [
            {
                "Manufacturer": "Bobcat",
                "Dealer Name": "Bobcat Dealer",
                "Address": "2 Main Street",
                "City": "Ann Arbor",
                "Country": "United States",
                "Latitude": 42.2801,
                "Longitude": -83.7401,
            }
        ]
        matches = collectors.overlap_rows(existing, new)
        self.assertEqual(len(matches), 1)
        self.assertEqual(matches[0]["Match Type"], "coordinate_co-location_within_100m")

    def test_deduplicates_same_address_across_locator_aliases(self):
        rows = [
            {
                "Manufacturer": "Bobcat",
                "Dealer Name": "Bobcat of Beckley",
                "Address": "1817 Ritter Dr.",
                "City": "Beckley",
                "Country": "United States",
                "ZIP/Postal Code": "25832",
                "Products": "Loaders",
            },
            {
                "Manufacturer": "Bobcat",
                "Dealer Name": "BOBCAT OF BECKLEY",
                "Address": "1817 Ritter Dr",
                "City": "Beckley",
                "Country": "United States",
                "ZIP/Postal Code": "25832",
                "Products": "Tractors",
            },
        ]
        deduplicated = collectors.dedupe_location_rows(rows)
        self.assertEqual(len(deduplicated), 1)
        self.assertEqual(deduplicated[0]["Dealer Name"], "Bobcat of Beckley")
        self.assertEqual(deduplicated[0]["Products"], "Loaders; Tractors")


if __name__ == "__main__":
    unittest.main()
