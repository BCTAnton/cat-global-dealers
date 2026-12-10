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
