import unittest
from unittest.mock import patch

import collect_na_ce_locations as collectors


class NormalizationTests(unittest.TestCase):
    def test_normalizes_source_fields_and_coordinates(self):
        row = collectors.make_row(
            "Wacker Neuson",
            "Example Dealer",
            "123 Main Street",
            "ann arbor",
            "MI",
            "US",
            "48103",
            42.28,
            -83.74,
            "Compaction; Pumps",
        )

        self.assertEqual(row["State/Province"], "Michigan")
        self.assertEqual(row["Country"], "United States")
        self.assertEqual(row["ZIP/Postal Code"], "48103")
        self.assertEqual(row["Products"], "Compaction; Pumps")
        self.assertEqual((row["Latitude"], row["Longitude"]), (42.28, -83.74))

    def test_rejects_nonfinite_and_out_of_range_coordinates(self):
        self.assertIsNone(collectors.numeric_coordinate(float("nan"), latitude=True))
        self.assertIsNone(collectors.numeric_coordinate(91, latitude=True))
        self.assertIsNone(collectors.numeric_coordinate(181, latitude=False))

    def test_deduplicates_same_location_and_merges_products(self):
        first = collectors.make_row(
            "Wacker Neuson",
            "Dealer A",
            "10 Main Street",
            "Toronto",
            "ON",
            "CA",
            "M5V 2T6",
            43.64,
            -79.39,
            "Compaction",
        )
        duplicate = collectors.make_row(
            "Wacker Neuson",
            "Dealer A Branch",
            "10 Main Street",
            "Toronto",
            "Ontario",
            "Canada",
            "M5V 2T6",
            43.64,
            -79.39,
            "Pumps",
        )

        result = collectors.deduplicate([first, duplicate])

        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]["Products"], "Compaction; Pumps")


class LocatorResponseTests(unittest.TestCase):
    def test_reads_wacker_geojson_feature_array(self):
        us_feature = {
            "type": "Feature",
            "geometry": {"type": "Point", "coordinates": [-79.5, 40.1]},
            "properties": {
                "name1": "Example Wacker Dealer",
                "name2": "Inc.",
                "address": {
                    "addressLine1": "1 Equipment Road",
                    "addressLine2": "",
                    "city": "Pittsburgh",
                    "state": {"name": "Pennsylvania"},
                    "country": {"isocode": "US"},
                    "postalCode": "15201",
                },
                "productGroups": [{"displayName": "Compaction"}],
            },
        }
        ca_feature = {
            **us_feature,
            "geometry": {"type": "Point", "coordinates": [-79.4, 43.7]},
            "properties": {
                **us_feature["properties"],
                "address": {
                    **us_feature["properties"]["address"],
                    "country": {"isocode": "CA"},
                    "city": "Toronto",
                },
            },
        }
        mx_feature = {
            **us_feature,
            "geometry": {"type": "Point", "coordinates": [-99.1, 19.4]},
            "properties": {
                **us_feature["properties"],
                "address": {
                    **us_feature["properties"]["address"],
                    "country": {"isocode": "MX"},
                    "city": "Mexico City",
                },
            },
        }
        with patch.object(
            collectors,
            "fetch_json",
            side_effect=[[us_feature], [ca_feature], [mx_feature]],
        ):
            rows, issues = collectors.wacker_rows()

        self.assertEqual(len(rows), 3)
        self.assertEqual({row["Country"] for row in rows}, {
            "United States",
            "Canada",
            "Mexico",
        })
        self.assertFalse(issues)

    def test_reads_kobelco_geojson_feature_array(self):
        feature = {
            "type": "Feature",
            "geometry": {"type": "Point", "coordinates": [-73.7, 42.7]},
            "properties": {
                "name": "Example Kobelco Dealer",
                "streetAddress": "2 Dealer Road",
                "city": "Albany",
                "state": "New York",
                "postalCode": "12205",
                "country": "United States",
            },
        }
        with patch.object(collectors, "fetch_json", return_value=[feature]):
            rows, issues = collectors.kobelco_rows()

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["Manufacturer"], "Kobelco")
        self.assertEqual((rows[0]["Latitude"], rows[0]["Longitude"]), (42.7, -73.7))
        self.assertFalse(issues)

    def test_parses_hitachi_json_string_payload(self):
        record = {
            "dealerName": "Example Hitachi Dealer",
            "dealerAddress": "39 JERSEY STREET, WEST BABYLON, NY, 11704",
            "country": ["US"],
            "stateProvince": ["New York"],
            "city": ["WEST BABYLON"],
            "subRegion": [""],
            "dealerProductCategories": ["compact-wheel-loader"],
            "latitude": 40.73,
            "longitude": -73.38,
        }
        with patch.object(
            collectors,
            "fetch_json",
            return_value={"dealerNetwork": {"dealerInfo": [record]}},
        ):
            rows, issues = collectors.hitachi_rows()

        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["City"], "West Babylon")
        self.assertEqual(rows[0]["State/Province"], "New York")
        self.assertEqual(rows[0]["ZIP/Postal Code"], "11704")
        self.assertEqual(rows[0]["Products"], "")
        self.assertFalse(issues)

    def test_develon_refines_searches_that_reach_ten_result_limit(self):
        origin = ("US", "Sample City", 40.0, -75.0)
        initial = [
            {
                "name": f"Dealer {index}",
                "address1": f"{index} Main Street",
                "city": "Sample City",
                "region": "PA",
                "postalCode": f"190{index:02d}",
                "countryCode": "US",
                "lat": 40 + index / 100,
                "lng": -75,
            }
            for index in range(10)
        ]
        with (
            patch.object(collectors, "origin_seeds", return_value=[origin]),
            patch.object(
                collectors,
                "fetch_json",
                side_effect=[initial, [], [], [], []],
            ) as fetch,
            patch.object(collectors.time, "sleep"),
        ):
            rows, issues, statuses = collectors.query_radius_api(
                collectors.DEVELON_URL,
                country_param="countryCode",
                longitude_param="lng",
                radius=None,
                delay_seconds=0.25,
                countries={"US"},
                manufacturer="DEVELON",
            )

        self.assertEqual(len(rows), 10)
        self.assertEqual(len(statuses), 5)
        self.assertTrue(statuses[0]["at_result_limit"])
        self.assertEqual(fetch.call_count, 5)
        self.assertFalse(issues)


if __name__ == "__main__":
    unittest.main()
