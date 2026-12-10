import json
import unittest

import collect_linde_toro_locations as collectors


class LindeParsingTests(unittest.TestCase):
    def test_keeps_only_requested_north_american_countries(self):
        payload = {
            "status": 200,
            "dealer_locations": [
                {
                    "dealer_id": "us-1",
                    "dba_dealer_name": "US Dealer",
                    "street": "1 Main St",
                    "city": "Austin",
                    "state": "Texas",
                    "country": "United States",
                    "postal_code": "78701",
                    "latitude": "30.2672",
                    "longitude": "-97.7431",
                },
                {
                    "dealer_id": "ca-1",
                    "name": "Canada Dealer",
                    "city": "Toronto",
                    "state": "Ontario",
                    "country": "Canada",
                    "postal_code": "M5V 2T6",
                },
                {
                    "dealer_id": "mx-1",
                    "name": "Mexico Dealer",
                    "city": "Monterrey",
                    "state": "Nuevo León",
                    "country": "Mexico",
                    "postal_code": "64000",
                },
                {
                    "dealer_id": "do-1",
                    "name": "Outside Scope",
                    "country": "Dominican Republic",
                },
            ],
        }
        rows = collectors.linde_locations(json.dumps(payload))
        self.assertEqual(len(rows), 3)
        self.assertEqual(
            {row["Country"] for row in rows},
            {"United States", "Canada", "Mexico"},
        )
        self.assertEqual(rows[0]["Dealer Name"], "US Dealer")
        self.assertEqual(rows[0]["Latitude"], 30.2672)

    def test_invalid_linde_payload_is_not_silently_ignored(self):
        with self.assertRaises(ValueError):
            collectors.linde_locations('{"status":500}')


class ToroParsingTests(unittest.TestCase):
    def test_parses_embedded_result_json_and_pagination(self):
        html = """
        <script>
        Toro.locatorResultItems = function () { return {
          locations: [{"DealerId":"t-1","Name":"Toro Dealer",
          "Address":{"AddressLine1":"1 Main St","City":"Austin","Country":"US"},
          "Latitude":30.0,"Longitude":-97.0}],
          directionsButtonLabel: "Directions"
        }; };
        </script>
        <a class="page-link" href="?page=2">2</a>
        """
        locations, pages = collectors.parse_toro_page(html)
        self.assertEqual(len(locations), 1)
        self.assertEqual(locations[0]["DealerId"], "t-1")
        self.assertEqual(pages, [1, 2])

    def test_explicit_no_data_page_is_an_empty_result(self):
        html = '<div class="alert alert-danger" role="alert">There was no data found.</div>'
        locations, pages = collectors.parse_toro_page(html)
        self.assertEqual(locations, [])
        self.assertEqual(pages, [1])

    def test_unrecognized_toro_html_fails_explicitly(self):
        with self.assertRaises(ValueError):
            collectors.parse_toro_page("<html><body>Unexpected response</body></html>")


class OverlapTests(unittest.TestCase):
    def test_match_types_distinguish_exact_nearby_and_distant(self):
        first = {
            "Address": "1 Main St",
            "City": "Austin",
            "Country": "United States",
            "Latitude": 30.2672,
            "Longitude": -97.7431,
        }
        exact = {**first}
        self.assertEqual(collectors.match_type(first, exact)[0], "exact_address_co-location")

        nearby = {
            **first,
            "Address": "2 Main St",
            "Latitude": 30.2673,
        }
        self.assertEqual(
            collectors.match_type(first, nearby)[0],
            "coordinate_co-location_within_100m",
        )

        distant = {**first, "Latitude": 30.35}
        self.assertEqual(
            collectors.match_type(first, distant)[0],
            "address_match_with_coordinate_conflict",
        )
        different_address = {**distant, "Address": "99 Other St"}
        self.assertIsNone(collectors.match_type(first, different_address)[0])

    def test_overlap_pairs_are_not_duplicated_directionally(self):
        linde = {
            "Manufacturer": "Linde Material Handling",
            "Dealer Name": "Linde",
            "Address": "1 Main St",
            "City": "Austin",
            "Country": "United States",
            "Latitude": 30.2672,
            "Longitude": -97.7431,
            "Source Dealer ID": "l-1",
            "Source URL": collectors.LINDE_LOCATOR,
        }
        toro = {
            **linde,
            "Manufacturer": "Toro",
            "Dealer Name": "Toro",
            "Source Dealer ID": "t-1",
            "Source URL": collectors.TORO_LOCATOR,
        }
        rows = collectors.build_overlaps([linde], [toro], [])
        pairs = [
            row for row in rows
            if {row["Manufacturer A"], row["Manufacturer B"]}
            == {"Linde Material Handling", "Toro"}
        ]
        self.assertEqual(len(pairs), 1)


if __name__ == "__main__":
    unittest.main()
