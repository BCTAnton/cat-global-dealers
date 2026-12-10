import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import collect_yanmar_case as ycc  # noqa: E402


class YanmarAddressTests(unittest.TestCase):
    def test_street_city_state(self):
        parsed = ycc.parse_yanmar_address("1210 E 11th Street\nKearney\nNE", "us", "68847")
        self.assertEqual(parsed["street"], "1210 E 11th Street")
        self.assertEqual(parsed["city"], "Kearney")
        self.assertEqual(parsed["state"], "NE")
        self.assertEqual(parsed["postal"], "68847")
        self.assertFalse(parsed["city_only"])

    def test_street_city_state_zip_lines(self):
        parsed = ycc.parse_yanmar_address("1 Main St\nOmaha\nNE\n68102", "us")
        self.assertEqual((parsed["city"], parsed["state"], parsed["postal"]), ("Omaha", "NE", "68102"))

    def test_city_state_zip_on_one_line(self):
        parsed = ycc.parse_yanmar_address("865 W. Jericho Turnpike\nSmithown, NY 11787", "us", "11787")
        self.assertEqual(parsed["street"], "865 W. Jericho Turnpike")
        self.assertEqual(parsed["city"], "Smithown")
        self.assertEqual(parsed["state"], "NY")
        self.assertEqual(parsed["postal"], "11787")

    def test_city_only_address(self):
        parsed = ycc.parse_yanmar_address("Mount Vernon\nWA\n98274", "us", "98274")
        self.assertTrue(parsed["city_only"])
        self.assertEqual((parsed["city"], parsed["state"], parsed["postal"]), ("Mount Vernon", "WA", "98274"))

    def test_postal_taken_from_lines_when_zip_missing(self):
        parsed = ycc.parse_yanmar_address("5 Elm Rd\nLondon\nON\nN6A 1A1", "ca")
        self.assertEqual(parsed["postal"], "N6A 1A1")
        self.assertEqual(parsed["state"], "ON")

    def test_canada_full_province_name(self):
        parsed = ycc.parse_yanmar_address("1642 Hwy 6\nFreelton\nOntario", "ca", "L8B 1C1")
        self.assertEqual((parsed["city"], parsed["state"]), ("Freelton", "Ontario"))

    def test_street_only_city_from_title_and_pr_excluded(self):
        row, note = ycc.yanmar_record_to_row(
            {"title": "Ditch Witch Southwest - Odessa", "address": "7801 E Interstate 20\nTX",
             "country": "us", "zip": "79765", "lat": 31.88, "lng": -102.27, "cover_area": ["TX"]}
        )
        self.assertEqual((row["Address"], row["City"]), ("7801 E Interstate 20", "Odessa"))
        self.assertTrue(note)
        row, note = ycc.yanmar_record_to_row(
            {"title": "", "address": "Calle A\nBayamon\nPR", "country": "us", "lat": 18.4, "lng": -66.1}
        )
        self.assertIsNone(row)

    def test_canadian_dealer_in_us_feed(self):
        row, note = ycc.yanmar_record_to_row(
            {"title": "Boyd Equipment Ltd.", "address": "144 Greenview Drive\nHanwell\nNB",
             "country": "us", "zip": "E3C 0M7", "lat": 45.9, "lng": -66.7}
        )
        self.assertEqual((row["Country"], row["State/Province"]), ("Canada", "New Brunswick"))
        self.assertIn("Canada", note)

    def test_state_from_cover_area(self):
        parsed = ycc.parse_yanmar_address("5720 Nashville Rd, Bowling Green", "us", "42101", ["KY"])
        self.assertEqual(parsed["street"], "5720 Nashville Rd")
        self.assertEqual(parsed["city"], "Bowling Green")
        self.assertEqual(parsed["state"], "KY")

    def test_mexico(self):
        parsed = ycc.parse_yanmar_address(
            "Lázaro Cárdenas 790\nLa Nogalera, Guadalajara\nJal., México", "mx", "44470"
        )
        self.assertEqual(parsed["city"], "Guadalajara")
        self.assertEqual(parsed["street"], "Lázaro Cárdenas 790, La Nogalera")
        self.assertEqual(parsed["postal"], "44470")
        row, _ = ycc.yanmar_record_to_row(
            {"title": "Maquinaria y Generadores", "address": "Lázaro Cárdenas 790\nLa Nogalera, Guadalajara\nJal., México",
             "country": "mx", "zip": "44470", "lat": 20.6, "lng": -103.3}
        )
        self.assertEqual(row["State/Province"], "Jalisco")
        self.assertEqual(row["Country"], "Mexico")

    def test_title_is_street_uses_domain_name(self):
        record = {
            "title": "4128 Cedardale Road", "name": "4128 Cedardale Road",
            "address": "Mount Vernon\nWA\n98274", "country": "us", "zip": "98274",
            "url": "https://www.pacwestmachinery.com/", "lat": 48.38, "lng": -122.32,
        }
        row, note = ycc.yanmar_record_to_row(record)
        self.assertEqual(row["Address"], "4128 Cedardale Road")
        self.assertEqual(row["Dealer Name"], "Pacwestmachinery")
        self.assertEqual(row["State/Province"], "Washington")
        self.assertTrue(note)

    def test_name2_holds_street(self):
        record = {
            "title": "Ditch Witch Undercon - Rapid City 365 Americas Way",
            "name": "Ditch Witch Undercon - Rapid City", "name2": "365 Americas Way",
            "address": "Box Elder\nSD", "country": "us", "zip": "57719", "lat": 44.1, "lng": -103.1,
        }
        row, _ = ycc.yanmar_record_to_row(record)
        self.assertEqual(row["Dealer Name"], "Ditch Witch Undercon - Rapid City")
        self.assertEqual(row["Address"], "365 Americas Way")

    def test_row_format(self):
        row, note = ycc.yanmar_record_to_row(
            {"title": "C & I Equipment", "name": "C & I Equipment",
             "address": "1210 E 11th Street\nKearney\nNE", "country": "us",
             "lat": 40.68, "lng": -99.06}
        )
        self.assertEqual(note, "")
        self.assertEqual(list(row), ycc.MAIN_COLUMNS)
        self.assertEqual(row["Manufacturer"], "Yanmar")
        self.assertEqual(row["State/Province"], "Nebraska")
        self.assertEqual(row["Country"], "United States")
        self.assertEqual(row["Products"], "")
        self.assertEqual(row["Other Manufacturers"], "")
        self.assertEqual(row["County"], "")


class CaseMappingTests(unittest.TestCase):
    def test_us_record(self):
        row = ycc.case_record_to_row(
            {
                "dealerNumber": "101-061256C", "dealerName": "Border Equipment",
                "latitude": "33.6651", "longitude": "-84.3394",
                "shippingAddress1": "3185 Moreland Avenue", "shippingAddress2": "Suite 2",
                "shippingCity": "CONLEY", "shippingStateProv": "GA",
                "shippingZip": "30288", "countryCode": "US",
            }
        )
        self.assertEqual(row["Manufacturer"], "CASE")
        self.assertEqual(row["Address"], "3185 Moreland Avenue, Suite 2")
        self.assertEqual(row["City"], "Conley")
        self.assertEqual(row["State/Province"], "Georgia")
        self.assertEqual(row["Country"], "United States")
        self.assertEqual(row["Latitude"], 33.6651)
        self.assertEqual(row["Products"], "")

    def test_canada_record(self):
        row = ycc.case_record_to_row(
            {
                "dealerName": "Nors Construction Eq", "latitude": "43.65", "longitude": "-79.63",
                "shippingAddress1": "1640 Enterprise Rd", "shippingCity": "Mississauga",
                "shippingStateProv": "ON", "shippingZip": "l4w4l4", "countryCode": "CA",
            }
        )
        self.assertEqual(row["Country"], "Canada")
        self.assertEqual(row["State/Province"], "Ontario")
        self.assertEqual(row["ZIP/Postal Code"], "L4W4L4")

    def test_excluded_records(self):
        base = {"dealerName": "X", "latitude": "1", "longitude": "2", "countryCode": "US",
                "shippingStateProv": "TX"}
        self.assertIsNone(ycc.case_record_to_row({**base, "countryCode": "MX"}))
        self.assertIsNone(ycc.case_record_to_row({**base, "latitude": "bad"}))
        self.assertIsNone(ycc.case_record_to_row({**base, "shippingStateProv": "PR"}))


class CaseGridTests(unittest.TestCase):
    def test_grid_covers_both_countries(self):
        grid = ycc.case_grid()
        countries = {point[0] for point in grid}
        self.assertEqual(countries, {"US", "CA"})
        self.assertEqual(len(grid), len({(p[0], p[1], p[2]) for p in grid}))

    def test_children_only_when_capped(self):
        task = {"country": "US", "lat": 40.0, "lon": -90.0, "lat_sp": 2.0, "lon_sp": 2.6, "level": 0}
        self.assertEqual(ycc._children(task, {"at_cap": False, "new": 5}, {}), [])
        kids = ycc._children(task, {"at_cap": True, "new": 5}, {})
        self.assertEqual(len(kids), 4)
        self.assertTrue(all(k["lat_sp"] == 1.0 for k in kids))
        finest = {**task, "lat_sp": 0.25, "level": 3}
        self.assertEqual(ycc._children(finest, {"at_cap": True, "new": 5}, {}), [])


if __name__ == "__main__":
    unittest.main()
