import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import match_colocated_dealers as mc  # noqa: E402


def listings(*records):
    names = mc.NameNormalizer({r["Manufacturer"] for r in records})
    return [mc.Listing(i, r, names) for i, r in enumerate(records)]


def rec(manufacturer, name, address, city="Town", lat=40.0, lon=-90.0, postal="50000",
        country="United States"):
    return {"Manufacturer": manufacturer, "Dealer Name": name, "Address": address,
            "City": city, "Country": country, "ZIP/Postal Code": postal,
            "Latitude": lat, "Longitude": lon}


class NormalizationTests(unittest.TestCase):
    def test_abbreviations_units_and_po_boxes(self):
        self.assertEqual(mc.normalize_address("1202 South State Street, Suite 4"),
                         mc.normalize_address("1202 S. State St."))
        self.assertEqual(mc.normalize_address("W9614 US Hwy 96, P.O. Box 170"),
                         mc.normalize_address("W9614 U.S. Highway 96"))

    def test_address_key_ignores_suffix_order_and_ordinals(self):
        key = lambda a: mc.address_key(mc.normalize_address(a))  # noqa: E731
        self.assertEqual(key("1202 East Main"), key("1202 E Main Street"))
        self.assertEqual(key("11560 42 Street S.E."), key("11560 SE 42nd St"))
        self.assertNotEqual(key("100 N Main St"), key("100 S Main St"))

    def test_brand_and_generic_words_are_ignored_in_names(self):
        names = mc.NameNormalizer({"Kubota"})
        a, b = names("Premier Kubota Equipment, Inc."), names("Premier Equip LLC")
        self.assertGreaterEqual(mc.name_similarity(a, b), mc.NAME_SIMILARITY)

    def test_town_name_alone_is_not_a_name_match(self):
        names = mc.NameNormalizer({"Bobcat", "Ariens"})
        a, b = names("Bobcat of Carnesville"), names("Shoemaker Equip - Carnesville")
        self.assertLess(mc.name_similarity(a, b, frozenset({"carnesville"})),
                        mc.NAME_SIMILARITY)


class PairRuleTests(unittest.TestCase):
    def test_same_address_is_confirmed(self):
        rows = listings(rec("Kubota", "Hagan's Outdoor Equipment", "325 Salem Dr"),
                        rec("Bad Boy", "Hagan's Outdoor Equipment", "325 Salem Drive",
                            lat=40.00002))
        confirmed, review = mc.find_pairs(rows)
        self.assertEqual([p["Basis"] for p in confirmed], ["Same address"])
        self.assertEqual(review, [])

    def test_same_address_different_names_is_labelled(self):
        rows = listings(rec("Bobcat", "Bobcat of Lewiston", "2121 Main Street"),
                        rec("Wacker Neuson", "Hahn Rental Center", "2121 Main St"))
        confirmed, _ = mc.find_pairs(rows)
        self.assertEqual(confirmed[0]["Basis"], "Same address (different dealer names)")

    def test_same_address_far_apart_needs_matching_names(self):
        rows = listings(
            rec("Kioti", "Swiderski Equipment", "N4660 Highway 45"),
            rec("DEVELON", "Swiderski Equipment, Inc.", "N4660 Hwy 45", lat=41.3),
            rec("Toro", "Unrelated Mowers", "N4660 Hwy 45", lat=41.3),
        )
        confirmed, review = mc.find_pairs(rows)
        pairs = {(rows[p["_a"]].manufacturer, rows[p["_b"]].manufacturer) for p in confirmed}
        self.assertIn(("Kioti", "DEVELON"), pairs)
        self.assertTrue(any("km apart" in p["Review Reason"] for p in review))

    def test_similar_name_nearby_is_confirmed(self):
        rows = listings(rec("Bobcat", "Weingartz", "46061 Van Dyke"),
                        rec("Toro", "WEINGARTZ", "46061 VAN DYKE AVE.", lat=40.0004,
                            city="Utica"))
        confirmed, _ = mc.find_pairs(rows)
        self.assertEqual(len(confirmed), 1)

    def test_nearby_different_business_goes_to_review(self):
        rows = listings(rec("Caterpillar", "Hawthorne Cat", "1520 Haleukana St"),
                        rec("Kubota", "Bacon-Universal Company", "1856 Haleukana St",
                            lat=40.0010))
        confirmed, review = mc.find_pairs(rows)
        self.assertEqual(confirmed, [])
        self.assertEqual(len(review), 1)

    def test_one_mile_apart_with_different_names_is_ignored(self):
        rows = listings(rec("Kubota", "Smith Kubota", "1 Main St"),
                        rec("Bobcat", "Jones Bobcat", "900 Highway 2", lat=40.015))
        confirmed, review = mc.find_pairs(rows)
        self.assertEqual((confirmed, review), ([], []))

    def test_same_manufacturer_is_never_paired(self):
        rows = listings(rec("Toro", "A", "1 Main St"), rec("Toro", "A", "1 Main St"))
        self.assertEqual(mc.find_pairs(rows), ([], []))


class AssignTests(unittest.TestCase):
    def test_comma_separated_other_manufacturers_with_linked_basis(self):
        rows = listings(
            rec("Kubota", "Hagan's Outdoor", "325 Salem Dr"),
            rec("Bad Boy", "Hagan's Outdoor", "325 Salem Drive"),
            rec("Ariens", "Hagans Outdoor Equipment", "325 Salem Dr Ste B", lat=40.0003),
        )
        confirmed, _ = mc.find_pairs(rows)
        other, basis, stats = mc.assign(rows, confirmed)
        self.assertEqual(other[0], "Ariens, Bad Boy")
        self.assertEqual(other[1], "Ariens, Kubota")
        self.assertIn("Bad Boy: Same address", basis[0])
        self.assertEqual(stats["locations_with_2plus_manufacturers"], 1)


if __name__ == "__main__":
    unittest.main()
