import tempfile
import unittest
from pathlib import Path

import dealer_intelligence as intelligence


class TaxonomyTests(unittest.TestCase):
    def setUp(self):
        self.taxonomy, self.terms = intelligence.load_taxonomy()

    def test_taxonomy_contains_expected_categories(self):
        self.assertEqual(len(self.taxonomy["categories"]), 19)

    def test_exact_terms_classify_and_broad_terms_stay_unclassified(self):
        self.assertEqual(
            intelligence.classify_product("Compact Track Loader", self.terms)["id"],
            "compact_track_loader",
        )
        self.assertIsNone(intelligence.classify_product("Machines", self.terms))
        self.assertIsNone(intelligence.classify_product("Construction", self.terms))
        self.assertIsNone(intelligence.classify_product("Agriculture", self.terms))

    def test_manufacturer_specific_exact_terms(self):
        self.assertEqual(
            intelligence.classify_product(
                "Tractors > Sub-Compact", self.terms, "Kubota"
            )["id"],
            "sub_compact_tractor",
        )
        self.assertIsNone(
            intelligence.classify_product(
                "Tractors > Sub-Compact", self.terms, "John Deere"
            )
        )


class IdentityAndParsingTests(unittest.TestCase):
    def test_stable_ids_normalize_text(self):
        self.assertEqual(
            intelligence.stable_id("dealer", "Kubota", "Main Street"),
            intelligence.stable_id("dealer", "KUBOTA", " Main Street "),
        )
        self.assertNotEqual(
            intelligence.stable_id("dealer", "Kubota", "Main Street"),
            intelligence.stable_id("dealer", "Caterpillar", "Main Street"),
        )

    def test_cat_html_table_parser(self):
        markup = """<table>
        <tr><th>Location ID</th><th>Name</th><th>Address</th><th>City</th>
        <th>Latitude</th><th>Longitude</th></tr>
        <tr><td>cat-1</td><td>Example CAT</td><td>1 Main St</td>
        <td>Albany</td><td>42.65</td><td>-73.75</td></tr></table>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cat.xls"
            path.write_text(markup, encoding="utf-8")
            result = intelligence.parse_cat_html(path)
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]["Location ID"], "cat-1")

    def test_cat_metadata_matches_name_city_state_country_and_coordinates(self):
        source_record = {
            "Manufacturer": "Caterpillar",
            "Dealer Name": "Example CAT",
            "City": "Albany",
            "State/Province": "NY",
            "Country": "United States",
            "Latitude": 42.65,
            "Longitude": -73.75,
            "Address": "1 Main St",
        }
        cat_record = {
            "Name": "Example CAT",
            "City": "Albany",
            "Address": "1 Main St, Albany, NY, 12207, United States",
            "Latitude": "42.65",
            "Longitude": "-73.75",
            "Location ID": "cat-1",
        }
        matches = intelligence.match_cat_metadata([source_record], [cat_record])
        self.assertEqual(len(matches), 1)

        cat_record["Latitude"] = "42.80"
        self.assertEqual(
            intelligence.match_cat_metadata([source_record], [cat_record]), {}
        )

        cat_record["Latitude"] = "42.65"
        cat_record["Address"] = "1 Main St, Toronto, ON, M5V 2T6, Canada"
        self.assertEqual(
            intelligence.match_cat_metadata([source_record], [cat_record]), {}
        )


class EvidenceScopeTests(unittest.TestCase):
    def test_branch_and_group_relationships_remain_separate(self):
        connection = intelligence.create_database(Path(":memory:"))
        try:
            cat_id = intelligence.upsert_manufacturer(
                connection, "Caterpillar", "equipment_oem", "verified", "test"
            )
            other_id = intelligence.upsert_manufacturer(
                connection, "Genie", "equipment_oem", "verified", "test"
            )
            group_id = intelligence.upsert_group(connection, "Example Group", None)
            connection.execute(
                """
                INSERT INTO dealerships(
                    dealer_id, physical_location_key, dealership_name, original_source
                ) VALUES (?, ?, ?, ?)
                """,
                ("dealer-1", "location-1", "Example CAT", "test"),
            )
            intelligence.insert_dealer_relationship(
                connection,
                dealer_id="dealer-1",
                group_id=None,
                manufacturer_id_value=cat_id,
                relationship_type="oem_locator_listing",
                evidence_scope="physical_location",
                confidence="high",
                verification_status="verified",
            )
            intelligence.insert_dealer_relationship(
                connection,
                dealer_id=None,
                group_id=group_id,
                manufacturer_id_value=other_id,
                relationship_type="official_group_brand_listing",
                evidence_scope="dealer_group",
                confidence="medium",
                verification_status="verified",
            )
            rows = connection.execute(
                """
                SELECT dealer_id, dealer_group_id, evidence_scope
                FROM dealer_manufacturers
                ORDER BY evidence_scope
                """
            ).fetchall()
            self.assertEqual(
                [(row["dealer_id"], row["dealer_group_id"], row["evidence_scope"])
                 for row in rows],
                [
                    (None, group_id, "dealer_group"),
                    ("dealer-1", None, "physical_location"),
                ],
            )
        finally:
            connection.close()

    def test_overlap_output_distinguishes_group_evidence_from_missing_data(self):
        connection = intelligence.create_database(Path(":memory:"))
        try:
            ids = {
                name: intelligence.upsert_manufacturer(
                    connection, name, "equipment_oem", "verified", "test"
                )
                for name in ("Alpha", "Beta", "Gamma")
            }
            shared_group = intelligence.upsert_group(connection, "Shared Group", None)
            other_group = intelligence.upsert_group(connection, "Other Group", None)
            for name in ("Alpha", "Beta"):
                intelligence.insert_dealer_relationship(
                    connection,
                    dealer_id=None,
                    group_id=shared_group,
                    manufacturer_id_value=ids[name],
                    relationship_type="official_group_brand_listing",
                    evidence_scope="dealer_group",
                    confidence="medium",
                    verification_status="verified",
                )
            intelligence.insert_dealer_relationship(
                connection,
                dealer_id=None,
                group_id=other_group,
                manufacturer_id_value=ids["Gamma"],
                relationship_type="official_group_brand_listing",
                evidence_scope="dealer_group",
                confidence="medium",
                verification_status="verified",
            )
            pairs = {
                (row["manufacturer_a"], row["manufacturer_b"]): row
                for row in intelligence.build_manufacturer_overlap(connection)
            }
            group_pair = pairs[("Alpha", "Beta")]
            self.assertEqual(group_pair["shared_dealer_groups"], 1)
            self.assertIn("group-scoped", group_pair["interpretation_note"])
            no_overlap = pairs[("Alpha", "Gamma")]
            self.assertEqual(no_overlap["shared_dealer_groups"], 0)
            self.assertIn("not proof", no_overlap["interpretation_note"])
        finally:
            connection.close()


if __name__ == "__main__":
    unittest.main()
