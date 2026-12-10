import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

import normalize_dealer_products as normalizer


class ProductNormalizationTests(unittest.TestCase):
    def setUp(self):
        (
            self.categories,
            self.terms,
            self.scoped_terms,
            self.phrases,
        ) = normalizer.load_taxonomy()

    def classify(self, value, manufacturers=None):
        return normalizer.classify_product(
            value,
            manufacturers or set(),
            self.categories,
            self.terms,
            self.scoped_terms,
            self.phrases,
        )

    def test_taxonomy_uses_the_requested_standard_labels_and_order(self):
        self.assertEqual(
            [category["name"] for category in self.categories],
            [
                "Compact Track Loader",
                "Skid Steer Loader",
                "Mini Excavator",
                "Sub-Compact Tractor",
                "Compact Tractor",
                "Utility Tractor",
                "Zero Turn Mower",
                "Forklift",
                "Power Generator",
                "Light Tower",
                "Portable Air Compressor",
                "Heavy excavator",
                "mini track loader",
                "compact wheel loader",
                "telehandler",
                "UTV",
                "Light Compaction",
                "Backhoe Loaders",
                "Attachments",
            ],
        )

    def test_explicit_aliases_and_fuzzy_plural_map_to_requested_labels(self):
        expected = {
            "CTL": "Compact Track Loader",
            "Compact Track Loaders": "Compact Track Loader",
            "SSL": "Skid Steer Loader",
            "Skid Steer": "Skid Steer Loader",
            "CWL": "compact wheel loader",
            "BHL": "Backhoe Loaders",
            "Mini Ex": "Mini Excavator",
            "Compact Excavator": "Mini Excavator",
            "Wheel Loader": "compact wheel loader",
            "Telehandlers": "telehandler",
            "Utility Vehicles": "UTV",
            "Air Compressors": "Portable Air Compressor",
            "Towable Generators": "Power Generator",
            "Light Towers": "Light Tower",
            "Attachments & Implements": "Attachments",
        }
        for source, category in expected.items():
            with self.subTest(source=source):
                result = self.classify(source)
                self.assertIsNotNone(result)
                self.assertEqual(result["category"], category)

    def test_fuzzy_typo_maps_only_when_a_clear_match_exists(self):
        result = self.classify("Compact Track Loadre")
        self.assertIsNotNone(result)
        self.assertEqual(result["category"], "Compact Track Loader")
        self.assertEqual(result["method"], "fuzzy")

    def test_user_provided_tractor_ranges_are_supported(self):
        expected = {
            "Tractors <25 HP": "Sub-Compact Tractor",
            "Tractors 25-65 HP": "Compact Tractor",
            "Tractors 65-140 HP": "Utility Tractor",
        }
        for source, category in expected.items():
            with self.subTest(source=source):
                self.assertEqual(self.classify(source)["category"], category)

    def test_ambiguous_or_unrelated_products_require_review(self):
        self.assertIsNone(self.classify("Excavator"))
        self.assertIsNone(self.classify("Large Wheel Loader"))
        self.assertIsNone(self.classify("Mystery Product"))

    def test_splits_multiple_products_and_preserves_category_order(self):
        self.assertEqual(
            normalizer.split_products("CTL; SSL, Telehandlers"),
            ["CTL", "SSL", "Telehandlers"],
        )


class DatasetBuildTests(unittest.TestCase):
    def _write_workbook(self, path, sheet_name, headers, rows):
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = sheet_name
        worksheet.append(headers)
        for row in rows:
            worksheet.append(row)
        workbook.save(path)

    def test_build_uses_only_brand_research_workbook(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            input_path = root / "brand_research.xlsx"
            output_path = root / "normalized.xlsx"
            self._write_workbook(
                input_path,
                "All Dealers",
                normalizer.SOURCE_HEADERS,
                [
                    [
                        "Caterpillar",
                        "John Deere",
                        "North Dealer",
                        "1 Main St",
                        "Omaha",
                        "Sedgwick",
                        "Nebraska",
                        "United States",
                        "68102",
                        41.25,
                        -95.9,
                        "CTL; SSL; Mystery Product",
                        "https://example.com",
                        "branch",
                    ],
                    [
                        "Massey Ferguson (AGCO)",
                        "",
                        "Non-core Dealer",
                        "2 Main St",
                        "Wichita",
                        "Sedgwick",
                        "Kansas",
                        "United States",
                        "67202",
                        37.7,
                        -97.3,
                        "Compact Track Loader",
                        "https://example.org",
                        "group",
                    ],
                ],
            )

            (
                dealer_rows,
                mapping_rows,
                unmatched_rows,
                category_rows,
                summary,
            ) = normalizer.build_normalized_dataset(input_path)

            self.assertEqual(len(dealer_rows), 1)
            self.assertEqual(summary["source workbook rows"], 2)
            self.assertEqual(summary["core manufacturer dealer rows"], 1)
            self.assertEqual(summary["non-core manufacturer rows skipped"], 1)
            north = dealer_rows[0]
            self.assertEqual(north["Dealer Name"], "North Dealer")
            self.assertEqual(north["Manufacturer"], "Caterpillar")
            self.assertEqual(north["Other Manufacturers"], "John Deere")
            self.assertEqual(
                north["Products"],
                "Compact Track Loader; Skid Steer Loader",
            )
            self.assertEqual(
                {row["Original Product Name"] for row in unmatched_rows},
                {"Mystery Product"},
            )
            mapped_ssl = next(
                row
                for row in mapping_rows
                if row["Original Product Name"] == "SSL"
            )
            self.assertEqual(
                mapped_ssl["Normalized Product Name"], "Skid Steer Loader"
            )
            self.assertEqual(
                [row["Normalized Product Name"] for row in category_rows],
                [category["name"] for category in normalizer.load_taxonomy()[0]],
            )

            normalizer.write_output(
                output_path,
                dealer_rows,
                mapping_rows,
                unmatched_rows,
                category_rows,
                summary,
            )
            workbook = load_workbook(output_path, read_only=True, data_only=True)
            try:
                self.assertEqual(
                    workbook.sheetnames,
                    [
                        "All Dealers",
                        "Product Mapping",
                        "Unmatched Products",
                        "Category Statistics",
                        "Update Summary",
                    ],
                )
                self.assertEqual(
                    tuple(next(workbook["All Dealers"].iter_rows(values_only=True))),
                    normalizer.SOURCE_HEADERS,
                )
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main()
