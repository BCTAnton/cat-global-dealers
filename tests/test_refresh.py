import shutil
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import refresh  # noqa: E402

MAIN = ["Manufacturer", "Other Manufacturers", "Dealer Name", "Address", "City", "County",
        "State/Province", "Country", "ZIP/Postal Code", "Latitude", "Longitude", "Products",
        "Match Basis"]
PAIR = ["Manufacturer A", "Dealer A", "Manufacturer B", "Dealer B"]
NOTES = ["Manufacturer", "Locations", "Collection Status", "Coverage / Limitation", "Official Locator"]


def dealer(brand, name):
    return [brand, None, name, "1 Main St", "Town", None, "Iowa", "United States", "50000",
            41.5, -93.5, None, None]


def make_workbook(path: Path) -> None:
    wb = Workbook()
    all_sheet = wb.active
    all_sheet.title = "All Dealers"
    all_sheet.append(MAIN)
    rows = [dealer("Caterpillar", "Cat A"), dealer("Bobcat", "Bob A"),
            dealer("Kioti", "Kio A"), dealer("Bobcat", "Bob B"), dealer("Caterpillar", "Cat B")]
    for row in rows:
        all_sheet.append(row)
    for brand in ("Caterpillar", "Bobcat", "Kioti"):
        ws = wb.create_sheet(brand)
        ws.append(MAIN)
        for row in rows:
            if row[0] == brand:
                ws.append(row)
    overlap = wb.create_sheet("Locator Overlap")
    overlap.append(PAIR)
    overlap.append(["Bobcat", "Bob A", "Caterpillar", "Cat A"])
    overlap.append(["Kioti", "Kio A", "Caterpillar", "Cat B"])
    overlap.append(["Caterpillar", "Cat B", "Bobcat", "Bob B"])
    notes = wb.create_sheet("NA CE Collection Notes")
    notes.append(NOTES)
    notes.append(["Yanmar", 256, "Collected", "x", "y"])
    notes.append(["Wacker Neuson", 3800, "Collected", "x", "y"])
    wb.save(path)


class RefreshTests(unittest.TestCase):
    def setUp(self):
        self.dir = Path(tempfile.mkdtemp())
        self.path = self.dir / "book.xlsx"
        make_workbook(self.path)
        self._backup_dir = refresh.BACKUP_DIR
        refresh.BACKUP_DIR = self.dir / "backups"

    def tearDown(self):
        refresh.BACKUP_DIR = self._backup_dir
        shutil.rmtree(self.dir)

    def values(self, sheet):
        wb = load_workbook(self.path, read_only=True)
        try:
            return [tuple(r) for r in wb[sheet].iter_rows(values_only=True)]
        finally:
            wb.close()

    def test_remove_brands_drops_rows_sheets_and_pairs_only_for_those_brands(self):
        removed = refresh.remove_brands(self.path, ("Bobcat",))
        rows = self.values("All Dealers")
        self.assertEqual([r[2] for r in rows[1:]], ["Cat A", "Kio A", "Cat B"])
        self.assertEqual(removed["All Dealers"], 2)
        wb = load_workbook(self.path, read_only=True)
        self.assertNotIn("Bobcat", wb.sheetnames)
        self.assertIn("Kioti", wb.sheetnames)
        wb.close()
        overlap = self.values("Locator Overlap")
        self.assertEqual(overlap[1:], [("Kioti", "Kio A", "Caterpillar", "Cat B")])
        self.assertEqual(len(self.values("NA CE Collection Notes")), 3)

    def test_count_brand_rows(self):
        self.assertEqual(refresh.count_brand_rows(self.path, ("Bobcat", "Kioti")),
                         {"Bobcat": 2, "Kioti": 1})

    def test_restore_other_notes_keeps_other_brands_but_not_refreshed_ones(self):
        snapshot = refresh.snapshot_notes(self.path)
        wb = load_workbook(self.path)
        wb.remove(wb["NA CE Collection Notes"])
        ws = wb.create_sheet("NA CE Collection Notes")
        ws.append(NOTES)
        ws.append(["Wacker Neuson", 3900, "Collected", "new", "y"])
        wb.save(self.path)
        added = refresh.restore_other_notes(self.path, snapshot, ("Wacker Neuson",))
        self.assertEqual(added, 1)
        notes = self.values("NA CE Collection Notes")
        self.assertEqual([(r[0], r[1]) for r in notes[1:]], [("Wacker Neuson", 3900), ("Yanmar", 256)])

    def test_failed_collector_restores_workbook(self):
        original = self.values("All Dealers")
        calls = []

        def runner(args):
            calls.append(Path(args[0]).name)
            return 1  # the collector fails

        code = refresh.refresh("bobcat", self.path, runner=runner)
        self.assertEqual(code, 1)
        self.assertEqual(calls, ["collect_bobcat_agco_jcb.py"])
        self.assertEqual(self.values("All Dealers"), original)
        self.assertEqual(len(list((self.dir / "backups").glob("*.xlsx"))), 1)

    def test_collect_first_failure_leaves_workbook_untouched(self):
        original = self.values("All Dealers")
        code = refresh.refresh("ground-maintenance", self.path, runner=lambda args: 1)
        self.assertEqual(code, 1)
        self.assertEqual(self.values("All Dealers"), original)

    def test_successful_refresh_runs_steps_in_order(self):
        calls = []

        def runner(args):
            calls.append([Path(args[0]).name] + [a for a in args[1:] if a.startswith("--")])
            if "--workbook-only" in args:
                # Stand-in for the collector: re-add one Kioti row and its sheet.
                wb = load_workbook(self.path)
                wb["All Dealers"].append(dealer("Kioti", "Kio New"))
                ws = wb.create_sheet("Kioti")
                ws.append(MAIN)
                wb.save(self.path)
            return 0

        code = refresh.refresh("ground-maintenance", self.path, collect_brands=["Toro"], runner=runner)
        self.assertEqual(code, 0)
        self.assertEqual(calls[0][0], "collect_ground_maintenance.py")
        self.assertIn("--skip-workbook", calls[0])
        self.assertIn("--brands", calls[0])
        self.assertEqual(calls[1][0], "collect_ground_maintenance.py")
        self.assertIn("--workbook-only", calls[1])
        self.assertEqual([c[0] for c in calls[2:]], ["fill_counties.py", "match_colocated_dealers.py"])
        names = [r[2] for r in self.values("All Dealers")[1:]]
        self.assertEqual(names, ["Cat A", "Bob A", "Bob B", "Cat B", "Kio New"])

    def test_brand_that_comes_back_much_smaller_is_rolled_back(self):
        wb = load_workbook(self.path)
        for i in range(30):
            wb["All Dealers"].append(dealer("Bobcat", f"Bob extra {i}"))
        wb.save(self.path)
        original = self.values("All Dealers")

        def runner(args):
            return 0  # the collector "succeeds" but adds no Bobcat rows back

        code = refresh.refresh("bobcat", self.path, runner=runner)
        self.assertEqual(code, 1)
        self.assertEqual(self.values("All Dealers"), original)

    def test_case_checkpoint_is_set_aside_and_restored_on_failure(self):
        root = self.dir / "project"
        checkpoint = root / "na_ce_locations_output" / "case_checkpoint.json"
        checkpoint.parent.mkdir(parents=True)
        checkpoint.write_text('{"calls": {}, "dealers": {}}', encoding="utf-8")
        seen = []

        def runner(args):
            seen.append(checkpoint.exists())
            return 1  # collection fails

        original_root = refresh.ROOT
        refresh.ROOT = root
        try:
            code = refresh.refresh("yanmar-case", self.path, runner=runner)
        finally:
            refresh.ROOT = original_root
        self.assertEqual(code, 1)
        self.assertEqual(seen, [False])  # the collector ran without the old checkpoint
        self.assertTrue(checkpoint.exists())  # and it was put back after the failure

    def test_dry_run_changes_nothing(self):
        original = self.path.read_bytes()
        code = refresh.refresh("construction", self.path, dry_run=True,
                               runner=lambda args: self.fail("dry run must not run anything"))
        self.assertEqual(code, 0)
        self.assertEqual(self.path.read_bytes(), original)
        self.assertFalse((self.dir / "backups").exists())

    def test_group_brands_match_the_collectors(self):
        import collect_ground_maintenance
        import collect_na_ce_locations
        self.assertEqual(refresh.GROUPS["construction"]["brands"], collect_na_ce_locations.MANUFACTURERS)
        self.assertEqual(refresh.GROUPS["ground-maintenance"]["brands"], collect_ground_maintenance.BRANDS)


if __name__ == "__main__":
    unittest.main()
