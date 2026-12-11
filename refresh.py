"""Refresh one group of brands in the main workbook with a single command.

Usage (from the project folder):

    .venv\\Scripts\\python.exe refresh.py ground-maintenance
    .venv\\Scripts\\python.exe refresh.py construction --dry-run

Groups:
    construction        Wacker Neuson, Kobelco, Hitachi, Hyundai CE, DEVELON
    yanmar-case         Yanmar, CASE
    ground-maintenance  Kioti, TYM, LS Tractor, Toro, Bad Boy, Polaris, Ariens, Gravely
    bobcat              Bobcat

What it does, in order:
  1. Saves a backup of the workbook in archive\\previous_workbooks\\.
  2. Removes the group's old rows: its brand sheets, its All Dealers rows and its
     Locator Overlap / Co-location rows. (For yanmar-case and ground-maintenance it
     collects first and removes second, because those collectors choose where to
     search from the dealers already in the workbook.)
  3. Runs the group's collector, which adds the fresh rows.
  4. Puts back collection-notes rows for other brands that the collector dropped.
  5. Runs fill_counties.py and match_colocated_dealers.py.

If collection fails, the workbook is restored from the backup automatically.
Caterpillar, Kubota and John Deere have no collector here and are never touched.
"""

from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Callable

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
BACKUP_DIR = ROOT / "archive" / "previous_workbooks"
ALL_DEALERS = "All Dealers"
# Sheets whose rows name two manufacturers (Manufacturer A / Manufacturer B).
PAIR_SHEETS = ("Locator Overlap", "Co-location Matches", "Co-location Review")
NOTES_SHEETS = ("NA CE Collection Notes", "Ground Maint Collection Notes", "Linde Collection Notes")
# If a brand comes back with less than half its previous rows, treat it as a failed
# collection and restore the workbook (only for brands with at least 20 rows before).
MAX_SHRINK = 0.5
MIN_ROWS_FOR_SHRINK_CHECK = 20

GROUPS: dict[str, dict] = {
    "construction": {
        "brands": ("Wacker Neuson", "Kobelco", "Hitachi", "Hyundai Construction Equipment", "DEVELON"),
        "script": "collect_na_ce_locations.py",
        "collect_first": False,
        "fresh_output_dir": True,
    },
    "yanmar-case": {
        "brands": ("Yanmar", "CASE"),
        "script": "collect_yanmar_case.py",
        "collect_first": True,
        "fresh_output_dir": False,
        "checkpoint": "na_ce_locations_output/case_checkpoint.json",
    },
    "ground-maintenance": {
        "brands": ("Kioti", "TYM", "LS Tractor", "Toro", "Bad Boy", "Polaris", "Ariens", "Gravely"),
        "script": "collect_ground_maintenance.py",
        "collect_first": True,
        "fresh_output_dir": False,
    },
    "bobcat": {
        "brands": ("Bobcat",),
        "script": "collect_bobcat_agco_jcb.py",
        "collect_first": False,
        "fresh_output_dir": True,
    },
}

Runner = Callable[[list[str]], int]


def run_command(args: list[str]) -> int:
    """Run a project script with this Python, showing its output live."""
    print("\n>>", " ".join(Path(a).name if a.endswith(".py") else a for a in args), flush=True)
    return subprocess.call([sys.executable, *args], cwd=ROOT)


def check_not_open(path: Path) -> None:
    lock = path.with_name(f"~${path.name}")
    if lock.exists():
        raise SystemExit(f"{path.name} is open in Excel. Close it and run again. Nothing was changed.")
    try:
        with path.open("ab"):
            pass
    except PermissionError:
        raise SystemExit(f"{path.name} is locked. Close it in Excel and run again. Nothing was changed.")


def _column(header: list, name: str) -> int | None:
    return header.index(name) if name in header else None


def _rewrite_rows(ws, keep: list[tuple]) -> None:
    """Replace every data row of a sheet with `keep`, leaving the header row as it is."""
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for values in keep:
        ws.append(list(values))
    ws.auto_filter.ref = ws.dimensions


def count_brand_rows(path: Path, brands: tuple[str, ...]) -> dict[str, int]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        rows = workbook[ALL_DEALERS].iter_rows(values_only=True)
        header = list(next(rows))
        index = header.index("Manufacturer")
        counts = {brand: 0 for brand in brands}
        for values in rows:
            if values[index] in counts:
                counts[values[index]] += 1
        return counts
    finally:
        workbook.close()


def remove_brands(path: Path, brands: tuple[str, ...]) -> dict[str, int]:
    """Remove the brands' sheets and rows from the workbook. Writes via a checked temp file."""
    brand_set = set(brands)
    workbook = load_workbook(path)
    if ALL_DEALERS not in workbook.sheetnames:
        raise ValueError(f"{path.name} has no {ALL_DEALERS} sheet.")
    removed: dict[str, int] = {}
    expected_all: list[tuple] = []

    for ws in workbook.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header = list(rows[0])
        if ws.title == ALL_DEALERS:
            index = header.index("Manufacturer")
            keep = [r for r in rows[1:] if r[index] not in brand_set]
            expected_all = [tuple(rows[0]), *keep]
        elif ws.title in PAIR_SHEETS:
            a, b = _column(header, "Manufacturer A"), _column(header, "Manufacturer B")
            if a is None or b is None:
                continue
            keep = [r for r in rows[1:] if r[a] not in brand_set and r[b] not in brand_set]
        else:
            continue
        if len(keep) != len(rows) - 1:
            removed[ws.title] = len(rows) - 1 - len(keep)
            _rewrite_rows(ws, keep)

    for brand in brands:
        if brand in workbook.sheetnames:
            removed[f"sheet {brand}"] = workbook[brand].max_row - 1
            workbook.remove(workbook[brand])

    sheet_names = list(workbook.sheetnames)
    handle, temp_name = tempfile.mkstemp(prefix=f".{path.stem}_", suffix=".tmp.xlsx", dir=path.parent)
    os.close(handle)
    temp = Path(temp_name)
    try:
        workbook.save(temp)
        workbook.close()
        check = load_workbook(temp, read_only=True, data_only=True)
        try:
            if check.sheetnames != sheet_names:
                raise ValueError("Sheet list did not validate after removal.")
            got = [tuple(r) for r in check[ALL_DEALERS].iter_rows(values_only=True)]
            if got != expected_all:
                raise ValueError("All Dealers rows did not validate after removal.")
        finally:
            check.close()
        os.replace(temp, path)
    finally:
        if temp.exists():
            temp.unlink()
    return removed


def snapshot_notes(path: Path) -> dict[str, list[tuple]]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        return {name: [tuple(r) for r in workbook[name].iter_rows(values_only=True)]
                for name in NOTES_SHEETS if name in workbook.sheetnames}
    finally:
        workbook.close()


def restore_other_notes(path: Path, snapshot: dict[str, list[tuple]], brands: tuple[str, ...]) -> int:
    """Re-add notes rows for brands outside the group that a collector dropped."""
    workbook = load_workbook(path)
    added = 0
    for name, rows in snapshot.items():
        if not rows:
            continue
        header = list(rows[0])
        index = _column(header, "Manufacturer")
        if index is None:
            continue
        if name in workbook.sheetnames:
            ws = workbook[name]
        else:
            ws = workbook.create_sheet(name)
            ws.append(header)
        present = {r[index] for r in ws.iter_rows(min_row=2, values_only=True)}
        for values in rows[1:]:
            manufacturer = values[index]
            if manufacturer and manufacturer not in present and manufacturer not in brands:
                ws.append(list(values))
                present.add(manufacturer)
                added += 1
    if added:
        handle, temp_name = tempfile.mkstemp(prefix=f".{path.stem}_", suffix=".tmp.xlsx", dir=path.parent)
        os.close(handle)
        temp = Path(temp_name)
        try:
            workbook.save(temp)
            os.replace(temp, path)
        finally:
            if temp.exists():
                temp.unlink()
    workbook.close()
    return added


def refresh(group: str, path: Path = WORKBOOK, dry_run: bool = False,
            collect_brands: list[str] | None = None, extra: list[str] | None = None,
            runner: Runner = run_command) -> int:
    spec = GROUPS[group]
    brands: tuple[str, ...] = spec["brands"]
    script = str(ROOT / spec["script"])
    extra = list(extra or [])
    if not path.exists():
        raise SystemExit(f"Workbook not found: {path}")

    before = count_brand_rows(path, brands)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    workbook_args = ["--master-workbook" if group == "bobcat" else "--workbook", str(path)]
    if spec["fresh_output_dir"]:
        workbook_args += ["--output-dir", str(ROOT / f"refresh_{group}_{stamp}_output")]
    if spec["collect_first"]:
        brand_args = ["--brands", *collect_brands] if collect_brands else []
        collect_cmd = [script, *workbook_args, "--skip-workbook", *brand_args, *extra]
        write_cmd = [script, *workbook_args, "--workbook-only"]
    else:
        collect_cmd = None
        write_cmd = [script, *workbook_args, *extra]

    print(f"Refresh {group}: {', '.join(brands)}")
    print(f"Workbook: {path}")
    print("Rows now on All Dealers:", ", ".join(f"{b} {n}" for b, n in before.items()))
    if dry_run:
        print("\nDry run. These steps would run:")
        steps = ["back up the workbook"]
        if collect_cmd:
            steps.append("collect: " + " ".join(Path(a).name if a.endswith(".py") else a for a in collect_cmd))
        steps += [f"remove the old {group} rows and sheets",
                  "write: " + " ".join(Path(a).name if a.endswith(".py") else a for a in write_cmd),
                  "restore other brands' collection notes",
                  "fill_counties.py", "match_colocated_dealers.py"]
        for number, step in enumerate(steps, 1):
            print(f"  {number}. {step}")
        print("Nothing was changed.")
        return 0

    check_not_open(path)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup = BACKUP_DIR / f"{path.stem}_before_refresh_{group}_{stamp}.xlsx"
    shutil.copy2(path, backup)
    print(f"Backup saved: {backup}")

    # The CASE sweep saves every search in a checkpoint and reuses it on the next run,
    # which would repeat old results. Set it aside so the sweep asks CASE again.
    checkpoint = spec.get("checkpoint")
    parked = None
    if checkpoint and (ROOT / checkpoint).exists():
        parked = (ROOT / checkpoint).with_name(f"{Path(checkpoint).stem}_before_{stamp}.json")
        (ROOT / checkpoint).replace(parked)
        print(f"Old search checkpoint set aside: {parked.name}")

    if collect_cmd and runner(collect_cmd) != 0:
        if parked:
            parked.replace(ROOT / checkpoint)
        print("\nCollection failed. The workbook was not changed.")
        return 1

    notes = snapshot_notes(path)
    removed = remove_brands(path, brands)
    print("Removed old rows:", ", ".join(f"{k} {v}" for k, v in removed.items()) or "none")

    if runner(write_cmd) != 0:
        shutil.copy2(backup, path)
        print(f"\nThe collector failed. The workbook was restored from {backup.name}.")
        return 1

    after = count_brand_rows(path, brands)
    # A collector that "succeeds" but returns far fewer dealers is almost always a
    # blocked or broken website, not real closures. Keep the old data instead.
    shrunk = {b: (before[b], after[b]) for b in brands
              if before[b] >= MIN_ROWS_FOR_SHRINK_CHECK and after[b] < before[b] * MAX_SHRINK}
    if shrunk:
        shutil.copy2(backup, path)
        details = ", ".join(f"{b} {old} -> {new}" for b, (old, new) in shrunk.items())
        print(f"\nToo few dealers came back ({details}). This usually means the website "
              f"blocked or failed the searches. The workbook was restored from {backup.name}.")
        return 1

    restored = restore_other_notes(path, notes, brands)
    if restored:
        print(f"Restored {restored} collection-notes rows for other brands.")
    follow_up_ok = True
    for step in (str(ROOT / "fill_counties.py"), str(ROOT / "match_colocated_dealers.py")):
        if runner([step, "--workbook", str(path)]) != 0:
            follow_up_ok = False
            print(f"\n{Path(step).name} failed. The new dealer rows are saved; "
                  f"run {Path(step).name} again on its own.")

    print("\nDone. Rows on All Dealers, before -> after:")
    for brand in brands:
        print(f"  {brand}: {before[brand]} -> {after[brand]}")
    print(f"Backup of the workbook before this refresh: {backup}")
    return 0 if follow_up_ok else 2


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("group", choices=sorted(GROUPS))
    parser.add_argument("--workbook", type=Path, default=WORKBOOK)
    parser.add_argument("--dry-run", action="store_true",
                        help="Show what would happen. Changes nothing and makes no web requests.")
    parser.add_argument("--brands", nargs="+",
                        help="ground-maintenance only: re-collect just these brands. The others "
                             "are re-added from their saved CSVs in ground_maintenance_output.")
    parser.add_argument("--no-live-yanmar", action="store_true",
                        help="yanmar-case only: reuse saved Yanmar data instead of the browser fetch.")
    args = parser.parse_args()
    if args.brands and args.group != "ground-maintenance":
        parser.error("--brands only works with ground-maintenance.")
    if args.brands:
        unknown = set(args.brands) - set(GROUPS["ground-maintenance"]["brands"])
        if unknown:
            parser.error(f"Unknown brands: {', '.join(sorted(unknown))}")
    if args.no_live_yanmar and args.group != "yanmar-case":
        parser.error("--no-live-yanmar only works with yanmar-case.")
    extra = ["--no-live-yanmar"] if args.no_live_yanmar else []
    return refresh(args.group, args.workbook, args.dry_run, args.brands, extra)


if __name__ == "__main__":
    sys.exit(main())
