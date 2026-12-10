"""Build a normalized dealer/product bridge workbook from locator products."""

from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parent
INPUT_FILE = ROOT / "Dealer_Locations_brand_research_complete.xlsx"
OUTPUT_FILE = ROOT / "Dealer_Product_Categories.xlsx"

PRODUCT_CATEGORIES = (
    "Compact Track Loader",
    "Skid Steer Loader",
    "Mini Excavator",
    "Heavy Excavator",
    "Compact Wheel Loader",
    "Backhoe Loader",
    "Telehandler",
    "Mini Track Loader",
    "Sub-Compact Tractor",
    "Compact Tractor",
    "Utility Tractor",
    "Zero Turn Mower",
    "Forklift",
    "Power Generator",
    "Light Tower",
    "Portable Air Compressor",
    "UTV",
    "Light Compaction",
    "Attachments",
)

DIRECT_CATEGORIES = {
    category.casefold(): (category,)
    for category in PRODUCT_CATEGORIES
}

MAPPING_RULES = {
    "Caterpillar": {
        "machines": (
            "Compact Track Loader",
            "Skid Steer Loader",
            "Mini Excavator",
            "Heavy Excavator",
            "Compact Wheel Loader",
            "Backhoe Loader",
            "Telehandler",
            "Attachments",
        ),
        "attachments": ("Attachments",),
    },
    "Kubota": {
        "construction": (
            "Compact Track Loader",
            "Skid Steer Loader",
            "Mini Excavator",
            "Compact Wheel Loader",
        ),
        "tractors > sub-compact": ("Sub-Compact Tractor",),
        "sub-compact tractor": ("Sub-Compact Tractor",),
        "tractors > compact": ("Compact Tractor",),
        "compact tractor": ("Compact Tractor",),
        "tractors > utility": ("Utility Tractor",),
        "utility tractor": ("Utility Tractor",),
        "mowers > zero-turn mowers": ("Zero Turn Mower",),
        "zero turn mower": ("Zero Turn Mower",),
        "utility vehicles": ("UTV",),
        "utv": ("UTV",),
        "material handling": ("Forklift",),
        "attachments": ("Attachments",),
    },
    "John Deere": {
        "compact construction equipment": (
            "Compact Track Loader",
            "Skid Steer Loader",
            "Mini Excavator",
            "Compact Wheel Loader",
        ),
        "agriculture": (
            "Sub-Compact Tractor",
            "Compact Tractor",
            "Utility Tractor",
        ),
        "lawn & garden": ("Zero Turn Mower",),
        "engines & drivetrain": ("Power Generator",),
        "attachments": ("Attachments",),
    },
}

RULE_NOTES = {
    ("Caterpillar", "Machines"): (
        "Broad source label; expanded to the requested machine families per "
        "the user's proposed rule. Not branch-level inventory confirmation."
    ),
    ("Kubota", "Construction"): (
        "Broad source label; expanded to the requested construction families "
        "per the user's proposed rule."
    ),
    ("John Deere", "Compact Construction Equipment"): (
        "Broad source label; expanded to the requested compact construction "
        "families per the user's proposed rule."
    ),
    ("John Deere", "Agriculture"): (
        "Broad source label; expanded to the requested tractor families per "
        "the user's proposed rule."
    ),
    ("John Deere", "Engines & Drivetrain"): (
        "User-proposed proxy mapping to Power Generator; the source label does "
        "not itself confirm generator sales."
    ),
}


def normalize_product(value: str) -> str:
    value = value.strip().casefold()
    value = re.sub(r"\s+", " ", value)
    return value


def style_sheet(worksheet) -> None:
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for cell in worksheet[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for column in worksheet.columns:
        letter = column[0].column_letter
        width = max(
            (len(str(cell.value or "")) for cell in column[:300]),
            default=12,
        )
        worksheet.column_dimensions[letter].width = min(max(width + 2, 12), 60)


def main() -> None:
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"Input workbook not found: {INPUT_FILE}")
    if OUTPUT_FILE.exists():
        raise FileExistsError(
            f"Refusing to overwrite existing output workbook: {OUTPUT_FILE}"
        )

    source = load_workbook(INPUT_FILE, read_only=True, data_only=True)
    if "All Dealers" not in source.sheetnames:
        raise ValueError(f"{INPUT_FILE.name} does not contain an 'All Dealers' sheet")

    worksheet = source["All Dealers"]
    iterator = worksheet.iter_rows(values_only=True)
    headers = next(iterator)
    required = {
        "Manufacturer",
        "Dealer Name",
        "State/Province",
        "Country",
        "Products",
    }
    missing = required.difference(headers)
    if missing:
        source.close()
        raise ValueError(f"Required columns are missing: {', '.join(sorted(missing))}")

    records = [dict(zip(headers, row)) for row in iterator]
    source.close()

    bridge_rows: set[tuple[str, str, str, str, str]] = set()
    unmapped_counts: Counter[tuple[str, str]] = Counter()
    mapping_counts: Counter[tuple[str, str, str]] = Counter()
    manufacturer_locations: dict[str, set[tuple[str, ...]]] = {}
    all_locations: set[tuple[str, ...]] = set()
    location_state_labels: dict[tuple[str, ...], tuple[str, str]] = {}

    for record in records:
        manufacturer = str(record["Manufacturer"] or "").strip()
        dealer_name = str(record["Dealer Name"] or "").strip()
        state = str(record["State/Province"] or "").strip()
        country = str(record["Country"] or "").strip()
        location_key = tuple(
            str(record.get(field) or "").strip().casefold()
            for field in ("Dealer Name", "Address", "City", "State/Province", "Country")
        )
        manufacturer_location_key = (manufacturer, *location_key)
        manufacturer_locations.setdefault(manufacturer, set()).add(
            manufacturer_location_key
        )
        all_locations.add(location_key)
        location_state_labels.setdefault(location_key, (country, state))

        product_value = str(record["Products"] or "").strip()
        if not product_value:
            unmapped_counts[(manufacturer, "(blank)")] += 1
            continue

        labels = {part.strip() for part in product_value.split(";") if part.strip()}
        for label in labels:
            normalized = normalize_product(label)
            categories = DIRECT_CATEGORIES.get(normalized)
            if categories is None:
                categories = MAPPING_RULES.get(manufacturer, {}).get(normalized)
            if not categories:
                unmapped_counts[(manufacturer, label)] += 1
                continue
            for category in categories:
                bridge_rows.add((manufacturer, dealer_name, state, country, category))
                mapping_counts[(manufacturer, label, category)] += 1

    from openpyxl import Workbook

    workbook = Workbook()
    bridge_sheet = workbook.active
    bridge_sheet.title = "Dealer Product Bridge"
    bridge_sheet.append(
        [
            "Manufacturer",
            "Dealer Name",
            "State/Province",
            "Country",
            "Product Category",
        ]
    )
    for row in sorted(bridge_rows):
        bridge_sheet.append(row)
    style_sheet(bridge_sheet)

    category_sheet = workbook.create_sheet("Dealers by Product")
    category_sheet.append(["Product Category", "Dealer Locations"])
    category_counts = Counter()
    for manufacturer, dealer_name, state, country, category in bridge_rows:
        category_counts[category] += 1
    for category in PRODUCT_CATEGORIES:
        category_sheet.append([category, category_counts[category]])
    style_sheet(category_sheet)

    manufacturer_sheet = workbook.create_sheet("Dealers by Manufacturer")
    manufacturer_sheet.append(["Manufacturer", "Dealer Locations"])
    for manufacturer in ("Caterpillar", "Kubota", "John Deere"):
        manufacturer_sheet.append(
            [manufacturer, len(manufacturer_locations.get(manufacturer, set()))]
        )
    style_sheet(manufacturer_sheet)

    state_sheet = workbook.create_sheet("Top States Provinces")
    state_sheet.append(["Country", "State/Province", "Dealer Locations"])
    location_state_counts: Counter[tuple[str, str]] = Counter(
        location_state_labels[location] for location in all_locations
    )
    for (country, state), count in location_state_counts.most_common():
        state_sheet.append([country, state, count])
    style_sheet(state_sheet)

    mapping_sheet = workbook.create_sheet("Mapping Rules")
    mapping_sheet.append(
        ["Manufacturer", "Source Product Label", "Product Category", "Rule Note"]
    )
    for manufacturer, label, category in sorted(mapping_counts):
        note = RULE_NOTES.get((manufacturer, label), "Direct standardized label match.")
        mapping_sheet.append([manufacturer, label, category, note])
    style_sheet(mapping_sheet)

    unmapped_sheet = workbook.create_sheet("Unmapped Products")
    unmapped_sheet.append(["Manufacturer", "Source Product Label", "Dealer Rows"])
    for (manufacturer, label), count in sorted(unmapped_counts.items()):
        unmapped_sheet.append([manufacturer, label, count])
    style_sheet(unmapped_sheet)

    workbook.save(OUTPUT_FILE)
    print(f"Input dealer rows: {len(records):,}")
    print(f"Unique bridge rows: {len(bridge_rows):,}")
    print(f"Unmapped manufacturer/product labels: {len(unmapped_counts):,}")
    print(f"Output: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
