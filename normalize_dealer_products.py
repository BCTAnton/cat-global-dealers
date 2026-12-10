"""Normalize products in the dealer brand-research workbook."""

from __future__ import annotations

import argparse
import html
import json
import re
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parent
DEFAULT_INPUT = ROOT / "Dealer_Locations_brand_research_complete.xlsx"
DEFAULT_OUTPUT = ROOT / "Dealer_Brand_Research_Normalized.xlsx"
TAXONOMY_PATH = ROOT / "config" / "equipment_taxonomy.json"

SOURCE_HEADERS = (
    "Manufacturer",
    "Other Manufacturers",
    "Dealer Name",
    "Address",
    "City",
    "County",
    "State/Province",
    "Country",
    "ZIP/Postal Code",
    "Latitude",
    "Longitude",
    "Products",
    "Dealer Website",
    "Brand Evidence Scope",
)
CORE_ORDER = ("Caterpillar", "Bobcat", "Kubota", "John Deere")
MANUFACTURER_ALIASES = {
    "cat": "Caterpillar",
    "caterpillar": "Caterpillar",
    "bobcat": "Bobcat",
    "kubota": "Kubota",
    "deere": "John Deere",
    "john deere": "John Deere",
}
def normalized_key(value: object) -> str:
    value = html.unescape(str(value or "")).casefold().strip()
    return re.sub(r"[^\w]+", "", value, flags=re.UNICODE)


def normalized_phrase(value: object) -> str:
    value = html.unescape(str(value or "")).casefold()
    value = value.replace("&", " and ")
    return re.sub(r"[^a-z0-9]+", " ", value).strip()


def load_taxonomy(
    path: Path = TAXONOMY_PATH,
) -> tuple[list[dict], dict[str, dict], dict[str, dict], list[tuple[str, dict]]]:
    with path.open(encoding="utf-8") as file:
        taxonomy = json.load(file)
    categories = taxonomy.get("categories")
    if not isinstance(categories, list) or not categories:
        raise ValueError(f"No equipment categories configured in {path}")

    terms: dict[str, dict] = {}
    scoped_terms: dict[str, dict] = {}
    phrases: dict[str, dict] = {}
    for category in categories:
        name = str(category.get("name") or "").strip()
        category_id = str(category.get("id") or "").strip()
        if not name or not category_id:
            raise ValueError(f"Invalid equipment category in {path}: {category}")
        for term in (name, *category.get("aliases", [])):
            key = normalized_key(term)
            prior = terms.get(key)
            if prior and prior["id"] != category_id:
                raise ValueError(f"Taxonomy term {term!r} maps to multiple categories")
            terms[key] = category
            phrase = normalized_phrase(term)
            if phrase:
                prior = phrases.get(phrase)
                if prior and prior["id"] != category_id:
                    raise ValueError(f"Taxonomy phrase {term!r} maps to multiple categories")
                phrases[phrase] = category
        for manufacturer, manufacturer_terms in category.get(
            "manufacturer_terms", {}
        ).items():
            for term in manufacturer_terms:
                key = f"{normalized_key(manufacturer)}:{normalized_key(term)}"
                prior = scoped_terms.get(key)
                if prior and prior["id"] != category_id:
                    raise ValueError(
                        f"Manufacturer-specific term {manufacturer!r}/{term!r} "
                        "maps to multiple categories"
                    )
                scoped_terms[key] = category

    ordered_phrases = sorted(
        phrases.items(), key=lambda item: (-len(item[0]), item[0])
    )
    return categories, terms, scoped_terms, ordered_phrases


def _tractor_range_category(label: str, categories: dict[str, dict]) -> dict | None:
    value = html.unescape(label).casefold().replace("–", "-").replace("—", "-")
    value = re.sub(r"\s+", " ", value)
    patterns = (
        (
            r"\btractors?\s*(?:<|under|below|less than)\s*25\s*(?:hp|horsepower)\b",
            "sub_compact_tractor",
        ),
        (
            r"\btractors?\s*(?:between\s*)?25\s*(?:-|to|and)\s*65\s*(?:hp|horsepower)\b",
            "compact_tractor",
        ),
        (
            r"\btractors?\s*(?:between\s*)?65\s*(?:-|to|and)\s*140\s*(?:hp|horsepower)\b",
            "utility_tractor",
        ),
    )
    for pattern, category_id in patterns:
        if re.search(pattern, value):
            return categories[category_id]
    return None


def classify_product(
    label: object,
    manufacturers: set[str],
    categories: dict[str, dict],
    terms: dict[str, dict],
    scoped_terms: dict[str, dict],
    phrases: list[tuple[str, dict]],
) -> dict | None:
    original = str(label or "").strip()
    key = normalized_key(original)
    if not key:
        return None

    category = terms.get(key)
    if category:
        return {
            "category": category["name"],
            "method": "exact_alias",
            "confidence": "high",
            "score": 1.0,
        }

    for manufacturer in manufacturers:
        scoped_key = f"{normalized_key(manufacturer)}:{key}"
        category = scoped_terms.get(scoped_key)
        if category:
            return {
                "category": category["name"],
                "method": "manufacturer_term",
                "confidence": "high",
                "score": 1.0,
            }

    range_category = _tractor_range_category(
        original, {category["id"]: category for category in categories}
    )
    if range_category:
        return {
            "category": range_category["name"],
            "method": "horsepower_range",
            "confidence": "high",
            "score": 1.0,
        }

    phrase = normalized_phrase(original)
    if "large wheel loader" in phrase:
        return None
    phrase_matches = {
        category["id"]: category
        for term, category in phrases
        if len(term) >= 4 and f" {term} " in f" {phrase} "
    }
    if len(phrase_matches) == 1:
        category = next(iter(phrase_matches.values()))
        return {
            "category": category["name"],
            "method": "keyword",
            "confidence": "high",
            "score": 0.97,
        }
    if phrase_matches:
        return None

    candidates: dict[str, tuple[float, dict]] = {}
    for term, category in terms.items():
        if len(term) < 7 or len(key) < 7:
            continue
        score = SequenceMatcher(None, key, term).ratio()
        prior = candidates.get(category["id"])
        if prior is None or score > prior[0]:
            candidates[category["id"]] = (score, category)
    ranked = sorted(candidates.values(), key=lambda item: item[0], reverse=True)
    if not ranked or ranked[0][0] < 0.92:
        return None
    if len(ranked) > 1 and ranked[0][0] - ranked[1][0] < 0.06:
        return None
    score, category = ranked[0]
    return {
        "category": category["name"],
        "method": "fuzzy",
        "confidence": "high" if score >= 0.96 else "medium",
        "score": round(score, 3),
    }


def split_products(value: object) -> list[str]:
    return [
        label.strip()
        for label in re.split(r"[;,|]+", str(value or ""))
        if label.strip()
    ]


def core_manufacturers(value: object) -> set[str]:
    brands = re.split(r"[;,]+", str(value or ""))
    return {
        MANUFACTURER_ALIASES[normalized_phrase(brand)]
        for brand in brands
        if normalized_phrase(brand) in MANUFACTURER_ALIASES
    }


def _read_sheet(path: Path, sheet_name: str, required: set[str]) -> list[dict]:
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"{path.name} has no {sheet_name!r} sheet")
        worksheet = workbook[sheet_name]
        iterator = worksheet.iter_rows(values_only=True)
        headers = next(iterator, None)
        if not headers:
            raise ValueError(f"{path.name} has an empty {sheet_name!r} sheet")
        header_names = {str(value) for value in headers if value is not None}
        missing = required.difference(header_names)
        if missing:
            raise ValueError(
                f"{path.name} is missing required columns: {', '.join(sorted(missing))}"
            )
        return [
            dict(zip(headers, row))
            for row in iterator
            if row and any(value is not None for value in row)
        ]
    finally:
        workbook.close()


def build_normalized_dataset(
    input_path: Path = DEFAULT_INPUT,
) -> tuple[list[dict], list[dict], list[dict], list[dict], dict[str, int]]:
    categories, terms, scoped_terms, phrases = load_taxonomy()
    category_names = [category["name"] for category in categories]
    source_rows = _read_sheet(
        input_path,
        "All Dealers",
        {
            "Manufacturer",
            "Dealer Name",
            "Address",
            "City",
            "State/Province",
            "Country",
            "ZIP/Postal Code",
            "Products",
        },
    )
    mapping_counts: Counter[tuple[str, str, str, str, float]] = Counter()
    mapping_sources: dict[tuple[str, str], set[str]] = defaultdict(set)
    category_occurrences: Counter[str] = Counter()
    dealer_rows = []
    category_dealer_counts: Counter[str] = Counter()
    skipped_non_core_rows = 0
    for source_record in source_rows:
        manufacturer = core_manufacturers(source_record.get("Manufacturer"))
        if not manufacturer:
            skipped_non_core_rows += 1
            continue
        record = dict(source_record)
        categories_for_dealer: set[str] = set()
        for label in split_products(source_record.get("Products")):
            match = classify_product(
                label,
                manufacturer,
                categories,
                terms,
                scoped_terms,
                phrases,
            )
            if match:
                category = match["category"]
                categories_for_dealer.add(category)
                category_occurrences[category] += 1
                mapping_key = (
                    label,
                    category,
                    match["method"],
                    match["confidence"],
                    match["score"],
                )
            else:
                mapping_key = (label, "", "manual_review", "", 0.0)
            mapping_counts[mapping_key] += 1
            mapping_sources[(label, mapping_key[1])].add(
                input_path.name
            )
        record["Products"] = "; ".join(
            name for name in category_names if name in categories_for_dealer
        )
        dealer_rows.append(record)
        category_dealer_counts.update(categories_for_dealer)

    mapping_rows = []
    unmatched_rows = []
    for (label, category, method, confidence, score), count in sorted(
        mapping_counts.items(), key=lambda item: (item[0][0].casefold(), item[0][1])
    ):
        sources = mapping_sources[(label, category)]
        mapping_rows.append(
            {
                "Original Product Name": label,
                "Normalized Product Name": category,
                "Mapping Status": "mapped" if category else "manual review",
                "Method": method,
                "Confidence": confidence,
                "Match Score": score or "",
                "Occurrences": count,
                "Source Dataset(s)": "; ".join(sorted(sources)),
            }
        )
        if not category:
            unmatched_rows.append(
                {
                    "Original Product Name": label,
                    "Occurrences": count,
                    "Source Dataset(s)": "; ".join(sorted(sources)),
                }
            )

    category_rows = [
        {
            "Normalized Product Name": name,
            "Dealer Records": category_dealer_counts[name],
            "Product Occurrences Mapped": category_occurrences[name],
        }
        for name in category_names
    ]
    summary = {
        "source workbook rows": len(source_rows),
        "core manufacturer dealer rows": len(dealer_rows),
        "non-core manufacturer rows skipped": skipped_non_core_rows,
        "normalized dealer records": len(dealer_rows),
        "distinct mapped source labels": sum(
            1 for row in mapping_rows if row["Mapping Status"] == "mapped"
        ),
        "distinct unmatched source labels": len(unmatched_rows),
        "mapped product occurrences": sum(category_occurrences.values()),
    }
    return dealer_rows, mapping_rows, unmatched_rows, category_rows, summary


def _style_sheet(worksheet) -> None:
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for cell in worksheet[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for column in worksheet.iter_cols():
        letter = column[0].column_letter
        width = max(
            (len(str(cell.value or "")) for cell in column[:300]),
            default=12,
        )
        worksheet.column_dimensions[letter].width = min(max(width + 2, 12), 60)


def write_output(
    output_path: Path,
    dealer_rows: list[dict],
    mapping_rows: list[dict],
    unmatched_rows: list[dict],
    category_rows: list[dict],
    summary: dict[str, int],
    overwrite: bool = False,
) -> None:
    if output_path.exists() and not overwrite:
        raise FileExistsError(
            f"Output already exists: {output_path}. Use --overwrite to replace it."
        )
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    dealers_sheet = workbook.active
    dealers_sheet.title = "All Dealers"
    dealer_headers = tuple(dealer_rows[0]) if dealer_rows else SOURCE_HEADERS
    dealers_sheet.append(dealer_headers)
    for record in dealer_rows:
        dealers_sheet.append([record.get(header) for header in dealer_headers])
    _style_sheet(dealers_sheet)

    mapping_sheet = workbook.create_sheet("Product Mapping")
    mapping_headers = (
        "Original Product Name",
        "Normalized Product Name",
        "Mapping Status",
        "Method",
        "Confidence",
        "Match Score",
        "Occurrences",
        "Source Dataset(s)",
    )
    mapping_sheet.append(mapping_headers)
    for row in mapping_rows:
        mapping_sheet.append([row.get(header) for header in mapping_headers])
    _style_sheet(mapping_sheet)

    unmatched_sheet = workbook.create_sheet("Unmatched Products")
    unmatched_headers = (
        "Original Product Name",
        "Occurrences",
        "Source Dataset(s)",
    )
    unmatched_sheet.append(unmatched_headers)
    for row in unmatched_rows:
        unmatched_sheet.append([row.get(header) for header in unmatched_headers])
    _style_sheet(unmatched_sheet)

    category_sheet = workbook.create_sheet("Category Statistics")
    category_headers = (
        "Normalized Product Name",
        "Dealer Records",
        "Product Occurrences Mapped",
    )
    category_sheet.append(category_headers)
    for row in category_rows:
        category_sheet.append([row.get(header) for header in category_headers])
    _style_sheet(category_sheet)

    summary_sheet = workbook.create_sheet("Update Summary")
    summary_sheet.append(("Metric", "Value"))
    for metric, value in summary.items():
        summary_sheet.append((metric, value))
    _style_sheet(summary_sheet)
    workbook.save(output_path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="Replace the output workbook if it already exists.",
    )
    args = parser.parse_args()

    dealer_rows, mapping_rows, unmatched_rows, category_rows, summary = (
        build_normalized_dataset(args.input)
    )
    write_output(
        args.output,
        dealer_rows,
        mapping_rows,
        unmatched_rows,
        category_rows,
        summary,
        overwrite=args.overwrite,
    )
    print(json.dumps({**summary, "output": str(args.output)}, indent=2))


if __name__ == "__main__":
    main()
