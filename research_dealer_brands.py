"""Apply source-backed dealer-group brand research to the dealer workbook."""

from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parent
INPUT_FILE = ROOT / "Dealer_Locations_revised.xlsx"
OUTPUT_FILE = ROOT / "Dealer_Locations_brand_research_complete.xlsx"

BRAND_EVIDENCE = (
    {
        "dealer_names": ("RDO Equipment Co.",),
        "brands": ("John Deere", "Vermeer"),
        "website": "https://www.rdoequipment.com/",
        "source_url": "https://www.rdoequipment.com/equipment",
        "source_text": "The official RDO equipment page is titled "
        "'New John Deere & Vermeer Equipment for Sale.'",
        "scope": "Dealer group; branch-specific availability not verified",
    },
    {
        "dealer_names": ("Weingartz Supply Co.",),
        "brands": (
            "Toro",
            "Honda",
            "John Deere",
            "Cub Cadet",
            "RedMax",
            "STIHL",
            "ECHO",
        ),
        "website": "https://www.weingartz.com/",
        "source_url": "https://www.weingartz.com/brands",
        "source_text": "Weingartz states it carries Toro, Honda, John Deere, "
        "Cub Cadet, RedMax, STIHL, ECHO, and other brands.",
        "scope": "Dealer group; branch-specific availability not verified",
    },
    {
        "dealer_name_contains_any": (
            "Pape Machinery",
            "Pape Kenworth",
            "Pape Trucks",
            "Pape' Trucks",
        ),
        "brands": ("John Deere", "Kenworth", "Hyster"),
        "website": "https://www.pape.com/",
        "source_url": "https://www.pape.com/manufacturers/",
        "source_text": "Papé's official Our Manufacturers page says Papé carries "
        "equipment from John Deere, Kenworth, Hyster, and other brands.",
        "scope": "Papé dealer group; branch-specific availability not verified",
    },
    {
        "dealer_name_contains": "ZIEGLER CAT (USA)",
        "states": ("Minnesota", "Iowa"),
        "brands": ("Fendt", "STIHL", "Simplicity", "Ferris", "Bush Hog"),
        "website": "https://www.zieglercat.com/",
        "source_url": "https://www.zieglerag.com/residential/",
        "source_text": "Ziegler Cat describes its Cat and agricultural equipment "
        "dealers as serving Minnesota and Iowa. Its Ziegler Ag residential page "
        "identifies Fendt, STIHL, Simplicity, Ferris, and Bush Hog among the "
        "brands it offers. Brand availability is group-level, not branch-specific.",
        "scope": "Ziegler group in Minnesota / Iowa; branch-specific availability not verified",
    },
    {
        "dealer_names": (
            "MILTON CAT (USA) - Batavia",
            "MILTON CAT (USA) - Binghamton",
            "MILTON CAT (USA) - Brewer",
            "MILTON CAT (USA) - Chicopee",
            "MILTON CAT (USA) - Clifton Park",
            "MILTON CAT (USA) - Cranston",
            "MILTON CAT (USA) - Londonderry",
            "MILTON CAT (USA) - Milford",
            "MILTON CAT (USA) - North Reading",
            "MILTON CAT (USA) - Richmond",
            "MILTON CAT (USA) - Scarborough",
            "MILTON CAT (USA) - Stoughton",
            "MILTON CAT (USA) - Syracuse",
            "MILTON CAT (USA) - Wareham",
        ),
        "brands": ("Weiler", "Sullair"),
        "primary_manufacturer": "Caterpillar",
        "website": "https://www.miltoncat.com/",
        "source_url": "https://www.miltoncat.com/about",
        "source_text": "Milton CAT's official About page says its company-wide "
        "inventory includes Weiler equipment and Sullair air compressors. "
        "This mapping is limited to Milton CAT location names present in its "
        "official dealer-location sitemap; per-branch stock is not confirmed.",
        "scope": "Milton CAT official locations; group-level availability not verified by branch",
    },
    {
        "dealer_names": ("MILTON CAT (USA) - Batavia",),
        "brands": ("Genie",),
        "primary_manufacturer": "Caterpillar",
        "website": "https://www.miltoncat.com/",
        "source_url": "https://www.miltoncat.com/dealer-locations/batavia-ny",
        "source_text": "Milton CAT's Batavia location page explicitly lists "
        "Genie aerial lifts among the equipment available at that facility.",
        "scope": "Branch-level evidence: Batavia, New York",
    },
    {
        "dealer_names": ("MILTON CAT (USA) - Milford",),
        "brands": ("Genie",),
        "primary_manufacturer": "Caterpillar",
        "website": "https://www.miltoncat.com/",
        "source_url": "https://www.miltoncat.com/dealer-locations/milford-ma",
        "source_text": "Milton CAT's Milford campus page explicitly lists "
        "Genie aerial lifts among the equipment available at that facility.",
        "scope": "Branch-level evidence: Milford, Massachusetts",
    },
    {
        "dealer_names": (
            "CARTER CAT (USA) - Abingdon",
            "CARTER CAT (USA) - Annapolis Junction",
            "CARTER CAT (USA) - Baltimore",
            "CARTER CAT (USA) - Beltsville",
            "CARTER CAT (USA) - Charlottesville",
            "CARTER CAT (USA) - Chesapeake",
            "CARTER CAT (USA) - Christiansburg",
            "CARTER CAT (USA) - Clear Brook",
            "CARTER CAT (USA) - District Heights",
            "CARTER CAT (USA) - Elkridge",
            "CARTER CAT (USA) - Fishersville",
            "CARTER CAT (USA) - Fredericksburg",
            "CARTER CAT (USA) - Harrisonburg",
            "CARTER CAT (USA) - Lynchburg",
            "CARTER CAT (USA) - Manassas",
            "CARTER CAT (USA) - Norton",
            "CARTER CAT (USA) - Oakwood",
            "CARTER CAT (USA) - Pineville",
            "CARTER CAT (USA) - Princeton",
            "CARTER CAT (USA) - Salem",
            "CARTER CAT (USA) - Sterling",
            "CARTER CAT (USA) - Suffolk",
            "CARTER CAT (USA) - Waldorf",
            "CARTER CAT (USA) - Warrenton",
            "CARTER CAT (USA) - Williamsburg",
        ),
        "brands": ("GOMACO",),
        "primary_manufacturer": "Caterpillar",
        "website": "https://www.cartermachinery.com/",
        "source_url": (
            "https://www.cartermachinery.com/buy/new/equipment/"
            "machines-2/gomaco-concrete-equipment-2/"
        ),
        "source_text": "Carter Machinery's official GOMACO page says Carter "
        "Machinery is a proud dealer of GOMACO Corporation paving equipment "
        "and technology. This is dealer-group evidence; branch availability "
        "is not identified by the source.",
        "scope": "Carter Machinery official Cat locations; branch-specific availability not verified",
    },
    {
        "dealer_name_contains": "THOMPSON CAT (USA, MS)",
        "states": ("Tennessee",),
        "brands": ("Hyundai",),
        "website": "https://thompsontractor.com/",
        "source_url": "https://thompsontractor.com/",
        "source_text": "Thompson Tractor describes itself as a premier Hyundai "
        "forklift dealer for most of Georgia and Central Tennessee. These "
        "Tennessee matches are territory-level; specific branch availability "
        "is not identified by the source.",
        "scope": "Dealer group / Central Tennessee territory; branch-specific availability not verified",
    },
)

BRAND_ALIASES = {
    "cat": "Caterpillar",
    "caterpillar": "Caterpillar",
    "kubota": "Kubota",
    "john deere": "John Deere",
    "jd": "John Deere",
}
LOCATOR_URLS = {
    "Caterpillar": "https://www.cat.com/en_US/support/dealer-locator",
    "Kubota": "https://www.kubotausa.com/find-a-dealer",
    "John Deere": "https://dealerlocator.deere.com/servlet",
}
PRIORITY_BRANDS = (
    "Caterpillar",
    "John Deere",
    "Kubota",
    "Bobcat",
    "KIOTI",
    "Toyota",
    "Hyster",
    "Yale",
    "KION",
    "Atlas Copco",
    "Generac",
    "Wacker Neuson",
    "Ingersoll Rand",
    "GOMACO",
)


def normalize_name(value: object) -> str:
    text = str(value or "").casefold()
    text = re.sub(r"\s+", " ", text)
    return text.strip(" .,-")


def canonical_brand(value: str) -> str:
    return BRAND_ALIASES.get(value.casefold(), value)


def styled_sheet(worksheet) -> None:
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
        worksheet.column_dimensions[letter].width = min(max(width + 2, 12), 55)


def main() -> None:
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f"Input workbook not found: {INPUT_FILE}")

    source = load_workbook(INPUT_FILE, read_only=True, data_only=True)
    if "All Dealers" not in source.sheetnames:
        raise ValueError(f"{INPUT_FILE.name} does not contain an 'All Dealers' sheet")

    all_sheet = source["All Dealers"]
    iterator = all_sheet.iter_rows(values_only=True)
    headers = next(iterator)
    rows = [dict(zip(headers, values)) for values in iterator]
    source.close()

    required = {
        "Manufacturer",
        "Dealer Name",
        "Address",
        "City",
        "State/Province",
        "Country",
        "Other Manufacturers",
    }
    missing = required.difference(headers)
    if missing:
        raise ValueError(f"Required columns are missing: {', '.join(sorted(missing))}")

    evidence_rows = []
    summary = Counter()
    for evidence in BRAND_EVIDENCE:
        dealer_names = {
            normalize_name(name) for name in evidence.get("dealer_names", ())
        }
        name_contains = normalize_name(evidence.get("dealer_name_contains", ""))
        name_contains_any = tuple(
            normalize_name(value)
            for value in evidence.get("dealer_name_contains_any", ())
        )
        eligible_states = {
            normalize_name(state) for state in evidence.get("states", ())
        }
        eligible_manufacturer = canonical_brand(
            str(evidence.get("primary_manufacturer", ""))
        )
        matching_rows = [
            row
            for row in rows
            if (
                normalize_name(row["Dealer Name"]) in dealer_names
                or (
                    name_contains
                    and name_contains in normalize_name(row["Dealer Name"])
                )
                or any(
                    value in normalize_name(row["Dealer Name"])
                    for value in name_contains_any
                )
            )
            and (
                not eligible_states
                or normalize_name(row["State/Province"]) in eligible_states
            )
            and (
                not eligible_manufacturer
                or canonical_brand(str(row["Manufacturer"] or ""))
                == eligible_manufacturer
            )
        ]
        if not matching_rows:
            print(
                "Warning: no dealer rows matched "
                + ", ".join(evidence.get("dealer_names", ()))
                + (
                    f" containing {evidence['dealer_name_contains']}"
                    if name_contains
                    else ""
                )
                + (
                    " any of " + ", ".join(evidence["dealer_name_contains_any"])
                    if name_contains_any
                    else ""
                )
            )
            continue

        brands = tuple(canonical_brand(brand) for brand in evidence["brands"])
        for row in matching_rows:
            primary = canonical_brand(str(row["Manufacturer"] or ""))
            current_other = {
                canonical_brand(value.strip())
                for value in str(row["Other Manufacturers"] or "").split(";")
                if value.strip()
            }
            current_other.update(brand for brand in brands if brand != primary)
            row["Other Manufacturers"] = "; ".join(sorted(current_other))
            row["Dealer Website"] = evidence["website"]
            row["Brand Evidence Scope"] = evidence["scope"]

            for brand in brands:
                evidence_rows.append(
                    {
                        "Evidence Type": "Dealer website brand listing",
                        "Manufacturer": brand,
                        "Dealer Name": row["Dealer Name"],
                        "Address": row["Address"],
                        "City": row["City"],
                        "State/Province": row["State/Province"],
                        "Country": row["Country"],
                        "Primary Locator Manufacturer": row["Manufacturer"],
                        "Dealer Website": evidence["website"],
                        "Evidence URL": evidence["source_url"],
                        "Evidence": evidence["source_text"],
                        "Evidence Scope": evidence["scope"],
                    }
                )
                summary[brand] += 1

    for row in rows:
        primary = canonical_brand(str(row["Manufacturer"] or ""))
        for brand in (
            canonical_brand(value.strip())
            for value in str(row["Other Manufacturers"] or "").split(";")
            if value.strip()
        ):
            if brand == primary or brand not in LOCATOR_URLS:
                continue
            evidence_rows.append(
                {
                    "Evidence Type": "Co-located official dealer-locator listings",
                    "Manufacturer": brand,
                    "Dealer Name": row["Dealer Name"],
                    "Address": row["Address"],
                    "City": row["City"],
                    "State/Province": row["State/Province"],
                    "Country": row["Country"],
                    "Primary Locator Manufacturer": row["Manufacturer"],
                    "Dealer Website": "",
                    "Evidence URL": LOCATOR_URLS[brand],
                    "Evidence": (
                        f"{brand} and {row['Manufacturer']} locator records "
                        "were collected at the same normalized street address "
                        "and city. This confirms co-location, not shared ownership."
                    ),
                    "Evidence Scope": "Branch-level co-location; ownership not verified",
                }
            )

    output = load_workbook(INPUT_FILE)
    for sheet_name in ("All Dealers", "Caterpillar", "Kubota", "John Deere"):
        worksheet = output[sheet_name]
        existing_headers = [
            cell.value for cell in worksheet[1]
        ]
        for new_header in ("Dealer Website", "Brand Evidence Scope"):
            if new_header not in existing_headers:
                existing_headers.append(new_header)
                worksheet.cell(row=1, column=len(existing_headers), value=new_header)

        records = (
            rows
            if sheet_name == "All Dealers"
            else [
                row
                for row in rows
                if row["Manufacturer"] == sheet_name
            ]
        )
        row_by_key = {
            (
                normalize_name(row["Manufacturer"]),
                normalize_name(row["Dealer Name"]),
                normalize_name(row["Address"]),
                normalize_name(row["City"]),
                normalize_name(row["Country"]),
            ): row
            for row in records
        }
        for row_number in range(2, worksheet.max_row + 1):
            values = {
                existing_headers[index - 1]: worksheet.cell(row=row_number, column=index).value
                for index in range(1, len(existing_headers) + 1)
            }
            key = (
                normalize_name(values.get("Manufacturer")),
                normalize_name(values.get("Dealer Name")),
                normalize_name(values.get("Address")),
                normalize_name(values.get("City")),
                normalize_name(values.get("Country")),
            )
            record = row_by_key.get(key)
            if not record:
                continue
            for column, header in enumerate(existing_headers, start=1):
                if header in ("Other Manufacturers", "Dealer Website", "Brand Evidence Scope"):
                    worksheet.cell(
                        row=row_number,
                        column=column,
                        value=record.get(header),
                    )

        styled_sheet(worksheet)

    evidence_sheet = output.create_sheet("Dealer Brand Evidence")
    evidence_headers = [
        "Evidence Type",
        "Manufacturer",
        "Dealer Name",
        "Address",
        "City",
        "State/Province",
        "Country",
        "Primary Locator Manufacturer",
        "Dealer Website",
        "Evidence URL",
        "Evidence",
        "Evidence Scope",
    ]
    evidence_sheet.append(evidence_headers)
    for row in evidence_rows:
        evidence_sheet.append([row.get(header) for header in evidence_headers])
        evidence_sheet.cell(evidence_sheet.max_row, 10).hyperlink = row["Evidence URL"]
        evidence_sheet.cell(evidence_sheet.max_row, 10).style = "Hyperlink"
        if row["Dealer Website"]:
            evidence_sheet.cell(evidence_sheet.max_row, 9).hyperlink = row["Dealer Website"]
            evidence_sheet.cell(evidence_sheet.max_row, 9).style = "Hyperlink"
    styled_sheet(evidence_sheet)

    summary_sheet = output.create_sheet("Brand Research Summary")
    summary_sheet.append(["Manufacturer", "Dealer location rows with group-level evidence"])
    for brand, count in sorted(summary.items()):
        summary_sheet.append([brand, count])
    summary_sheet.append([])
    summary_sheet.append(
        [
            "Coverage note",
            "Initial website research only. Evidence is dealer-group-wide unless "
            "otherwise stated; branch-level availability has not been independently "
            "verified. Unresearched dealers are not evidence of no other brands.",
        ]
    )
    styled_sheet(summary_sheet)

    coverage_sheet = output.create_sheet("Priority Brand Coverage")
    coverage_sheet.append(["Priority Manufacturer", "Research Status", "Evidence Note"])
    verified_web_brands = {
        row["Manufacturer"]
        for row in evidence_rows
        if row["Evidence Type"] == "Dealer website brand listing"
    }
    for brand in PRIORITY_BRANDS:
        if brand in ("Caterpillar", "John Deere", "Kubota"):
            status = "Core manufacturer in source workbook"
            note = (
                "Not an additional make. Cross-manufacturer overlap is shown "
                "only where the evidence sheet reports locator co-location or "
                "dealer-site evidence."
            )
        elif brand in verified_web_brands:
            status = "Verified on dealer-group website"
            note = (
                "See Dealer Brand Evidence for the source URL and geographic "
                "scope; group-level evidence does not establish every branch."
            )
        else:
            status = "Not verified in this research pass"
            note = (
                "Blank or absent from Other Manufacturers does not mean the "
                "dealer does not carry this brand."
            )
        coverage_sheet.append([brand, status, note])
    styled_sheet(coverage_sheet)

    output.save(OUTPUT_FILE)
    print(f"Saved website brand research for {len(evidence_rows):,} evidence rows.")
    print(f"Matched {sum(summary.values()):,} dealer-brand-location combinations.")
    print(f"Output: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
