"""Collect Linde North American dealer records and a local Toro locator pilot."""

from __future__ import annotations

import argparse
import csv
import html
import json
import re
import shutil
import subprocess
import time
from collections import Counter
from html.parser import HTMLParser
from pathlib import Path
from urllib.parse import parse_qs, urlencode, urljoin, urlparse

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

import dealer_intelligence as intelligence


ROOT = Path(__file__).resolve().parent
DEFAULT_INPUT = ROOT / "Dealer_Locations_brand_research_complete.xlsx"
DEFAULT_OUTPUT = ROOT / "additional_manufacturer_pilot_output"
MASTER_WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
MASTER_SHEET = "Linde Material Handling"
LINDE_ENDPOINT = (
    "https://www.linde-mh.us/content/linde/us/en/home/dealer-locator/"
    "jcr:content.dealerlocator.json"
)
LINDE_LOCATOR = "https://www.linde-mh.us/dealer-locator/"
TORO_LOCATOR = "https://www.toro.com/en/locator"
TORO_QUERY = {
    "serviceType": "Buy",
    "resultType": "Dealer",
    "productType": "3",
    "categoryName": "Homeowner",
    "productTypeName": "Lawn Mowers",
    "aceHardwareDisplay": "false",
    "tractorSupplyDisplay": "false",
    "lowesDisplay": "false",
    "searchRadius": "25",
    "findBuy": "find-location",
    "selectedRetailer": "Authorized",
}
COUNTRY_CODES = {
    "United States": "US",
    "Canada": "CA",
    "Mexico": "MX",
}
COUNTRY_NAMES = {
    "US": "United States",
    "USA": "United States",
    "UNITED STATES": "United States",
    "CA": "Canada",
    "CANADA": "Canada",
    "MX": "Mexico",
    "MEXICO": "Mexico",
}
USER_AGENT = "DealerNetworkResearch/1.0 (public dealer-locator data)"
DEALER_COLUMNS = [
    "Manufacturer",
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
    "Source Dealer ID",
    "Phone",
    "Website",
    "Source URL",
    "Search Seed",
    "Search Radius Miles",
]
OVERLAP_COLUMNS = [
    "Manufacturer A",
    "Dealer A",
    "Manufacturer B",
    "Dealer B",
    "Match Type",
    "Distance Meters",
    "Country",
    "City A",
    "City B",
    "Address A",
    "Address B",
    "Source A",
    "Source B",
    "Interpretation",
]


class ScriptCollector(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.in_script = False
        self.current_script: list[str] = []
        self.scripts: list[str] = []
        self.links: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        if tag == "script":
            self.in_script = True
            self.current_script = []
        elif tag == "a" and attributes.get("href"):
            self.links.append(html.unescape(str(attributes["href"])))

    def handle_endtag(self, tag: str) -> None:
        if tag == "script" and self.in_script:
            self.scripts.append("".join(self.current_script))
            self.current_script = []
            self.in_script = False

    def handle_data(self, data: str) -> None:
        if self.in_script:
            self.current_script.append(data)


def fetch_url(url: str, timeout_seconds: int = 60) -> str:
    curl = shutil.which("curl.exe") or shutil.which("curl")
    if not curl:
        raise RuntimeError(
            "curl.exe is required to fetch public locator data with TLS verification."
        )
    try:
        result = subprocess.run(
            [
                curl,
                "--fail",
                "--silent",
                "--show-error",
                "--location",
                "--max-time",
                str(timeout_seconds),
                "--user-agent",
                USER_AGENT,
                url,
            ],
            check=True,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_seconds + 5,
        )
    except subprocess.CalledProcessError as error:
        detail = error.stderr.strip() or f"curl exited with {error.returncode}"
        raise RuntimeError(f"Unable to fetch {url}: {detail}") from error
    except subprocess.TimeoutExpired as error:
        raise RuntimeError(f"Timed out fetching {url}") from error
    return result.stdout


def normalize_country(value: object) -> str:
    cleaned = re.sub(r"\s+", " ", str(value or "")).strip()
    return COUNTRY_NAMES.get(cleaned.upper(), cleaned)


def linde_locations(payload_text: str) -> list[dict]:
    try:
        payload = json.loads(payload_text)
    except json.JSONDecodeError as error:
        raise ValueError(f"Linde endpoint returned invalid JSON: {error}") from error
    if payload.get("status") != 200 or not isinstance(
        payload.get("dealer_locations"), list
    ):
        raise ValueError("Linde endpoint response did not contain dealer locations.")

    records = []
    for source in payload["dealer_locations"]:
        country = normalize_country(source.get("country"))
        if country not in COUNTRY_CODES:
            continue
        records.append(
            {
                "Manufacturer": "Linde Material Handling",
                "Dealer Name": str(
                    source.get("dba_dealer_name") or source.get("name") or ""
                ).strip(),
                "Address": str(source.get("street") or "").strip(),
                "City": str(source.get("city") or "").strip(),
                "County": "",
                "State/Province": str(source.get("state") or "").strip(),
                "Country": country,
                "ZIP/Postal Code": str(source.get("postal_code") or "").strip(),
                "Latitude": number_or_none(source.get("latitude")),
                "Longitude": number_or_none(source.get("longitude")),
                "Products": "",
                "Source Dealer ID": str(source.get("dealer_id") or "").strip(),
                "Phone": str(source.get("phone") or "").strip(),
                "Website": "",
                "Source URL": LINDE_LOCATOR,
                "Search Seed": "",
                "Search Radius Miles": "",
            }
        )
    return deduplicate_records(records)


def number_or_none(value: object) -> float | None:
    if value in (None, ""):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def parse_toro_page(page_text: str) -> tuple[list[dict], list[int]]:
    parser = ScriptCollector()
    parser.feed(page_text)
    locations = None
    for script in parser.scripts:
        match = re.search(
            r"Toro\.locatorResultItems\s*=\s*function\s*\(\)\s*\{\s*"
            r"return\s*\{\s*locations:\s*(\[.*?\])\s*,\s*"
            r"directionsButtonLabel:",
            script,
            re.DOTALL,
        )
        if match:
            try:
                locations = json.loads(match.group(1))
            except json.JSONDecodeError as error:
                raise ValueError(f"Toro locator returned invalid result JSON: {error}") from error
            break
    if locations is None:
        if re.search(
            r"<div\b[^>]*class=[\"'][^\"']*\balert\b[^\"']*[\"'][^>]*>"
            r"\s*There was no data found\.\s*</div>",
            page_text,
            re.IGNORECASE,
        ):
            return [], [1]
        raise ValueError("Toro locator response did not include its dealer result payload.")

    page_numbers = {1}
    for link in parser.links:
        absolute = urljoin(TORO_LOCATOR, link)
        parsed = urlparse(absolute)
        if parsed.netloc != urlparse(TORO_LOCATOR).netloc:
            continue
        for value in parse_qs(parsed.query).get("page", []):
            try:
                page_numbers.add(int(value))
            except ValueError:
                continue
    return locations, sorted(page_numbers)


def toro_record(source: dict, seed: dict) -> dict:
    address = source.get("Address") or {}
    address_parts = [
        str(address.get(field) or "").strip()
        for field in ("AddressLine1", "AddressLine2", "AddressLine3")
    ]
    address_text = ", ".join(part for part in address_parts if part)
    country = normalize_country(address.get("Country"))
    if country == str(address.get("Country") or "").strip().upper():
        country = normalize_country(seed.get("Country"))
    seed_postal = seed.get("ZIP/Postal Code", "")
    return {
        "Manufacturer": "Toro",
        "Dealer Name": str(source.get("Name") or "").strip(),
        "Address": address_text,
        "City": str(address.get("City") or "").strip(),
        "County": "",
        "State/Province": str(address.get("Region") or "").strip(),
        "Country": country,
        "ZIP/Postal Code": str(address.get("PostalCode") or "").strip(),
        "Latitude": number_or_none(source.get("Latitude")),
        "Longitude": number_or_none(source.get("Longitude")),
        "Products": "Homeowner: Lawn Mowers (locator search criterion)",
        "Source Dealer ID": str(source.get("DealerId") or source.get("LocationId") or "").strip(),
        "Phone": str(source.get("Phone") or "").strip(),
        "Website": str(source.get("WebSite") or source.get("AltWebsite") or "").strip(),
        "Source URL": TORO_LOCATOR,
        "Search Seed": f"{seed['Country']} {seed_postal}",
        "Search Radius Miles": 25,
    }


def toro_seed_rows(linde_rows: list[dict]) -> list[dict]:
    seeds: dict[tuple[str, str], dict] = {}
    for row in linde_rows:
        country = row["Country"]
        postal = str(row.get("ZIP/Postal Code") or "").strip()
        if country not in COUNTRY_CODES or not postal:
            continue
        seeds.setdefault((country, postal.casefold()), row)
    return [seeds[key] for key in sorted(seeds)]


def collect_toro(
    seeds: list[dict],
    delay_seconds: float,
) -> tuple[list[dict], list[dict]]:
    records_by_key: dict[tuple[str, str, str], dict] = {}
    seed_summary: list[dict] = []
    failures: list[dict] = []
    requests_made = 0

    for seed_index, seed in enumerate(seeds):
        country_code = COUNTRY_CODES[seed["Country"]]
        pages_to_fetch = [1]
        fetched_pages: set[int] = set()
        seed_results = 0
        base_parameters = {
            "countryCode": country_code,
            "postalCode": seed["ZIP/Postal Code"],
            **TORO_QUERY,
        }
        while pages_to_fetch:
            page_number = pages_to_fetch.pop(0)
            if page_number in fetched_pages:
                continue
            fetched_pages.add(page_number)
            parameters = dict(base_parameters)
            if page_number > 1:
                parameters["page"] = str(page_number)
            request_url = f"{TORO_LOCATOR}?{urlencode(parameters)}"
            if requests_made:
                time.sleep(delay_seconds)
            requests_made += 1
            try:
                page_text = fetch_url(request_url)
                page_records, page_numbers = parse_toro_page(page_text)
            except (RuntimeError, ValueError) as error:
                failures.append(
                    {
                        "manufacturer": "Toro",
                        "stage": "locator_search",
                        "search_seed": f"{seed['Country']} {seed['ZIP/Postal Code']}",
                        "page": page_number,
                        "error": str(error),
                    }
                )
                break

            for source in page_records:
                row = toro_record(source, seed)
                key = (
                    row["Source Dealer ID"],
                    intelligence.normalized_key(row["Address"]),
                    intelligence.normalized_key(row["ZIP/Postal Code"]),
                )
                existing = records_by_key.get(key)
                if existing:
                    prior_seeds = set(filter(None, existing["Search Seed"].split("; ")))
                    prior_seeds.add(row["Search Seed"])
                    existing["Search Seed"] = "; ".join(sorted(prior_seeds))
                else:
                    records_by_key[key] = row
                seed_results += 1
            pages_to_fetch.extend(
                page for page in page_numbers if page not in fetched_pages
            )

        seed_summary.append(
            {
                "manufacturer": "Toro",
                "country": seed["Country"],
                "state_province": seed["State/Province"],
                "postal_code": seed["ZIP/Postal Code"],
                "pages_fetched": len(fetched_pages),
                "result_rows_before_deduplication": seed_results,
                "status": "failed" if any(
                    failure["search_seed"]
                    == f"{seed['Country']} {seed['ZIP/Postal Code']}"
                    for failure in failures
                ) else "success",
            }
        )
        if (seed_index + 1) % 25 == 0:
            print(
                f"Toro postal seeds completed: {seed_index + 1}/{len(seeds)} "
                f"({requests_made} requests)"
            )
    print(f"Toro locator requests made: {requests_made}")
    return list(records_by_key.values()), seed_summary + failures


def deduplicate_records(records: list[dict]) -> list[dict]:
    unique: dict[tuple[str, str, str], dict] = {}
    for row in records:
        key = (
            str(row.get("Source Dealer ID") or ""),
            intelligence.normalized_key(row.get("Address")),
            intelligence.normalized_key(row.get("ZIP/Postal Code")),
        )
        unique.setdefault(key, row)
    return list(unique.values())


def core_records(workbook_path: Path) -> list[dict]:
    records, _ = intelligence.read_workbook(workbook_path)
    output = []
    for row in records:
        normalized = {column: row.get(column, "") for column in DEALER_COLUMNS}
        normalized["Source Dealer ID"] = ""
        normalized["Phone"] = ""
        normalized["Website"] = ""
        normalized["Source URL"] = intelligence.CORE_SOURCE_URLS.get(
            str(row.get("Manufacturer") or ""), "Existing dealer locator workbook"
        )
        normalized["Search Seed"] = ""
        normalized["Search Radius Miles"] = ""
        output.append(normalized)
    return output


def match_type(first: dict, second: dict) -> tuple[str | None, float | None]:
    if intelligence.normalized_key(first.get("Country")) != intelligence.normalized_key(
        second.get("Country")
    ):
        return None, None
    address_match = (
        intelligence.normalized_key(first.get("Address"))
        and intelligence.normalized_key(first.get("Address"))
        == intelligence.normalized_key(second.get("Address"))
        and intelligence.normalized_key(first.get("City"))
        == intelligence.normalized_key(second.get("City"))
    )
    distance = intelligence.haversine_meters(
        first.get("Latitude"),
        first.get("Longitude"),
        second.get("Latitude"),
        second.get("Longitude"),
    )
    if address_match:
        if distance != float("inf") and distance > 5000:
            return "address_match_with_coordinate_conflict", distance
        return "exact_address_co-location", distance if distance != float("inf") else None
    if distance <= 100:
        return "coordinate_co-location_within_100m", distance
    if distance <= 1000:
        return "nearby_within_1km", distance
    if distance <= 5000:
        return "nearby_within_5km", distance
    return None, distance if distance != float("inf") else None


def build_overlaps(
    linde_rows: list[dict],
    toro_rows: list[dict],
    core_rows: list[dict],
) -> list[dict]:
    candidates = [
        *((row, "Linde Material Handling") for row in linde_rows),
        *((row, "Toro") for row in toro_rows),
    ]
    others = [
        *((row, "Linde Material Handling") for row in linde_rows),
        *((row, "Toro") for row in toro_rows),
        *((row, str(row.get("Manufacturer") or "")) for row in core_rows),
    ]
    seen: set[tuple[str, str, str, str, str, str, str]] = set()
    output = []
    for first, first_manufacturer in candidates:
        for second, second_manufacturer in others:
            if first is second or first_manufacturer == second_manufacturer:
                continue
            match, distance = match_type(first, second)
            if match is None:
                continue
            pair = sorted(
                (
                    (first_manufacturer, first),
                    (second_manufacturer, second),
                ),
                key=lambda item: (
                    item[0].casefold(),
                    intelligence.normalized_key(item[1].get("Dealer Name")),
                    intelligence.normalized_key(item[1].get("Address")),
                ),
            )
            first_manufacturer, first = pair[0]
            second_manufacturer, second = pair[1]
            identity = (
                first_manufacturer,
                str(first.get("Source Dealer ID") or ""),
                intelligence.normalized_key(first.get("Address")),
                second_manufacturer,
                str(second.get("Source Dealer ID") or ""),
                intelligence.normalized_key(second.get("Address")),
                match,
            )
            if identity in seen:
                continue
            seen.add(identity)
            interpretation = (
                "Address text matches, but the coordinates are over 5 km apart; "
                "verify the source records before interpreting this as co-location."
                if match == "address_match_with_coordinate_conflict"
                else "Locator co-location or nearby candidate only; it does not prove "
                "common ownership or that the manufacturers are sold at the same branch."
            )
            output.append(
                {
                    "Manufacturer A": first_manufacturer,
                    "Dealer A": first.get("Dealer Name", ""),
                    "Manufacturer B": second_manufacturer,
                    "Dealer B": second.get("Dealer Name", ""),
                    "Match Type": match,
                    "Distance Meters": round(distance, 1) if distance is not None else "",
                    "Country": first.get("Country", ""),
                    "City A": first.get("City", ""),
                    "City B": second.get("City", ""),
                    "Address A": first.get("Address", ""),
                    "Address B": second.get("Address", ""),
                    "Source A": first.get("Source URL", ""),
                    "Source B": second.get("Source URL", ""),
                    "Interpretation": interpretation,
                }
            )
    return output


def write_csv(path: Path, rows: list[dict], columns: list[str]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as output:
        writer = csv.DictWriter(output, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def write_workbook(
    path: Path,
    linde_rows: list[dict],
    toro_rows: list[dict],
    core_rows: list[dict],
    overlaps: list[dict],
    seeds_and_failures: list[dict],
    summary: list[dict],
) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)
    sheets = [
        ("Summary", summary, ["Metric", "Value", "Interpretation"]),
        ("Linde NA Dealers", linde_rows, DEALER_COLUMNS),
        ("Toro Local Search", toro_rows, DEALER_COLUMNS),
        ("Core OEM Dealers", core_rows, DEALER_COLUMNS),
        ("Observed Overlap", overlaps, OVERLAP_COLUMNS),
        (
            "Toro Search Seeds",
            seeds_and_failures,
            [
                "manufacturer",
                "country",
                "state_province",
                "postal_code",
                "pages_fetched",
                "result_rows_before_deduplication",
                "status",
                "stage",
                "search_seed",
                "page",
                "error",
            ],
        ),
    ]
    for title, rows, columns in sheets:
        sheet = workbook.create_sheet(title)
        sheet.append(columns)
        for row in rows:
            sheet.append([row.get(column, "") for column in columns])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
        for column_index, column in enumerate(columns, 1):
            values = [
                str(sheet.cell(row=row_index, column=column_index).value or "")
                for row_index in range(1, min(sheet.max_row, 200) + 1)
            ]
            width = min(max(max((len(value) for value in values), default=8) + 2, 10), 42)
            sheet.column_dimensions[get_column_letter(column_index)].width = width
    workbook.save(path)


def read_linde_csv(path: Path) -> list[dict]:
    """Load Linde rows saved by an earlier run, so no web request is needed."""
    with path.open(encoding="utf-8-sig", newline="") as source:
        rows = list(csv.DictReader(source))
    for row in rows:
        row["Latitude"] = number_or_none(row.get("Latitude"))
        row["Longitude"] = number_or_none(row.get("Longitude"))
    return rows


def master_has_linde(master_path: Path) -> bool:
    from openpyxl import load_workbook

    workbook = load_workbook(master_path, read_only=True)
    try:
        return MASTER_SHEET in workbook.sheetnames
    finally:
        workbook.close()


def add_linde_to_master(master_path: Path, linde_rows: list[dict]) -> tuple[Path, Path]:
    """Append Linde to the main workbook (backup first, existing rows verified).

    Toro is not added here: the ground-maintenance collector already covers it.
    """
    # Imported here because collect_na_ce_locations imports modules that import this one.
    import collect_na_ce_locations as na_ce

    notes = [
        {
            "Manufacturer": MASTER_SHEET,
            "Locations": len(linde_rows),
            "Collection Status": "Collected from the official Linde North American locator feed",
            "Coverage / Limitation": (
                "All records the feed returns for the United States, Canada and Mexico. "
                "County and Products are blank because the feed does not provide them."
            ),
            "Official Locator": LINDE_LOCATOR,
        }
    ]
    return na_ce.save_workbook(
        master_path,
        {MASTER_SHEET: linde_rows},
        notes,
        notes_sheet_name="Linde Collection Notes",
        backup_tag="linde",
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT)
    parser.add_argument(
        "--master-workbook",
        type=Path,
        default=MASTER_WORKBOOK,
        help="Workbook used with --add-to-master (default: NA_expanded).",
    )
    parser.add_argument(
        "--add-to-master",
        action="store_true",
        help="Also append Linde to the main workbook. Off by default: Linde stays "
        "out of the main workbook and is written only to the output folder.",
    )
    parser.add_argument(
        "--linde-csv",
        type=Path,
        help="Use Linde rows from a saved CSV instead of fetching them.",
    )
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--delay-seconds", type=float, default=0.35)
    parser.add_argument(
        "--skip-toro",
        action="store_true",
        help="Collect Linde's complete North American locator list without Toro searches.",
    )
    args = parser.parse_args()
    if args.delay_seconds < 0.25:
        parser.error("--delay-seconds must be at least 0.25 to avoid rapid requests.")
    if not args.input.exists():
        raise FileNotFoundError(f"Input workbook does not exist: {args.input}")

    if args.add_to_master:
        if not args.master_workbook.exists():
            raise FileNotFoundError(f"Main workbook does not exist: {args.master_workbook}")
        if master_has_linde(args.master_workbook):
            raise ValueError(
                f"{MASTER_SHEET} is already in {args.master_workbook.name}. "
                "Remove that sheet and its All Dealers rows first."
            )

    args.output_dir.mkdir(parents=True, exist_ok=True)
    if args.linde_csv:
        linde_rows = read_linde_csv(args.linde_csv)
    else:
        linde_rows = linde_locations(fetch_url(LINDE_ENDPOINT))
    core_rows = core_records(args.input)
    if args.skip_toro:
        toro_rows, seed_rows = [], []
    else:
        seeds = toro_seed_rows(linde_rows)
        toro_rows, seed_rows = collect_toro(seeds, args.delay_seconds)

    overlaps = build_overlaps(linde_rows, toro_rows, core_rows)
    seed_summary = [row for row in seed_rows if "status" in row]
    failures = [row for row in seed_rows if "error" in row]
    counts_by_country: Counter[str] = Counter(
        row["Country"] for row in linde_rows
    )
    toro_by_country: Counter[str] = Counter(row["Country"] for row in toro_rows)
    summary = [
        {
            "Metric": "Linde North American dealer locations",
            "Value": len(linde_rows),
            "Interpretation": "All records returned by the official Linde locator feed for the United States, Canada, and Mexico.",
        },
        {
            "Metric": "Linde locations by country",
            "Value": json.dumps(dict(counts_by_country), ensure_ascii=False, sort_keys=True),
            "Interpretation": "Countries outside the requested North American scope were excluded.",
        },
        {
            "Metric": "Toro unique dealer locations",
            "Value": len(toro_rows),
            "Interpretation": "Results are scoped to a 25-mile radius around Linde dealer postal-code seeds and the Toro Homeowner/Lawn Mowers locator category.",
        },
        {
            "Metric": "Toro locations by country",
            "Value": json.dumps(dict(toro_by_country), ensure_ascii=False, sort_keys=True),
            "Interpretation": "Only locations returned by the seeded local searches; not Toro network totals.",
        },
        {
            "Metric": "Toro postal-code searches",
            "Value": len(seed_summary),
            "Interpretation": "One search per distinct North American Linde dealer postal code.",
        },
        {
            "Metric": "Toro search failures",
            "Value": len(failures),
            "Interpretation": "See Toro Search Seeds for the affected postal codes and errors.",
        },
        {
            "Metric": "Observed cross-manufacturer location pairs",
            "Value": len(overlaps),
            "Interpretation": "Includes exact address, within-100m coordinate, within-1km, and within-5km candidates; match type must be reviewed.",
        },
        {
            "Metric": "Coverage limitation",
            "Value": "Pilot",
            "Interpretation": "Toro was searched locally around Linde branch postal codes; absence from these results is not evidence that Toro has no nearby dealer elsewhere.",
        },
    ]

    linde_columns = DEALER_COLUMNS
    write_csv(args.output_dir / "linde_na_locations.csv", linde_rows, linde_columns)
    write_csv(args.output_dir / "toro_local_search_locations.csv", toro_rows, DEALER_COLUMNS)
    write_csv(args.output_dir / "core_oem_locations.csv", core_rows, DEALER_COLUMNS)
    write_csv(args.output_dir / "manufacturer_overlap.csv", overlaps, OVERLAP_COLUMNS)
    write_csv(
        args.output_dir / "toro_search_seeds.csv",
        [row for row in seed_rows if "status" in row],
        [
            "manufacturer",
            "country",
            "state_province",
            "postal_code",
            "pages_fetched",
            "result_rows_before_deduplication",
            "status",
        ],
    )
    write_csv(
        args.output_dir / "scraping_failures.csv",
        failures,
        ["manufacturer", "stage", "search_seed", "page", "error"],
    )
    write_csv(args.output_dir / "collection_summary.csv", summary, [
        "Metric",
        "Value",
        "Interpretation",
    ])
    workbook_path = args.output_dir / "Additional_Manufacturer_Locator_Pilot.xlsx"
    write_workbook(
        workbook_path,
        linde_rows,
        toro_rows,
        core_rows,
        overlaps,
        seed_rows,
        summary,
    )
    master_result = {}
    if args.add_to_master:
        saved, backup = add_linde_to_master(args.master_workbook, linde_rows)
        master_result = {"master_workbook": str(saved.resolve()), "backup": str(backup.resolve())}
    result = {
        **master_result,
        "output_dir": str(args.output_dir.resolve()),
        "workbook": str(workbook_path.resolve()),
        "linde_records": len(linde_rows),
        "toro_unique_records": len(toro_rows),
        "toro_search_seeds": len(seed_summary),
        "toro_search_failures": len(failures),
        "observed_overlap_pairs": len(overlaps),
    }
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
