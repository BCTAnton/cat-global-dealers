"""Collect available North American construction-equipment dealer locator records."""

from __future__ import annotations

import argparse
import csv
import json
import math
import os
import shutil
import subprocess
import tempfile
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlencode

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

import collect_dealer_locations as core
import collect_bobcat_agco_jcb as overlap_helper


ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
OUTPUT_DIR = ROOT / "na_ce_locations_output"
BACKUP_DIR = ROOT / "archive" / "previous_workbooks"

WACKER_URL = "https://api.shop.wackerneuson.com/ws/v2/amd/locationfinder/locations"
KOBELCO_URL = "https://kobelco-usa.com/api/dealers/"
HITACHI_PAGE = "https://www.hitachicm.com/us/en/dealer-locator/"
HITACHI_DATA_URL = (
    "https://www.hitachicm.com/content/hitachicm/us/en/dealer-locator/"
    "jcr:content/root/container/dealerlocator_copy.json"
)
HYUNDAI_URL = "https://na.hd-hyundaice.com/api/dealer-search"
HYUNDAI_PAGE = "https://na.hd-hyundaice.com/find-dealer"
DEVELON_URL = "https://na.develon-ce.com/api/de/dealer"
DEVELON_PAGE = "https://na.develon-ce.com/en/find-a-dealer"
ARCGIS_GEOCODER_URL = (
    "https://geocode.arcgis.com/arcgis/rest/services/World/GeocodeServer"
)

MAIN_COLUMNS = core.FIELDS
COUNTRY_NAMES = {
    "US": "United States",
    "USA": "United States",
    "CA": "Canada",
    "MX": "Mexico",
}
MANUFACTURERS = (
    "Wacker Neuson",
    "Kobelco",
    "Hitachi",
    "Hyundai Construction Equipment",
    "DEVELON",
)
USER_AGENT = "DealerLocationsCollector/1.0"


def fetch_json(url: str) -> dict | list:
    curl = shutil.which("curl.exe") or shutil.which("curl")
    if not curl:
        raise RuntimeError("curl.exe is required to fetch public dealer data.")
    command = [
        curl,
        "--fail",
        "--silent",
        "--show-error",
        "--location",
        "--retry",
        "2",
        "--retry-delay",
        "1",
        "--max-time",
        "60",
        "--user-agent",
        USER_AGENT,
        "--header",
        "Accept: application/json",
        url,
    ]
    try:
        response = subprocess.run(
            command,
            check=True,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=65,
        )
    except subprocess.CalledProcessError as error:
        detail = error.stderr.strip() or f"curl exited with {error.returncode}"
        raise RuntimeError(f"Unable to fetch {url}: {detail}") from error
    except subprocess.TimeoutExpired as error:
        raise RuntimeError(f"Timed out fetching {url}") from error
    try:
        result = json.loads(response.stdout)
    except json.JSONDecodeError as error:
        raise ValueError(f"Locator returned invalid JSON: {error}") from error
    if isinstance(result, str):
        try:
            result = json.loads(result)
        except json.JSONDecodeError as error:
            raise ValueError(f"Locator returned encoded invalid JSON: {error}") from error
    if not isinstance(result, (dict, list)):
        raise ValueError("Locator response was not a JSON object or array.")
    return result


def numeric_coordinate(value: object, *, latitude: bool) -> float | None:
    try:
        coordinate = float(value)
    except (TypeError, ValueError):
        return None
    limit = 90 if latitude else 180
    if not math.isfinite(coordinate) or not -limit <= coordinate <= limit:
        return None
    return coordinate


def make_row(
    manufacturer: str,
    name: object,
    address: object,
    city: object,
    region: object,
    country: object,
    postal: object,
    latitude: object,
    longitude: object,
    products: object = "",
    county: object = "",
) -> dict:
    country_name = COUNTRY_NAMES.get(str(country or "").strip().upper(), str(country or ""))
    row = core.make_row(
        manufacturer,
        name,
        address,
        city=city or "",
        county=county or "",
        region=region or "",
        country=country_name,
        postal=postal or "",
        latitude=numeric_coordinate(latitude, latitude=True),
        longitude=numeric_coordinate(longitude, latitude=False),
        products=products or "",
    )
    return row


def location_key(row: dict) -> tuple[str, str, str, str]:
    address_key = "|".join(
        (
            core.clean(row["Address"]).casefold(),
            core.clean(row["ZIP/Postal Code"]).casefold(),
        )
    )
    if not address_key.strip("|"):
        latitude = row.get("Latitude")
        longitude = row.get("Longitude")
        if latitude is not None and longitude is not None:
            address_key = f"{latitude:.5f}|{longitude:.5f}"
        else:
            address_key = core.clean(row["Dealer Name"]).casefold()
    return (
        row["Manufacturer"],
        core.clean(row["Country"]).casefold(),
        core.clean(row["City"]).casefold(),
        address_key,
    )


def deduplicate(rows: list[dict]) -> list[dict]:
    unique: dict[tuple[str, str, str, str], dict] = {}
    for row in rows:
        key = location_key(row)
        current = unique.get(key)
        if current is None:
            unique[key] = row.copy()
            continue
        product_values = {
            value.strip()
            for existing_value in (current.get("Products"), row.get("Products"))
            if existing_value
            for value in str(existing_value).split(";")
            if value.strip()
        }
        current["Products"] = "; ".join(sorted(product_values, key=str.casefold))
        if not current.get("County") and row.get("County"):
            current["County"] = row["County"]
    return list(unique.values())


def geocode_missing_rows(
    rows: list[dict],
    issues: list[dict],
    delay_seconds: float,
) -> None:
    previous_request = 0.0
    for row in rows:
        if row.get("Latitude") is not None and row.get("Longitude") is not None:
            continue
        query = ", ".join(
            part
            for part in (
                row.get("Address"),
                row.get("City"),
                row.get("State/Province"),
                row.get("ZIP/Postal Code"),
                row.get("Country"),
            )
            if part
        )
        if not query:
            issues.append(
                {
                    "manufacturer": row["Manufacturer"],
                    "stage": "geocoding",
                    "search_seed": row["Dealer Name"],
                    "error": "No address fields were available to geocode.",
                }
            )
            continue
        elapsed = time.monotonic() - previous_request
        if previous_request and elapsed < delay_seconds:
            time.sleep(delay_seconds - elapsed)
        previous_request = time.monotonic()
        url = ARCGIS_GEOCODER_URL + "/findAddressCandidates?" + urlencode(
            {
                "SingleLine": query,
                "outFields": "Addr_type,Match_addr",
                "maxLocations": 1,
                "f": "json",
            }
        )
        try:
            response = fetch_json(url)
            candidates = response.get("candidates") if isinstance(response, dict) else None
            candidate = candidates[0] if candidates else None
            if not candidate or float(candidate.get("score") or 0) < 80:
                raise ValueError("No sufficiently confident geocoding candidate.")
            location = candidate.get("location") or {}
            latitude = numeric_coordinate(location.get("y"), latitude=True)
            longitude = numeric_coordinate(location.get("x"), latitude=False)
            if latitude is None or longitude is None:
                raise ValueError("Geocoding candidate had invalid coordinates.")
            row["Latitude"] = latitude
            row["Longitude"] = longitude
        except (RuntimeError, ValueError, TypeError) as error:
            issues.append(
                {
                    "manufacturer": row["Manufacturer"],
                    "stage": "geocoding",
                    "search_seed": row["Dealer Name"],
                    "error": str(error),
                }
            )


def wacker_rows() -> tuple[list[dict], list[dict]]:
    rows = []
    issues = []
    for code, country in COUNTRY_NAMES.items():
        if code == "USA":
            continue
        url = WACKER_URL + "?" + urlencode(
            {"country": code, "brands": "WACKER_NEUSON", "lang": "en"}
        )
        try:
            response = fetch_json(url)
            features = (
                response
                if isinstance(response, list)
                else response.get("features")
                if isinstance(response, dict)
                else None
            )
            if not isinstance(features, list):
                raise ValueError("Wacker response did not contain a GeoJSON feature list.")
            for feature in features:
                properties = feature.get("properties") or {}
                geometry = feature.get("geometry") or {}
                coordinates = geometry.get("coordinates") or []
                if geometry.get("type") != "Point" or len(coordinates) < 2:
                    continue
                address = properties.get("address") or {}
                source_country = (
                    (address.get("country") or {}).get("isocode") or code
                )
                if source_country not in COUNTRY_NAMES:
                    continue
                street = ", ".join(
                    part
                    for part in (
                        address.get("addressLine1"),
                        address.get("addressLine2"),
                    )
                    if part
                )
                name = " ".join(
                    part
                    for part in (properties.get("name1"), properties.get("name2"))
                    if part
                )
                rows.append(
                    make_row(
                        "Wacker Neuson",
                        name,
                        street,
                        address.get("city"),
                        (address.get("state") or {}).get("name"),
                        source_country,
                        address.get("postalCode"),
                        coordinates[1],
                        coordinates[0],
                    )
                )
        except (RuntimeError, ValueError) as error:
            issues.append(
                {
                    "manufacturer": "Wacker Neuson",
                    "stage": "country_feed",
                    "search_seed": country,
                    "error": str(error),
                }
            )
    return deduplicate(rows), issues


def kobelco_rows() -> tuple[list[dict], list[dict]]:
    issues = []
    response = fetch_json(KOBELCO_URL)
    features = (
        response
        if isinstance(response, list)
        else response.get("features")
        if isinstance(response, dict)
        else None
    )
    if not isinstance(features, list):
        raise ValueError("Kobelco response did not contain a GeoJSON feature list.")
    rows = []
    for feature in features:
        properties = feature.get("properties") or {}
        country = properties.get("country")
        if country not in COUNTRY_NAMES.values():
            continue
        coordinates = (feature.get("geometry") or {}).get("coordinates") or []
        if len(coordinates) < 2:
            issues.append(
                {
                    "manufacturer": "Kobelco",
                    "stage": "record_normalization",
                    "search_seed": properties.get("name", ""),
                    "error": "Dealer result had no GeoJSON point coordinates.",
                }
            )
            continue
        rows.append(
            make_row(
                "Kobelco",
                properties.get("name"),
                properties.get("streetAddress"),
                properties.get("city"),
                properties.get("state"),
                country,
                properties.get("postalCode"),
                coordinates[1],
                coordinates[0],
            )
        )
    return deduplicate(rows), issues


def first_value(value: object) -> object:
    if isinstance(value, list):
        return value[0] if value else ""
    return value


def hitachi_rows() -> tuple[list[dict], list[dict]]:
    issues = []
    response = fetch_json(HITACHI_DATA_URL)
    records = (response.get("dealerNetwork") or {}).get("dealerInfo") if isinstance(
        response, dict
    ) else None
    if not isinstance(records, list):
        raise ValueError("Hitachi response did not contain dealerNetwork.dealerInfo.")
    rows = []
    for record in records:
        country = first_value(record.get("country"))
        if country not in COUNTRY_NAMES:
            continue
        address_text = str(first_value(record.get("dealerAddress")) or "").strip()
        street, parsed_city, parsed_region, parsed_country, postal = core.parse_address_parts(
            address_text, country
        )
        city = first_value(record.get("city")) or parsed_city
        region = first_value(record.get("stateProvince")) or parsed_region
        postal = postal or ""
        row = make_row(
            "Hitachi",
            record.get("dealerName"),
            street or address_text,
            city,
            region,
            parsed_country or country,
            postal,
            record.get("latitude"),
            record.get("longitude"),
            county=first_value(record.get("subRegion")),
        )
        if row["Latitude"] is None or row["Longitude"] is None:
            issues.append(
                {
                    "manufacturer": "Hitachi",
                    "stage": "record_normalization",
                    "search_seed": row["Dealer Name"],
                    "error": "Dealer result did not contain valid coordinates.",
                }
            )
        rows.append(row)
    return deduplicate(rows), issues


def origin_seeds() -> list[tuple[str, str, float, float]]:
    seen = set()
    seeds = []
    for country_code, name, latitude, longitude in core.SEARCH_ORIGINS:
        key = (country_code, round(latitude, 3), round(longitude, 3))
        if key in seen:
            continue
        seen.add(key)
        seeds.append((country_code, name, latitude, longitude))
    return seeds


def query_radius_api(
    endpoint: str,
    *,
    country_param: str,
    longitude_param: str,
    radius: int | None,
    delay_seconds: float,
    countries: set[str],
    manufacturer: str,
) -> tuple[list[dict], list[dict], list[dict]]:
    rows = []
    issues = []
    statuses = []
    previous_request = 0.0
    pending = [
        seed
        for seed in origin_seeds()
        if seed[0] in countries
    ]
    seen_seeds = set()
    for pass_number in range(2 if manufacturer == "DEVELON" else 1):
        current = pending
        pending = []
        for country_code, seed_name, latitude, longitude in current:
            seed_key = (country_code, round(latitude, 3), round(longitude, 3))
            if seed_key in seen_seeds:
                continue
            seen_seeds.add(seed_key)
            params = {
                "lat": f"{latitude:.6f}",
                longitude_param: f"{longitude:.6f}",
                country_param: country_code,
            }
            if radius is not None:
                params["radius"] = str(radius)
            if manufacturer == "Hyundai Construction Equipment":
                url = endpoint + "?" + urlencode(
                    {
                        "lat": params["lat"],
                        "lon": params["lon"],
                        "radius": params["radius"],
                    }
                )
            else:
                params["language"] = "en"
                url = endpoint + "?" + urlencode(params)
            elapsed = time.monotonic() - previous_request
            if previous_request and elapsed < delay_seconds:
                time.sleep(delay_seconds - elapsed)
            previous_request = time.monotonic()
            try:
                response = fetch_json(url)
                if manufacturer == "DEVELON":
                    results = (
                        response
                        if isinstance(response, list)
                        else response.get("dealers")
                        if isinstance(response, dict)
                        else None
                    )
                else:
                    results = response
                if not isinstance(results, list):
                    raise ValueError("Locator search response was not a result list.")
                at_limit = manufacturer == "DEVELON" and len(results) >= 10
                statuses.append(
                    {
                        "manufacturer": manufacturer,
                        "country": COUNTRY_NAMES[country_code],
                        "search_seed": seed_name,
                        "result_count": len(results),
                        "at_result_limit": at_limit,
                    }
                )
                if at_limit and pass_number == 0:
                    for latitude_offset in (-0.9, 0.9):
                        for longitude_offset in (-1.2, 1.2):
                            pending.append(
                                (
                                    country_code,
                                    f"Refined {seed_name} "
                                    f"{latitude_offset:+.1f},{longitude_offset:+.1f}",
                                    latitude + latitude_offset,
                                    longitude + longitude_offset,
                                )
                            )
                for result in results:
                    if manufacturer == "Hyundai Construction Equipment":
                        result_country = result.get("country")
                        row = make_row(
                            manufacturer,
                            result.get("companyName"),
                            ", ".join(
                                part
                                for part in (
                                    result.get("addressLine1"),
                                    result.get("addressLine2"),
                                )
                                if part
                            ),
                            result.get("city"),
                            result.get("stateProvidence"),
                            result_country,
                            result.get("postalCode"),
                            result.get("latitude"),
                            result.get("longitude"),
                        )
                    else:
                        result_country = result.get("countryCode")
                        row = make_row(
                            manufacturer,
                            result.get("name"),
                            ", ".join(
                                part
                                for part in (
                                    result.get("address1"),
                                    result.get("address2"),
                                )
                                if part
                            ),
                            result.get("city"),
                            result.get("region"),
                            result_country,
                            result.get("postalCode"),
                            result.get("lat"),
                            result.get("lng"),
                        )
                    normalized_country = COUNTRY_NAMES.get(
                        str(result_country or "").strip().upper(),
                        str(result_country or "").strip(),
                    )
                    if normalized_country in COUNTRY_NAMES.values():
                        if row["Latitude"] is None or row["Longitude"] is None:
                            issues.append(
                                {
                                    "manufacturer": manufacturer,
                                    "stage": "record_normalization",
                                    "search_seed": seed_name,
                                    "error": f"Missing coordinates for {row['Dealer Name']}.",
                                }
                            )
                        rows.append(row)
            except (RuntimeError, ValueError) as error:
                issues.append(
                    {
                        "manufacturer": manufacturer,
                        "stage": "locator_search",
                        "search_seed": f"{COUNTRY_NAMES[country_code]} {seed_name}",
                        "error": str(error),
                    }
                )
    return deduplicate(rows), issues, statuses


def load_existing_rows(workbook_path: Path) -> list[dict]:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    if "All Dealers" not in workbook.sheetnames:
        raise ValueError(f"{workbook_path} is missing the All Dealers sheet.")
    sheet = workbook["All Dealers"]
    iterator = sheet.iter_rows(values_only=True)
    headers = next(iterator)
    rows = []
    for values in iterator:
        record = dict(zip(headers, values))
        rows.append(
            {
                column: record.get(column) if record.get(column) is not None else ""
                for column in MAIN_COLUMNS
            }
        )
    workbook.close()
    return rows


def existing_manufacturer_names(workbook_path: Path) -> set[str]:
    return {str(row["Manufacturer"]) for row in load_existing_rows(workbook_path)}


def write_csv(path: Path, rows: list[dict], fields: list[str]) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def note_rows(
    counts: dict[str, int],
    search_statuses: dict[str, list[dict]] | None = None,
    country_counts: dict[str, dict[str, int]] | None = None,
) -> list[dict]:
    search_statuses = search_statuses or {}
    country_counts = country_counts or {}
    develon_status = search_statuses.get("DEVELON", [])
    develon_capped = sum(bool(result.get("at_result_limit")) for result in develon_status)
    develon_countries = country_counts.get("DEVELON", {})
    develon_coverage = (
        f"Returned records: {', '.join(sorted(develon_countries)) or 'none'}; "
        f"{develon_capped} of {len(develon_status)} searches returned the 10-record "
        "limit after one local refinement pass. Coverage is incomplete; no Mexico "
        "record surfaced in the searches."
    )
    return [
        {
            "Manufacturer": "Yanmar",
            "Locations": 0,
            "Collection Status": "Not collected",
            "Coverage / Limitation": (
                "Official US/Canada/Mexico locator pages returned HTTP 403 from this "
                "environment; no access restriction was bypassed."
            ),
            "Official Locator": "https://www.yanmar.com/us/dealerlocator/",
        },
        {
            "Manufacturer": "Wacker Neuson",
            "Locations": counts.get("Wacker Neuson", 0),
            "Collection Status": "Collected",
            "Coverage / Limitation": (
                "Country-wide public locator response for US, Canada, and Mexico; "
                "all Wacker-filtered point results retained after location deduplication. "
                "Some category labels are missing, and locator results include service "
                "partners, resellers, or branches as well as dealers. Products are "
                "intentionally blank; county is blank when not supplied."
            ),
            "Official Locator": "https://locations.wackerneuson.com/",
        },
        {
            "Manufacturer": "CASE",
            "Locations": 0,
            "Collection Status": "Not collected",
            "Coverage / Limitation": (
                "The official locator requires country-first interactive searches; "
                "a public bulk dealer response/schema was not verified."
            ),
            "Official Locator": (
                "https://www.casece.com/en-us/northamerica/resources/dealer-locator"
            ),
        },
        {
            "Manufacturer": "Kobelco",
            "Locations": counts.get("Kobelco", 0),
            "Collection Status": "Collected",
            "Coverage / Limitation": (
                "Public GeoJSON locator feed; only US and Canada records were present "
                "in the returned network. Products are intentionally blank; county "
                "is blank when not supplied."
            ),
            "Official Locator": "https://kobelco-usa.com/excavators/dealer-locator",
        },
        {
            "Manufacturer": "Hitachi",
            "Locations": counts.get("Hitachi", 0),
            "Collection Status": "Collected",
            "Coverage / Limitation": (
                "Official locator JSON feed filtered to US and Canada records; "
                "records without a recognized North American country code were excluded. "
                "Products are intentionally blank; county is blank when not supplied."
            ),
            "Official Locator": HITACHI_PAGE,
        },
        {
            "Manufacturer": "Hyundai Construction Equipment",
            "Locations": counts.get("Hyundai Construction Equipment", 0),
            "Collection Status": "Geographic search collection",
            "Coverage / Limitation": (
                "500-mile official locator searches from North American origin points; "
                "no pagination or bulk export was found. Results are not a guaranteed census. "
                "Products are intentionally blank; county is blank when not supplied."
            ),
            "Official Locator": HYUNDAI_PAGE,
        },
        {
            "Manufacturer": "DEVELON",
            "Locations": counts.get("DEVELON", 0),
            "Collection Status": "Geographic search collection",
            "Coverage / Limitation": (
                develon_coverage + " "
                "Results are not a guaranteed census. Products are intentionally blank; "
                "county is blank when not supplied."
            ),
            "Official Locator": DEVELON_PAGE,
        },
    ]


def style_sheet(sheet) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")
    for column in sheet.columns:
        letter = column[0].column_letter
        width = max((len(str(cell.value or "")) for cell in column[:300]), default=12)
        sheet.column_dimensions[letter].width = min(max(width + 2, 12), 45)


def save_workbook(
    workbook_path: Path,
    additions: dict[str, list[dict]],
    collection_notes: list[dict],
    notes_sheet_name: str = "NA CE Collection Notes",
    backup_tag: str = "na_ce",
) -> tuple[Path, Path]:
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup_path = BACKUP_DIR / (
        f"{workbook_path.stem}_before_{backup_tag}_"
        f"{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.xlsx"
    )
    original_rows = load_existing_rows(workbook_path)
    existing_names = {row["Manufacturer"] for row in original_rows}
    existing_workbook = load_workbook(workbook_path, read_only=True)
    sheet_names = set(existing_workbook.sheetnames)
    existing_workbook.close()
    for manufacturer, rows in additions.items():
        if manufacturer in existing_names:
            raise ValueError(
                f"{manufacturer} already exists in All Dealers; refusing to duplicate it."
            )
        if manufacturer in sheet_names:
            raise ValueError(f"Destination sheet already exists: {manufacturer}")

    workbook = load_workbook(workbook_path)
    all_sheet = workbook["All Dealers"]
    headers = [cell.value for cell in all_sheet[1]]
    # Extra trailing columns (for example Match Basis) are allowed and left blank for new rows.
    if headers[: len(MAIN_COLUMNS)] != MAIN_COLUMNS:
        raise ValueError(f"Unexpected All Dealers columns: {headers}")
    for manufacturer, rows in additions.items():
        sheet = workbook.create_sheet(manufacturer)
        sheet.append(MAIN_COLUMNS)
        for row in rows:
            sheet.append([row.get(column, "") or None for column in MAIN_COLUMNS])
        style_sheet(sheet)
    for rows in additions.values():
        for row in rows:
            all_sheet.append([row.get(column, "") or None for column in MAIN_COLUMNS])
    style_sheet(all_sheet)

    old_overlaps = workbook["Locator Overlap"]
    existing_overlap_keys = set()
    old_headers = [cell.value for cell in old_overlaps[1]]
    for values in old_overlaps.iter_rows(min_row=2, values_only=True):
        existing_overlap_keys.add(tuple(values))
    new_rows = [row for rows in additions.values() for row in rows]
    new_overlaps = overlap_helper.overlap_rows(original_rows, new_rows)
    for record in new_overlaps:
        values = tuple(record.get(column, "") for column in overlap_helper.OVERLAP_COLUMNS)
        if values not in existing_overlap_keys:
            old_overlaps.append(list(values))
            existing_overlap_keys.add(values)
    style_sheet(old_overlaps)

    if notes_sheet_name in workbook.sheetnames:
        workbook.remove(workbook[notes_sheet_name])
    notes_sheet = workbook.create_sheet(notes_sheet_name)
    notes_fields = [
        "Manufacturer",
        "Locations",
        "Collection Status",
        "Coverage / Limitation",
        "Official Locator",
    ]
    notes_sheet.append(notes_fields)
    for record in collection_notes:
        notes_sheet.append([record.get(column, "") for column in notes_fields])
    style_sheet(notes_sheet)

    handle, temporary_name = tempfile.mkstemp(
        prefix=f".{workbook_path.stem}_",
        suffix=".tmp.xlsx",
        dir=workbook_path.parent,
    )
    os.close(handle)
    temporary_path = Path(temporary_name)
    try:
        workbook.save(temporary_path)
        workbook.close()
        check = load_workbook(temporary_path, read_only=True, data_only=True)
        result_rows = [
            values[: len(MAIN_COLUMNS)]
            for values in check["All Dealers"].iter_rows(values_only=True)
        ]
        if result_rows[: len(original_rows) + 1] != [
            tuple(MAIN_COLUMNS),
            *[
                tuple(row.get(column, "") or None for column in MAIN_COLUMNS)
                for row in original_rows
            ],
        ]:
            raise ValueError("Existing All Dealers records changed during workbook update.")
        expected_count = len(original_rows) + sum(map(len, additions.values()))
        if len(result_rows) != expected_count + 1:
            raise ValueError("Updated All Dealers row count did not validate.")
        check.close()
        shutil.copy2(workbook_path, backup_path)
        try:
            os.replace(temporary_path, workbook_path)
            saved_path = workbook_path
        except PermissionError as error:
            raise PermissionError(
                f"Cannot write {workbook_path.name}. Close it in Excel and run again. "
                f"A backup was saved to {backup_path}."
            ) from error
    finally:
        if temporary_path.exists():
            temporary_path.unlink()
    return saved_path, backup_path


def collect(
    workbook_path: Path,
    output_dir: Path,
    delay_seconds: float,
) -> None:
    if not workbook_path.exists():
        raise FileNotFoundError(workbook_path)
    if output_dir.exists():
        raise FileExistsError(f"Choose a fresh output directory: {output_dir}")
    names = existing_manufacturer_names(workbook_path)
    conflicts = names.intersection(MANUFACTURERS)
    if conflicts:
        raise ValueError(
            "These manufacturers already exist in the workbook: "
            + ", ".join(sorted(conflicts))
        )

    output_dir.mkdir(parents=True)
    additions: dict[str, list[dict]] = {}
    issues: list[dict] = []
    statuses: dict[str, list[dict]] = {}

    collectors = (
        ("Wacker Neuson", wacker_rows),
        ("Kobelco", kobelco_rows),
        ("Hitachi", hitachi_rows),
    )
    for manufacturer, collector in collectors:
        try:
            rows, errors = collector()
            additions[manufacturer] = rows
            issues.extend(errors)
            print(f"{manufacturer}: {len(rows):,} North American locations")
        except (RuntimeError, ValueError) as error:
            additions[manufacturer] = []
            issues.append(
                {
                    "manufacturer": manufacturer,
                    "stage": "collection",
                    "search_seed": "",
                    "error": str(error),
                }
            )

    hyundai, hyundai_issues, hyundai_status = query_radius_api(
        HYUNDAI_URL,
        country_param="countryCode",
        longitude_param="lon",
        radius=500,
        delay_seconds=delay_seconds,
        countries={"US", "CA"},
        manufacturer="Hyundai Construction Equipment",
    )
    additions["Hyundai Construction Equipment"] = hyundai
    issues.extend(hyundai_issues)
    statuses["Hyundai Construction Equipment"] = hyundai_status
    print(f"Hyundai Construction Equipment: {len(hyundai):,} discovered locations")

    develon, develon_issues, develon_status = query_radius_api(
        DEVELON_URL,
        country_param="countryCode",
        longitude_param="lng",
        radius=None,
        delay_seconds=delay_seconds,
        countries={"US", "CA", "MX"},
        manufacturer="DEVELON",
    )
    additions["DEVELON"] = develon
    issues.extend(develon_issues)
    statuses["DEVELON"] = develon_status
    print(f"DEVELON: {len(develon):,} discovered locations")

    additions = {name: deduplicate(rows) for name, rows in additions.items()}
    for rows in additions.values():
        geocode_missing_rows(rows, issues, delay_seconds)
    counts = {name: len(rows) for name, rows in additions.items()}
    country_counts = {
        manufacturer: {
            country: sum(row["Country"] == country for row in rows)
            for country in sorted({row["Country"] for row in rows})
        }
        for manufacturer, rows in additions.items()
    }
    collection_notes = note_rows(counts, statuses, country_counts)
    for manufacturer, rows in additions.items():
        filename = manufacturer.lower().replace(" ", "_")
        write_csv(output_dir / f"{filename}.csv", rows, MAIN_COLUMNS)
    write_csv(
        output_dir / "collection_notes.csv",
        collection_notes,
        [
            "Manufacturer",
            "Locations",
            "Collection Status",
            "Coverage / Limitation",
            "Official Locator",
        ],
    )
    write_csv(
        output_dir / "collection_issues.csv",
        issues,
        ["manufacturer", "stage", "search_seed", "error"],
    )
    for manufacturer, records in statuses.items():
        filename = manufacturer.lower().replace(" ", "_") + "_search_status.csv"
        write_csv(
            output_dir / filename,
            records,
            [
                "manufacturer",
                "country",
                "search_seed",
                "result_count",
                "at_result_limit",
            ],
        )

    saved_workbook, backup = save_workbook(workbook_path, additions, collection_notes)
    print(
        json.dumps(
            {
                "workbook": str(saved_workbook.resolve()),
                "backup": str(backup.resolve()),
                "output_dir": str(output_dir.resolve()),
                "locations": counts,
                "collection_issues": len(issues),
            },
            indent=2,
        )
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook", type=Path, default=WORKBOOK)
    parser.add_argument("--output-dir", type=Path, default=OUTPUT_DIR)
    parser.add_argument("--delay-seconds", type=float, default=0.35)
    args = parser.parse_args()
    if args.delay_seconds < 0.25:
        parser.error("--delay-seconds must be at least 0.25 seconds.")
    collect(args.workbook, args.output_dir, args.delay_seconds)


if __name__ == "__main__":
    main()
