"""Collect Bobcat, AGCO brand, and JCB dealer locator records."""

from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import time
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from urllib.parse import urlencode

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import collect_dealer_locations as core_collector
import collect_linde_toro_locations as locator
import dealer_intelligence as intelligence


ROOT = Path(__file__).resolve().parent
MASTER_WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
SEED_FILE = ROOT / "additional_manufacturer_pilot_output" / "linde_na_locations.csv"
OUTPUT_DIR = ROOT / "additional_manufacturers_bobcat_agco_jcb_output"

BOBCAT_PAGE = "https://www.bobcat.com/na/en/dealer"
BOBCAT_TOKEN_URL = (
    "https://bobcat.api.bobcat.com/coveo/search/token?region=NA"
)
BOBCAT_SEARCH_URL = "https://platform.cloud.coveo.com/rest/search/v2"
BOBCAT_MAX_PASSES = 4
AGCO_API_URL = (
    "https://locator.agcocorp.com/services/agco/v2/"
    "globalDealerLocatorAPIProxy"
)
AGCO_SOURCES = {
    "Fendt (AGCO)": {
        "brand": "FT",
        "radius": 99,
        "locator": "https://locator.agcocorp.com/Fendt/en_us.html",
    },
    "Massey Ferguson (AGCO)": {
        "brand": "MF",
        "radius": 100,
        "locator": "https://www.masseyferguson.com/en_us/find-a-dealer.html",
    },
}
JCB_PAGE = "https://www.jcb.com/en-US/dealer-search/"
JCB_SEARCH_URL = "https://www.jcb.com/api/v1/contact-search"
GOOGLE_AUTOCOMPLETE_URL = (
    "https://maps.googleapis.com/maps/api/place/autocomplete/json"
)

DEALER_COLUMNS = locator.DEALER_COLUMNS
MAIN_COLUMNS = [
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
]
OVERLAP_COLUMNS = locator.OVERLAP_COLUMNS
COUNTRY_CODES = locator.COUNTRY_CODES
COUNTRY_BY_CODE = {code: country for country, code in COUNTRY_CODES.items()}
STATE_CODES = {
    name.casefold(): code for code, name in core_collector.STATE_NAMES.items()
}
STATE_CODES.update(
    {name.casefold(): code for code, name in core_collector.MEXICO_STATE_NAMES.items()}
)

BOBCAT_FIELDS = [
    "sfmailing_label__c",
    "bobc_address",
    "sfphone",
    "sfwebsite",
    "sfmdm_id__c",
    "bobc_latitude",
    "bobc_longitude",
    "sfmaps_latitude__c",
    "sfmaps_longitude__c",
    "bobc_accountproduct_dict",
]


def curl_text(
    url: str,
    *,
    payload: dict | None = None,
    headers: list[str] | None = None,
    cookie_jar: str | None = None,
    timeout_seconds: int = 60,
) -> str:
    curl = shutil.which("curl.exe") or shutil.which("curl")
    if not curl:
        raise RuntimeError(
            "curl.exe is required to fetch public locator data with TLS verification."
        )
    command = [
        curl,
        "--fail",
        "--silent",
        "--show-error",
        "--location",
        "--max-time",
        str(timeout_seconds),
        "--user-agent",
        locator.USER_AGENT,
    ]
    if cookie_jar:
        command.extend(["--cookie", cookie_jar, "--cookie-jar", cookie_jar])
    for header in headers or []:
        command.extend(["--header", header])
    if payload is not None:
        command.extend(
            ["--header", "Content-Type: application/json", "--data-binary", json.dumps(payload)]
        )
    command.append(url)
    try:
        result = subprocess.run(
            command,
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


def json_request(url: str, **kwargs: object) -> dict | list:
    text = curl_text(url, **kwargs)
    try:
        value = json.loads(text)
    except json.JSONDecodeError as error:
        raise ValueError(f"Locator returned invalid JSON: {error}") from error
    if not isinstance(value, (dict, list)):
        raise ValueError("Locator response was not a JSON object or array.")
    return value


def read_csv_rows(path: Path) -> list[dict]:
    with path.open(newline="", encoding="utf-8-sig") as file:
        return list(csv.DictReader(file))


def unique_seed_rows(rows: list[dict]) -> list[dict]:
    seeds: dict[tuple[str, str], dict] = {}
    for row in rows:
        if not row.get("Latitude") or not row.get("Longitude"):
            continue
        key = (
            str(row.get("Country") or ""),
            intelligence.normalized_key(row.get("ZIP/Postal Code")),
        )
        if not key[1]:
            key = (
                str(row.get("Country") or ""),
                f"{row['Latitude']},{row['Longitude']}",
            )
        seeds.setdefault(key, row)
    return list(seeds.values())


def number_or_none(value: object) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def split_postal_address(value: object) -> tuple[str, str, str, str, str]:
    # Bobcat's feed sometimes has a typo like "Bellefontaine,, OH". Collapse a
    # literal ",," only. ", ," (with a space) is a deliberate empty field.
    text = re.sub(r",{2,}", ",", str(value or ""))
    parts = [part.strip() for part in text.split(",")]
    while parts and not parts[-1]:
        parts.pop()
    if len(parts) < 4:
        raise ValueError(f"Unrecognized dealer address format: {value!r}")
    country = locator.normalize_country(parts[-1])
    postal_code = parts[-2]
    if len(parts) == 4:
        street, city, region = parts[0], parts[1], ""
    else:
        region = parts[-3]
        city = parts[-4]
        street = ", ".join(part for part in parts[:-4] if part)
    if not street or not city or not postal_code or not country:
        raise ValueError(f"Unrecognized dealer address format: {value!r}")
    return street, city, region, postal_code, country


def bobcat_record(raw: dict) -> dict | None:
    address = str(raw.get("bobc_address") or "")
    street, city, region, postal_code, country = split_postal_address(address)
    if country not in COUNTRY_CODES:
        return None
    products = raw.get("bobc_accountproduct_dict") or []
    if isinstance(products, str):
        products = [products]
    return {
        "Manufacturer": "Bobcat",
        "Dealer Name": str(raw.get("sfmailing_label__c") or "").strip(),
        "Address": street,
        "City": city,
        "County": "",
        "State/Province": core_collector.normalized_region(region, country),
        "Country": country,
        "ZIP/Postal Code": postal_code,
        "Latitude": number_or_none(
            raw.get("bobc_latitude") or raw.get("sfmaps_latitude__c")
        ),
        "Longitude": number_or_none(
            raw.get("bobc_longitude") or raw.get("sfmaps_longitude__c")
        ),
        "Products": "; ".join(sorted({str(item).strip() for item in products if item})),
        "Source Dealer ID": str(raw.get("sfmdm_id__c") or "").strip(),
        "Phone": str(raw.get("sfphone") or "").strip(),
        "Website": str(raw.get("sfwebsite") or "").strip(),
        "Source URL": BOBCAT_PAGE,
        "Search Seed": "Official locator index",
        "Search Radius Miles": "",
    }


def _bobcat_session() -> tuple[str, str]:
    """Return a fresh (search token, organization id) from the public locator page."""
    page = curl_text(BOBCAT_PAGE)
    org_match = re.search(r'orgId:"([^"]+)"', page)
    token_uri_match = re.search(r'tokenUri:"([^"]+)"', page)
    if not org_match or not token_uri_match:
        raise ValueError("Bobcat locator page did not expose its search configuration.")
    token_uri = token_uri_match.group(1).replace(r"\u002F", "/")
    token_payload = json_request(token_uri)
    if not isinstance(token_payload, dict) or not token_payload.get("token"):
        raise ValueError("Bobcat token endpoint did not return a search token.")
    return str(token_payload["token"]), org_match.group(1)


def bobcat_rows(delay_seconds: float) -> tuple[list[dict], list[dict]]:
    records: dict[tuple[str, str], dict] = {}
    failures: list[dict] = []
    # The index has no fixed sort order, so one pass can return some dealers twice
    # and skip others. Page through it again until a pass adds nothing new.
    # Each pass gets a fresh token because the token is short-lived.
    for pass_number in range(1, BOBCAT_MAX_PASSES + 1):
        before = len(records)
        token, org_id = _bobcat_session()
        _bobcat_pass(token, org_id, delay_seconds, records, failures)
        added = len(records) - before
        print(f"Bobcat pass {pass_number}: {added} new locations, {len(records)} total")
        if pass_number > 1 and added == 0:
            break
        time.sleep(delay_seconds)
    unique_failures = list({(f["search_seed"], f["error"]): f for f in failures}.values())
    return list(records.values()), unique_failures


def _bobcat_pass(token: str, org_id: str, delay_seconds: float,
                 records: dict[tuple[str, str], dict], failures: list[dict]) -> None:
    offset = 0
    total_count: int | None = None
    while total_count is None or offset < total_count:
        request = {
            "q": "",
            "firstResult": offset,
            "numberOfResults": 15,
            "searchHub": "dealerLocator",
            "fieldsToInclude": BOBCAT_FIELDS,
        }
        response = json_request(
            BOBCAT_SEARCH_URL,
            payload=request,
            headers=[
                f"Authorization: Bearer {token}",
                f"organizationId: {org_id}",
            ],
        )
        if not isinstance(response, dict) or not isinstance(
            response.get("results"), list
        ):
            raise ValueError("Bobcat search response did not contain results.")
        if total_count is None:
            total_count = int(response.get("totalCount") or 0)
            if total_count == 0:
                raise ValueError("Bobcat locator index returned zero results.")
        results = response["results"]
        if not results and offset < total_count:
            raise ValueError(
                f"Bobcat pagination stopped at {offset} of {total_count} results."
            )
        for result in results:
            raw = result.get("raw") or {}
            try:
                row = bobcat_record(raw)
            except ValueError as error:
                failures.append(
                    {
                        "manufacturer": "Bobcat",
                        "stage": "record_normalization",
                        "search_seed": str(raw.get("sfmailing_label__c") or ""),
                        "error": str(error),
                    }
                )
                continue
            if not row or not row["Dealer Name"]:
                continue
            key = (
                row["Source Dealer ID"],
                intelligence.normalized_key(row["Address"]),
            )
            records.setdefault(key, row)
        offset += len(results)
        if offset < total_count:
            time.sleep(delay_seconds)
        if offset % 300 == 0 or offset >= total_count:
            print(f"Bobcat locator records fetched: {offset}/{total_count}")


def address_components(seed: dict) -> dict:
    country = str(seed.get("Country") or "")
    state = str(seed.get("State/Province") or "").strip()
    state_code = STATE_CODES.get(state.casefold(), state)
    return {
        "locality": str(seed.get("City") or ""),
        "administrative_area_level_2": str(seed.get("County") or ""),
        "administrative_area_level_1": state_code,
        "country": COUNTRY_CODES.get(country, ""),
        "postal_code": str(seed.get("ZIP/Postal Code") or ""),
    }


def agco_record(
    source: dict,
    manufacturer: str,
    seed: dict,
    locator_url: str,
    search_radius_miles: int,
) -> dict:
    address = source.get("address") or {}
    country = locator.normalize_country(
        address.get("country_code") or address.get("country")
    )
    return {
        "Manufacturer": manufacturer,
        "Dealer Name": str(source.get("dealer_name") or "").strip(),
        "Address": str(address.get("street") or "").strip(),
        "City": str(address.get("city") or "").strip(),
        "County": str(address.get("county") or "").strip(),
        "State/Province": core_collector.normalized_region(
            address.get("state") or address.get("state_code") or "", country
        ),
        "Country": country,
        "ZIP/Postal Code": str(address.get("postal_code") or "").strip(),
        "Latitude": number_or_none(address.get("latitude")),
        "Longitude": number_or_none(address.get("longitude")),
        "Products": str(source.get("product_offerings") or manufacturer),
        "Source Dealer ID": str(source.get("dealer_code") or "").strip(),
        "Phone": str((source.get("phone") or {}).get("main") or ""),
        "Website": str(source.get("website") or "").strip(),
        "Source URL": locator_url,
        "Search Seed": (
            f"{seed.get('Country', '')} {seed.get('ZIP/Postal Code', '')}".strip()
        ),
        "Search Radius Miles": search_radius_miles,
    }


def collect_agco(
    seeds: list[dict], delay_seconds: float
) -> tuple[dict[str, list[dict]], list[dict]]:
    results: dict[str, dict[tuple[str, str, str], dict]] = {
        name: {} for name in AGCO_SOURCES
    }
    failures: list[dict] = []
    requests_made = 0
    for manufacturer, config in AGCO_SOURCES.items():
        for index, seed in enumerate(seeds, start=1):
            payload = {
                "brand": config["brand"],
                "region": "NA",
                "radius": config["radius"],
                "distance_unit": "mi",
                "geocode": {
                    "latitude": number_or_none(seed["Latitude"]),
                    "longitude": number_or_none(seed["Longitude"]),
                },
                "address_components": address_components(seed),
            }
            if requests_made:
                time.sleep(delay_seconds)
            requests_made += 1
            seed_name = (
                f"{seed.get('Country', '')} {seed.get('ZIP/Postal Code', '')}".strip()
            )
            try:
                response = json_request(
                    AGCO_API_URL,
                    payload=payload,
                    headers=[f"Referer: {config['locator']}"],
                )
                if not isinstance(response, list):
                    raise ValueError("AGCO locator response was not a result list.")
                for source in response:
                    row = agco_record(
                        source,
                        manufacturer,
                        seed,
                        str(config["locator"]),
                        int(config["radius"]),
                    )
                    if (
                        row["Country"] not in COUNTRY_CODES
                        or not row["Dealer Name"]
                        or not row["Address"]
                    ):
                        continue
                    key = (
                        row["Source Dealer ID"],
                        intelligence.normalized_key(row["Address"]),
                        intelligence.normalized_key(row["ZIP/Postal Code"]),
                    )
                    results[manufacturer].setdefault(key, row)
            except (RuntimeError, ValueError) as error:
                failures.append(
                    {
                        "manufacturer": manufacturer,
                        "stage": "locator_search",
                        "search_seed": seed_name,
                        "error": str(error),
                    }
                )
            if index % 50 == 0 or index == len(seeds):
                print(f"{manufacturer} searches completed: {index}/{len(seeds)}")
    return {name: list(rows.values()) for name, rows in results.items()}, failures


def jcb_context(cookie_jar: str) -> tuple[str, str, str]:
    page = curl_text(JCB_PAGE, cookie_jar=cookie_jar)
    csrf_match = re.search(
        r'<meta[^>]+name=["\']csrf-token["\'][^>]+content=["\']([^"\']+)',
        page,
        re.IGNORECASE,
    ) or re.search(
        r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+name=["\']csrf-token',
        page,
        re.IGNORECASE,
    )
    key_match = re.search(
        r"maps\.googleapis\.com/maps/api/js\?key=([^&\" ]+)", page
    )
    if not csrf_match or not key_match:
        raise ValueError(
            "JCB locator page did not expose its CSRF token or Places API configuration."
        )
    token = csrf_match.group(1)
    google_key = key_match.group(1)
    return page, token, google_key


def jcb_prediction(
    seed: dict, google_key: str
) -> dict:
    country_code = COUNTRY_CODES.get(str(seed.get("Country") or ""))
    if not country_code:
        raise ValueError(f"Unsupported country for JCB search: {seed.get('Country')}")
    query = urlencode(
        {
            "input": seed.get("ZIP/Postal Code", ""),
            "components": f"country:{country_code.lower()}",
            "key": google_key,
        }
    )
    response = json_request(f"{GOOGLE_AUTOCOMPLETE_URL}?{query}")
    if not isinstance(response, dict):
        raise ValueError("Google Places autocomplete response was not an object.")
    predictions = response.get("predictions")
    if response.get("status") != "OK" or not predictions:
        raise ValueError(
            f"Google Places returned {response.get('status') or 'no status'} "
            f"for the search seed."
        )
    return predictions[0]


def jcb_record(source: dict, seed: dict) -> dict | None:
    address = str(source.get("address") or "")
    try:
        street, city, region, postal_code, country = split_postal_address(address)
    except ValueError:
        return None
    if country not in COUNTRY_CODES:
        return None
    point = source.get("latlng") or {}
    return {
        "Manufacturer": "JCB",
        "Dealer Name": str(source.get("name") or "").strip(),
        "Address": street,
        "City": city,
        "County": "",
        "State/Province": core_collector.normalized_region(region, country),
        "Country": country,
        "ZIP/Postal Code": postal_code,
        "Latitude": number_or_none(point.get("lat")),
        "Longitude": number_or_none(point.get("lng")),
        "Products": "JCB dealer locator",
        "Source Dealer ID": str(source.get("id") or "").strip(),
        "Phone": str(source.get("phone") or "").strip(),
        "Website": "",
        "Source URL": JCB_PAGE,
        "Search Seed": (
            f"{seed.get('Country', '')} {seed.get('ZIP/Postal Code', '')}".strip()
        ),
        "Search Radius Miles": 10000,
    }


def collect_jcb(
    seeds: list[dict],
    delay_seconds: float,
) -> tuple[list[dict], list[dict], list[dict]]:
    results: dict[tuple[str, str], dict] = {}
    failures: list[dict] = []
    seed_status: list[dict] = []
    with tempfile.TemporaryDirectory(prefix="jcb_locator_") as temp_dir:
        cookie_jar = str(Path(temp_dir) / "jcb_cookies.txt")
        page, csrf_token, google_key = jcb_context(cookie_jar)
        seed_headers = [
            f"Referer: {JCB_PAGE}",
            "Origin: https://www.jcb.com",
        ]
        requests_made = 0
        for index, seed in enumerate(seeds, start=1):
            seed_name = (
                f"{seed.get('Country', '')} {seed.get('ZIP/Postal Code', '')}".strip()
            )
            try:
                if requests_made:
                    time.sleep(delay_seconds)
                prediction = jcb_prediction(seed, google_key)
                requests_made += 1
                if requests_made:
                    time.sleep(delay_seconds)
                payload = {
                    "country": seed["Country"],
                    "dealerType": "all",
                    "maxCount": 20,
                    "maxDistance": 10000,
                    "language": "en-US",
                    "searchTerm": prediction,
                }
                response = json_request(
                    JCB_SEARCH_URL,
                    payload=payload,
                    headers=seed_headers + [f"X-CSRF-TOKEN: {csrf_token}"],
                    cookie_jar=cookie_jar,
                    timeout_seconds=60,
                )
                requests_made += 1
                if not isinstance(response, dict) or not isinstance(
                    response.get("results"), list
                ):
                    raise ValueError("JCB locator response did not contain results.")
                for source in response["results"]:
                    row = jcb_record(source, seed)
                    if not row or not row["Dealer Name"]:
                        continue
                    key = (
                        row["Source Dealer ID"],
                        intelligence.normalized_key(row["Address"]),
                    )
                    results.setdefault(key, row)
                seed_status.append(
                    {
                        "manufacturer": "JCB",
                        "country": seed["Country"],
                        "postal_code": seed.get("ZIP/Postal Code", ""),
                        "status": "success",
                        "result_count": len(response["results"]),
                    }
                )
            except (RuntimeError, ValueError) as error:
                failures.append(
                    {
                        "manufacturer": "JCB",
                        "stage": "locator_search",
                        "search_seed": seed_name,
                        "error": str(error),
                    }
                )
                seed_status.append(
                    {
                        "manufacturer": "JCB",
                        "country": seed.get("Country", ""),
                        "postal_code": seed.get("ZIP/Postal Code", ""),
                        "status": "failed",
                        "result_count": 0,
                    }
                )
            if index % 25 == 0 or index == len(seeds):
                print(f"JCB searches completed: {index}/{len(seeds)}")
    return list(results.values()), seed_status, failures


def main_rows(workbook_path: Path) -> list[dict]:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    if "All Dealers" not in workbook.sheetnames:
        raise ValueError(f"{workbook_path} is missing the All Dealers sheet.")
    sheet = workbook["All Dealers"]
    values = sheet.iter_rows(values_only=True)
    headers = next(values)
    rows = []
    for values_row in values:
        record = dict(zip(headers, values_row))
        rows.append(
            {
                "Manufacturer": record.get("Manufacturer") or "",
                "Dealer Name": record.get("Dealer Name") or "",
                "Address": record.get("Address") or "",
                "City": record.get("City") or "",
                "County": record.get("County") or "",
                "State/Province": record.get("State/Province") or "",
                "Country": record.get("Country") or "",
                "ZIP/Postal Code": record.get("ZIP/Postal Code") or "",
                "Latitude": number_or_none(record.get("Latitude")),
                "Longitude": number_or_none(record.get("Longitude")),
                "Products": record.get("Products") or "",
                "Source Dealer ID": "",
                "Phone": "",
                "Website": "",
                "Source URL": "",
                "Search Seed": "",
                "Search Radius Miles": "",
            }
        )
    workbook.close()
    return rows


def overlap_rows(existing: list[dict], additions: list[dict]) -> list[dict]:
    all_rows = existing + additions
    existing_count = len(existing)
    cell_size = 0.04
    bins: dict[tuple[str, int, int], list[int]] = defaultdict(list)
    address_index: dict[tuple[str, str, str], list[int]] = defaultdict(list)
    for index, row in enumerate(all_rows):
        address_key = (
            intelligence.normalized_key(row.get("Country")),
            intelligence.normalized_key(row.get("City")),
            intelligence.normalized_key(row.get("Address")),
        )
        if address_key[2]:
            address_index[address_key].append(index)
        lat = number_or_none(row.get("Latitude"))
        lon = number_or_none(row.get("Longitude"))
        if lat is not None and lon is not None:
            cell = (
                address_key[0],
                math.floor(lat / cell_size),
                math.floor(lon / cell_size),
            )
            bins[cell].append(index)

    compared: set[tuple[int, int]] = set()
    output = []
    for first_index in range(existing_count, len(all_rows)):
        first = all_rows[first_index]
        country_key = intelligence.normalized_key(first.get("Country"))
        candidates = set(
            address_index.get(
                (
                    country_key,
                    intelligence.normalized_key(first.get("City")),
                    intelligence.normalized_key(first.get("Address")),
                ),
                [],
            )
        )
        lat = number_or_none(first.get("Latitude"))
        lon = number_or_none(first.get("Longitude"))
        if lat is not None and lon is not None:
            lat_cell = math.floor(lat / cell_size)
            lon_cell = math.floor(lon / cell_size)
            for lat_offset in range(-2, 3):
                for lon_offset in range(-2, 3):
                    candidates.update(
                        bins.get(
                            (
                                country_key,
                                lat_cell + lat_offset,
                                lon_cell + lon_offset,
                            ),
                            [],
                        )
                    )
        for second_index in candidates:
            if second_index == first_index:
                continue
            pair = tuple(sorted((first_index, second_index)))
            if pair in compared:
                continue
            compared.add(pair)
            second = all_rows[second_index]
            first_manufacturer = str(first.get("Manufacturer") or "")
            second_manufacturer = str(second.get("Manufacturer") or "")
            if not first_manufacturer or not second_manufacturer:
                continue
            if first_manufacturer == second_manufacturer:
                continue
            match, distance = locator.match_type(first, second)
            if match is None:
                continue
            ordered = sorted(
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
            manufacturer_a, row_a = ordered[0]
            manufacturer_b, row_b = ordered[1]
            interpretation = (
                "Address text matches, but the coordinates are over 5 km apart; "
                "verify the source records before interpreting this as co-location."
                if match == "address_match_with_coordinate_conflict"
                else "Locator co-location or nearby candidate only; it does not prove "
                "common ownership or that the manufacturers are sold at the same branch."
            )
            output.append(
                {
                    "Manufacturer A": manufacturer_a,
                    "Dealer A": row_a.get("Dealer Name", ""),
                    "Manufacturer B": manufacturer_b,
                    "Dealer B": row_b.get("Dealer Name", ""),
                    "Match Type": match,
                    "Distance Meters": round(distance, 1) if distance is not None else "",
                    "Country": row_a.get("Country", ""),
                    "City A": row_a.get("City", ""),
                    "City B": row_b.get("City", ""),
                    "Address A": row_a.get("Address", ""),
                    "Address B": row_b.get("Address", ""),
                    "Source A": row_a.get("Source URL", ""),
                    "Source B": row_b.get("Source URL", ""),
                    "Interpretation": interpretation,
                }
            )
    return output


def dedupe_location_rows(rows: list[dict]) -> list[dict]:
    unique: dict[tuple[str, str, str, str, str], dict] = {}
    for row in rows:
        key = (
            str(row.get("Manufacturer") or ""),
            intelligence.normalized_key(row.get("Country")),
            intelligence.normalized_key(row.get("City")),
            intelligence.normalized_key(row.get("Address")),
            intelligence.normalized_key(row.get("ZIP/Postal Code")),
        )
        current = unique.get(key)
        if current is None:
            unique[key] = row.copy()
            continue
        products = {
            product.strip()
            for value in (current.get("Products"), row.get("Products"))
            if value
            for product in str(value).split(";")
            if product.strip()
        }
        current["Products"] = "; ".join(sorted(products))
    return list(unique.values())


def write_csv(path: Path, rows: list[dict], columns: list[str]) -> None:
    with path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def save_master_workbook(
    workbook_path: Path,
    additions: dict[str, list[dict]],
    overlaps: list[dict],
    summary: list[dict],
    failures: list[dict],
) -> Path:
    backup_dir = ROOT / "archive" / "previous_workbooks"
    # The folder is not in Git, so a fresh clone has to create it.
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = backup_dir / f"{workbook_path.stem}_before_bobcat_{stamp}.xlsx"
    temp_path = workbook_path.with_name(f".{workbook_path.stem}_updated.tmp.xlsx")
    if backup_path.exists():
        raise FileExistsError(f"Refusing to overwrite backup {backup_path}.")
    if temp_path.exists():
        raise FileExistsError(f"Refusing to overwrite temporary file {temp_path}.")
    workbook = load_workbook(workbook_path)
    if "All Dealers" not in workbook.sheetnames:
        raise ValueError("Master workbook is missing the All Dealers sheet.")
    all_sheet = workbook["All Dealers"]
    headers = [cell.value for cell in all_sheet[1]]
    # Extra trailing columns (Other Manufacturers, Match Basis) are allowed.
    if headers[: len(MAIN_COLUMNS)] != MAIN_COLUMNS:
        raise ValueError(f"Unexpected All Dealers columns: {headers}")
    original_rows = all_sheet.max_row
    expected_names = {name: name for name in additions}
    for manufacturer, sheet_name in expected_names.items():
        if sheet_name in workbook.sheetnames:
            raise ValueError(f"Destination sheet already exists: {sheet_name}")
        source_rows = additions[manufacturer]
        ws = workbook.create_sheet(sheet_name)
        for column, header in enumerate(DEALER_COLUMNS, start=1):
            ws.cell(row=1, column=column, value=header)
        for row_index, record in enumerate(source_rows, start=2):
            for column, header in enumerate(DEALER_COLUMNS, start=1):
                ws.cell(
                    row=row_index,
                    column=column,
                    value=record.get(header) if record.get(header) != "" else None,
                )
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(DEALER_COLUMNS))}{ws.max_row}"
    for manufacturer, rows in additions.items():
        for record in rows:
            all_sheet.append(
                [
                    record.get(header) if record.get(header) != "" else None
                    for header in MAIN_COLUMNS
                ]
            )
    all_sheet.auto_filter.ref = (
        f"A1:{get_column_letter(len(headers))}{all_sheet.max_row}"
    )
    overlap_sheet_name = "Locator Overlap"
    if overlap_sheet_name in workbook.sheetnames:
        overlap_sheet = workbook[overlap_sheet_name]
        existing_pairs = set()
        for row in overlap_sheet.iter_rows(min_row=2, values_only=True):
            existing_pairs.add(
                (
                    row[0],
                    row[1],
                    row[2],
                    row[3],
                    row[4],
                    row[9],
                    row[10],
                )
            )
        for record in overlaps:
            key = (
                record["Manufacturer A"],
                record["Dealer A"],
                record["Manufacturer B"],
                record["Dealer B"],
                record["Match Type"],
                record["Address A"],
                record["Address B"],
            )
            if key not in existing_pairs:
                overlap_sheet.append([record.get(col) for col in OVERLAP_COLUMNS])
                existing_pairs.add(key)
    else:
        overlap_sheet = workbook.create_sheet(overlap_sheet_name)
        overlap_sheet.append(OVERLAP_COLUMNS)
        for record in overlaps:
            overlap_sheet.append([record.get(col) for col in OVERLAP_COLUMNS])
    for title, columns, rows in (
        ("Additional Manufacturer Summary", ["Metric", "Value", "Interpretation"], summary),
        (
            "Additional Manufacturer Issues",
            ["manufacturer", "stage", "search_seed", "error"],
            failures,
        ),
    ):
        # Replace the sheet from an earlier run instead of adding "...1" copies.
        if title in workbook.sheetnames:
            workbook.remove(workbook[title])
        ws = workbook.create_sheet(title)
        ws.append(columns)
        for row in rows:
            ws.append([row.get(column) for column in columns])
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = (
            f"A1:{get_column_letter(len(columns))}{ws.max_row}"
        )
    workbook.save(temp_path)
    workbook.close()
    check = load_workbook(temp_path, read_only=True, data_only=True)
    if check["All Dealers"].max_row != original_rows + sum(
        len(rows) for rows in additions.values()
    ):
        raise ValueError("All Dealers row count did not validate after update.")
    for title, manufacturer in expected_names.items():
        if check[manufacturer].max_row != len(additions[title]) + 1:
            raise ValueError(f"{manufacturer} sheet row count did not validate.")
    check.close()
    shutil.copy2(workbook_path, backup_path)
    os.replace(temp_path, workbook_path)
    return backup_path


def run_collection(
    output_dir: Path,
    master_path: Path,
    delay_seconds: float,
    include_agco_jcb: bool = False,
) -> None:
    if output_dir.exists():
        raise FileExistsError(
            f"Output directory already exists; choose a fresh path: {output_dir}"
        )
    if not master_path.exists():
        raise FileNotFoundError(master_path)
    # Fail before any web requests if the brand is already in the workbook.
    check_names = ["Bobcat"]
    if include_agco_jcb:
        check_names += ["Fendt (AGCO)", "Massey Ferguson (AGCO)", "JCB"]
    existing_workbook = load_workbook(master_path, read_only=True)
    present = [n for n in check_names if n in existing_workbook.sheetnames]
    existing_workbook.close()
    if present:
        raise ValueError(
            "Already in the workbook (sheet exists): "
            + ", ".join(present)
            + ". Remove the sheet and its All Dealers rows first to re-collect."
        )
    if include_agco_jcb and not SEED_FILE.exists():
        raise FileNotFoundError(SEED_FILE)
    output_dir.mkdir(parents=True)
    seeds = []
    if include_agco_jcb:
        seeds = unique_seed_rows(read_csv_rows(SEED_FILE))
        print(f"Distinct located Linde postal seeds: {len(seeds)}")

    bobcat, bobcat_failures = bobcat_rows(delay_seconds)
    additions = {"Bobcat": dedupe_location_rows(bobcat)}
    agco_failures, jcb_failures, jcb_status = [], [], []
    if include_agco_jcb:
        agco, agco_failures = collect_agco(seeds, delay_seconds)
        jcb, jcb_status, jcb_failures = collect_jcb(seeds, delay_seconds)
        additions["Fendt (AGCO)"] = dedupe_location_rows(agco["Fendt (AGCO)"])
        additions["Massey Ferguson (AGCO)"] = dedupe_location_rows(
            agco["Massey Ferguson (AGCO)"]
        )
        additions["JCB"] = dedupe_location_rows(jcb)
    existing = main_rows(master_path)
    new_rows = [row for rows in additions.values() for row in rows]
    overlaps = overlap_rows(existing, new_rows)
    failures = bobcat_failures + agco_failures + jcb_failures
    summary = [
        {
            "Metric": f"{manufacturer} dealer locations",
            "Value": len(rows),
            "Interpretation": (
                "Official locator results; AGCO brands and JCB are searched around "
                "located Linde postal-code seeds, so coverage is not a full network census."
                if manufacturer != "Bobcat"
                else "All records returned by Bobcat's public dealer locator index, "
                "filtered to the United States, Canada, and Mexico."
            ),
        }
        for manufacturer, rows in additions.items()
    ]
    summary.extend(
        [
            {
                "Metric": "Distinct Linde postal-code seeds",
                "Value": len(seeds),
                "Interpretation": "Seeds with source coordinates used for local AGCO and JCB discovery.",
            },
            {
                "Metric": "Observed overlap candidates",
                "Value": len(overlaps),
                "Interpretation": "Exact-address or up-to-5-km candidates; not proof of shared ownership or co-selling.",
            },
            {
                "Metric": "Failed locator requests",
                "Value": len(failures),
                "Interpretation": "See Additional Manufacturer Issues for search seed and response details.",
            },
        ]
    )
    output_dir.mkdir(parents=True, exist_ok=True)
    for manufacturer, rows in additions.items():
        safe_name = (
            manufacturer.lower()
            .replace(" ", "_")
            .replace("(", "")
            .replace(")", "")
        )
        write_csv(output_dir / f"{safe_name}.csv", rows, DEALER_COLUMNS)
    write_csv(output_dir / "locator_overlap.csv", overlaps, OVERLAP_COLUMNS)
    write_csv(
        output_dir / "jcb_search_status.csv",
        jcb_status,
        ["manufacturer", "country", "postal_code", "status", "result_count"],
    )
    write_csv(
        output_dir / "collection_summary.csv",
        summary,
        ["Metric", "Value", "Interpretation"],
    )
    write_csv(
        output_dir / "collection_issues.csv",
        failures,
        ["manufacturer", "stage", "search_seed", "error"],
    )
    backup = save_master_workbook(
        master_path, additions, overlaps, summary, failures
    )
    print(
        json.dumps(
            {
                "output_dir": str(output_dir.resolve()),
                "master_workbook": str(master_path.resolve()),
                "backup": str(backup.resolve()),
                "seed_count": len(seeds),
                "locations": {
                    manufacturer: len(rows)
                    for manufacturer, rows in additions.items()
                },
                "overlap_candidates": len(overlaps),
                "failures": len(failures),
            },
            indent=2,
        )
    )


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output-dir", type=Path, default=OUTPUT_DIR)
    parser.add_argument("--master-workbook", type=Path, default=MASTER_WORKBOOK)
    parser.add_argument("--delay-seconds", type=float, default=0.35)
    parser.add_argument(
        "--include-agco-jcb",
        action="store_true",
        help="Also collect Fendt, Massey Ferguson and JCB (removed from the current deliverables).",
    )
    args = parser.parse_args()
    if args.delay_seconds < 0.25:
        parser.error("--delay-seconds must be at least 0.25 seconds.")
    run_collection(
        args.output_dir,
        args.master_workbook,
        args.delay_seconds,
        args.include_agco_jcb,
    )


if __name__ == "__main__":
    main()
