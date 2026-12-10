"""Collect North American dealer locations for ground-maintenance manufacturers.

Brands: Kioti, TYM, LS Tractor, Toro, Bad Boy, Polaris, Ariens, Gravely.

Every source is the manufacturer's own public dealer locator. Most locators only
return the N nearest dealers (or dealers within a fixed radius) around a search
point, so they are collected with an adaptive sweep: a coarse grid over the US,
Canada and Mexico is searched, and any cell whose search hit the result cap
before covering the whole cell is split into four smaller cells. Cells are only
searched where the existing workbook already has a dealer location of some
manufacturer (a proxy for populated or farmed land), which avoids searching
oceans and empty tundra. Results are geographic-search collections, not a
guaranteed census.

Usage:
    python collect_ground_maintenance.py                      # collect all + update workbook
    python collect_ground_maintenance.py --brands Kioti TYM   # collect a subset (CSVs only)
    python collect_ground_maintenance.py --skip-workbook
    python collect_ground_maintenance.py --workbook-only      # update workbook from saved CSVs
"""

from __future__ import annotations

import argparse
import json
import math
import re
import shutil
import subprocess
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from html import unescape
from pathlib import Path
from urllib.parse import urlencode

import collect_dealer_locations as core
from collect_linde_toro_locations import parse_toro_page
from collect_na_ce_locations import (
    MAIN_COLUMNS,
    deduplicate,
    geocode_missing_rows,
    load_existing_rows,
    make_row,
    save_workbook,
    write_csv,
)
from collect_yanmar_case import check_not_locked, read_csv_rows

ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "Dealer_Locations_core_oems_NA_expanded.xlsx"
OUTPUT_DIR = ROOT / "ground_maintenance_output"
LOG_FILE = OUTPUT_DIR / "collection_log.txt"
META_FILE = OUTPUT_DIR / "collection_meta.json"
NOTES_SHEET = "Ground Maint Collection Notes"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
REQUEST_DELAY = 0.35
NA_COUNTRIES = {"United States", "Canada", "Mexico"}

KIOTI_PAGE = "https://www.kioti.com/dealers"
KIOTI_URL = "https://www.kioti.com/fetch/dealer-cards"
KIOTI_UID = "eeefa511-840f-4653-bee4-0fa4d7133373"
TYM_PAGE = "https://findatymdealer.com/"
TYM_URL = "https://www.tym.world/api/dealers"
TYM_OFFICIAL_PAGE = "https://www.tym.world/en-us/find-a-dealer"
LS_PAGE = "https://lstractorusa.com/dealers/"
LS_URL = "https://lstractorusa.com/wp-admin/admin-ajax.php"
TORO_PAGE = "https://www.toro.com/en/locator"
BADBOY_PAGE = "https://badboycountry.com/locate"
BADBOY_URL = "https://badboycountry.com/locate/search"
POLARIS_PAGE = "https://www.polaris.com/en-us/dealer-locator/"
POLARIS_URL = "https://etc.polaris.com/api/v1/dealers"
ARIENS_PAGE = "https://www.ariens.com/en-us/dealer-locator"
GRAVELY_PAGE = "https://www.gravely.com/en-us/dealer-locator"

# Search regions (lat_min, lat_max, lon_min, lon_max).
REGIONS = {
    "us48": (24.0, 50.0, -125.0, -66.0),
    "alaska": (51.0, 72.0, -170.0, -129.0),
    "hawaii": (18.0, 23.0, -161.0, -154.0),
    "canada": (42.0, 70.0, -141.0, -52.0),
    "mexico": (14.0, 33.0, -118.0, -86.0),
}
BASE_STEP = 4.0
MIN_STEP = 0.125

_log_lock = threading.Lock()


def log(message: str) -> None:
    line = f"{time.strftime('%H:%M:%S')} {message}"
    with _log_lock:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        with LOG_FILE.open("a", encoding="utf-8") as handle:
            handle.write(line + "\n")


# --------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------
def http(url: str, *, data: str | None = None, json_body: bool = False,
         timeout: int = 60, retries: int = 2) -> str:
    curl = shutil.which("curl.exe") or shutil.which("curl")
    if not curl:
        raise RuntimeError("curl is required.")
    command = [
        curl, "--fail", "--silent", "--show-error", "--location", "--compressed",
        "--max-time", str(timeout), "--user-agent", USER_AGENT,
    ]
    if data is not None:
        content_type = "application/json" if json_body else "application/x-www-form-urlencoded"
        command += ["--request", "POST", "--header", f"Content-Type: {content_type}",
                    "--data-raw", data]
    command.append(url)
    last_error = ""
    for attempt in range(retries + 1):
        try:
            result = subprocess.run(command, capture_output=True, timeout=timeout + 5,
                                    text=True, encoding="utf-8", errors="replace")
        except subprocess.TimeoutExpired:
            last_error = "timeout"
        else:
            if result.returncode == 0:
                return result.stdout
            last_error = result.stderr.strip() or f"curl exited {result.returncode}"
        time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"{url}: {last_error}")


def http_json(url: str, **kwargs) -> object:
    return json.loads(http(url, **kwargs))


# --------------------------------------------------------------------------
# Geometry and seed pool
# --------------------------------------------------------------------------
def haversine_miles(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dlat = p2 - p1
    dlon = math.radians(lon2 - lon1)
    a = math.sin(dlat / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlon / 2) ** 2
    return 3958.8 * 2 * math.asin(min(1.0, math.sqrt(a)))


class SeedPool:
    """Existing workbook locations, used as a land proxy and as postal-code seeds."""

    def __init__(self, rows: list[dict]):
        self.points: list[tuple[float, float, str, str]] = []
        for row in rows:
            lat, lon = row.get("Latitude"), row.get("Longitude")
            try:
                lat, lon = float(lat), float(lon)
            except (TypeError, ValueError):
                continue
            country = str(row.get("Country") or "")
            if country not in NA_COUNTRIES:
                continue
            postal = str(row.get("ZIP/Postal Code") or "").strip().upper()
            if country == "United States":
                match = re.match(r"^(\d{5})", postal) or re.match(r"^(\d{4})$", postal)
                postal = match.group(1).zfill(5) if match else ""
            elif country == "Canada":
                compact = postal.replace(" ", "").replace("-", "")
                postal = (f"{compact[:3]} {compact[3:]}"
                          if re.fullmatch(r"[A-Z]\d[A-Z]\d[A-Z]\d", compact) else "")
            self.points.append((lat, lon, postal, country))
        self.grid: dict[tuple[int, int], list[int]] = {}
        for index, (lat, lon, _, _) in enumerate(self.points):
            self.grid.setdefault((math.floor(lat / MIN_STEP), math.floor(lon / MIN_STEP)),
                                 []).append(index)

    def in_cell(self, lat0: float, lon0: float, size: float) -> list[int]:
        found = []
        steps = max(1, round(size / MIN_STEP))
        base_lat, base_lon = math.floor(lat0 / MIN_STEP + 1e-9), math.floor(lon0 / MIN_STEP + 1e-9)
        for i in range(steps):
            for j in range(steps):
                found.extend(self.grid.get((base_lat + i, base_lon + j), ()))
        return found


# --------------------------------------------------------------------------
# Adaptive nearest-N sweep
# --------------------------------------------------------------------------
class Sweep:
    """Searches cells until every searched cell is fully inside a result circle.

    ``query(lat, lon, postal, country)`` returns ``(rows, raw_count)`` where rows
    are workbook rows (with coordinates where available) and raw_count is the
    number of records the locator returned before any filtering.
    """

    def __init__(self, brand: str, query, pool: SeedPool, *, cap: int | None,
                 radius_miles: float | None, needs_postal: bool,
                 countries: set[str], regions: tuple[str, ...]):
        self.brand = brand
        self.query = query
        self.pool = pool
        self.cap = cap
        self.radius = radius_miles
        self.needs_postal = needs_postal
        self.countries = countries
        self.regions = regions
        self.circles: list[tuple[float, float, float]] = []
        self.rows: list[dict] = []
        self.stats = {"calls": 0, "capped_calls": 0, "capped_not_subdivided": 0,
                      "errors": 0, "cells_skipped_already_covered": 0}
        self.issues: list[dict] = []

    def _covered(self, lat: float, lon: float, reach: float) -> bool:
        for c_lat, c_lon, radius in self.circles:
            if haversine_miles(lat, lon, c_lat, c_lon) + reach <= radius:
                return True
        return False

    def _cell_center(self, lat0, lon0, size, members):
        center_lat, center_lon = lat0 + size / 2, lon0 + size / 2
        if not self.needs_postal:
            country = ""
            if members:
                nearest = min(members, key=lambda i: haversine_miles(
                    center_lat, center_lon, *self.pool.points[i][:2]))
                country = self.pool.points[nearest][3]
            return center_lat, center_lon, "", country
        candidates = [i for i in members
                      if self.pool.points[i][2] and self.pool.points[i][3] in self.countries]
        if not candidates:
            return None
        nearest = min(candidates, key=lambda i: haversine_miles(
            center_lat, center_lon, *self.pool.points[i][:2]))
        lat, lon, postal, country = self.pool.points[nearest]
        return lat, lon, postal, country

    def _members(self, lat0, lon0, size):
        members = self.pool.in_cell(lat0, lon0, size)
        return [i for i in members if self.pool.points[i][3] in self.countries]

    def run(self) -> list[dict]:
        stack = []
        for region in self.regions:
            lat_min, lat_max, lon_min, lon_max = REGIONS[region]
            lat = lat_min
            while lat < lat_max:
                lon = lon_min
                while lon < lon_max:
                    stack.append((lat, lon, BASE_STEP))
                    lon += BASE_STEP
                lat += BASE_STEP
        seen_cells = set()
        while stack:
            lat0, lon0, size = stack.pop()
            key = (round(lat0, 4), round(lon0, 4), size)
            if key in seen_cells:
                continue
            seen_cells.add(key)
            members = self._members(lat0, lon0, size)
            if not members:
                continue
            corners = [(lat0, lon0), (lat0 + size, lon0), (lat0, lon0 + size),
                       (lat0 + size, lon0 + size)]
            center = self._cell_center(lat0, lon0, size, members)
            if center is None:
                continue
            c_lat, c_lon, postal, country = center
            reach = max(haversine_miles(c_lat, c_lon, a, b) for a, b in corners)
            if self._covered(c_lat, c_lon, reach):
                self.stats["cells_skipped_already_covered"] += 1
                continue
            time.sleep(REQUEST_DELAY)
            self.stats["calls"] += 1
            try:
                rows, raw_count = self.query(c_lat, c_lon, postal, country)
            except Exception as error:  # noqa: BLE001 - recorded, sweep continues
                self.stats["errors"] += 1
                self.issues.append({"manufacturer": self.brand, "stage": "locator_search",
                                    "search_seed": f"{c_lat:.4f},{c_lon:.4f} {postal}",
                                    "error": str(error)[:300]})
                continue
            self.rows.extend(rows)
            capped = self.cap is not None and raw_count >= self.cap
            if capped:
                self.stats["capped_calls"] += 1
                distances = [haversine_miles(c_lat, c_lon, r["Latitude"], r["Longitude"])
                             for r in rows
                             if r.get("Latitude") is not None and r.get("Longitude") is not None]
                covered_radius = max(distances) if distances else 0.0
                if self.radius is not None:
                    covered_radius = min(covered_radius, self.radius)
            elif self.radius is not None:
                covered_radius = self.radius
            else:
                # No known radius and fewer results than the cap: only the area out to
                # the farthest returned dealer is known to be complete.
                distances = [haversine_miles(c_lat, c_lon, r["Latitude"], r["Longitude"])
                             for r in rows
                             if r.get("Latitude") is not None and r.get("Longitude") is not None]
                covered_radius = max(distances, default=0.0)
            self.circles.append((c_lat, c_lon, covered_radius))
            if covered_radius >= reach:
                continue
            half = size / 2
            if half >= MIN_STEP:
                for d_lat in (0, half):
                    for d_lon in (0, half):
                        stack.append((lat0 + d_lat, lon0 + d_lon, half))
            else:
                self.stats["capped_not_subdivided"] += 1
            if self.stats["calls"] % 25 == 0:
                log(f"{self.brand}: {self.stats['calls']} calls, {len(self.rows)} raw rows, "
                    f"{len(stack)} cells queued")
        return self.rows


# --------------------------------------------------------------------------
# Brand parsers
# --------------------------------------------------------------------------
def na_only(rows: list[dict]) -> list[dict]:
    return [row for row in rows if row["Country"] in NA_COUNTRIES]


def label_list(values) -> str:
    return "; ".join(dict.fromkeys(v for v in values if v))


KIOTI_LINES = {
    "tractors": "Tractors",
    "zero-turn-mowers": "Zero Turn Mowers",
    "utility-vehicles": "Utility Vehicles",
    "compact-loaders": "Compact Loaders",
}


def kioti_query(lat, lon, postal, country):
    body = urlencode({"lat": f"{lat:.5f}", "long": f"{lon:.5f}", "uid": KIOTI_UID,
                      "postal_code": "", "range": "500"})
    page = http(KIOTI_URL, data=body)
    cards = re.split(r'<div\s+id="dealer_\d+_dealermap', page)[1:]
    rows = []
    for card in cards:
        def field(name):
            match = re.search(rf'"{name}"\s*:\s*"((?:[^"\\]|\\.)*)"', card)
            return unescape(match.group(1)).strip() if match else ""

        def number(name):
            match = re.search(rf'"{name}"\s*:\s*(-?\d+(?:\.\d+)?)', card)
            return float(match.group(1)) if match else None

        name = re.search(r'data-name="([^"]*)"', card)
        lines = re.search(r'data-available-lines="([^"]*)"', card)
        products = [KIOTI_LINES.get(v.strip(), v.strip().replace("-", " ").title())
                    for v in (lines.group(1).split(",") if lines else []) if v.strip()]
        rows.append(make_row(
            "Kioti", unescape(name.group(1)) if name else field("name"),
            field("streetAddress"), field("addressLocality"), field("addressRegion"),
            field("addressCountry"), field("postalCode"),
            number("latitude"), number("longitude"), products=label_list(products)))
    return na_only(rows), len(cards)


def ls_query(lat, lon, postal, country):
    url = LS_URL + "?" + urlencode({
        "action": "store_search", "lat": f"{lat:.5f}", "lng": f"{lon:.5f}",
        "max_results": "25", "search_radius": "500"})
    data = http_json(url)
    if not isinstance(data, list):
        data = []
    rows = []
    for item in data:
        address = ", ".join(p for p in (item.get("address"), item.get("address2")) if p)
        rows.append(make_row(
            "LS Tractor", unescape(item.get("store") or ""), address, item.get("city"),
            item.get("state"), item.get("country"), item.get("zip"),
            item.get("lat"), item.get("lng"),
            products=unescape(str(item.get("terms") or "")).replace(",", ";")))
    return na_only(rows), len(data)


BADBOY_FLAGS = (
    ("mower_dealer", "Mowers"),
    ("eseries_dealer", "E-Series Electric Mowers"),
    ("tractor_dealer", "Tractors"),
    ("implement_dealer", "Implements"),
    ("offroad_dealer", "Off-Road UTV"),
    ("construction_dealer", "Light Construction"),
    ("gastools_dealer", "Gas Tools"),
    ("accessories_dealer", "Accessories"),
)


def badboy_query(lat, lon, postal, country):
    body = urlencode({"latitude": f"{lat:.5f}", "longitude": f"{lon:.5f}",
                      "dealer_types": "[]"})
    data = http_json(BADBOY_URL, data=body)
    if not isinstance(data, list):
        data = []
    rows = []
    for item in data:
        address = ", ".join(p for p in (item.get("address_1"), item.get("address_2")) if p)
        products = [label for flag, label in BADBOY_FLAGS if str(item.get(flag)) == "1"]
        rows.append(make_row(
            "Bad Boy", item.get("name"), address, item.get("city"), item.get("state"),
            item.get("country"), item.get("postal_code"), item.get("latitude"),
            item.get("longitude"), products=label_list(products)))
    return na_only(rows), len(data)


POLARIS_LINES = {
    "rgr": "RANGER Utility Side-by-Side (UTV)",
    "grl": "GENERAL Side-by-Side (UTV)",
    "rzr": "RZR Side-by-Side",
    "xxp": "XPEDITION Side-by-Side",
    "atv": "Sportsman ATV",
    "ace": "ACE",
    "yth": "Youth Vehicles",
    "sno": "Snowmobiles",
    "tsl": "Timbersled",
    "ssl": "Slingshot",
    "pxd": "PRO XD Commercial",
    "gem": "GEM",
    "ind": "Indian Motorcycle",
    "vic": "Victory Motorcycles",
}


def polaris_query(lat, lon, postal, country):
    url = POLARIS_URL + "?" + urlencode({
        "lat": f"{lat:.5f}", "lon": f"{lon:.5f}", "recordCount": "200", "plc": "RGR",
        "distanceType": "mi", "distanceToLook": "300", "doesSales": "true"})
    data = http_json(url, timeout=90)
    if not isinstance(data, list):
        data = []
    rows = []
    for item in data:
        if item.get("isVirtualLocation"):
            continue
        address = ", ".join(p for p in (item.get("address1"), item.get("address2")) if p)
        lines = [POLARIS_LINES.get(str(code).lower(), str(code).upper())
                 for code in (item.get("productLine") or [])
                 if str(code).lower() not in {"bru"}]
        rows.append(make_row(
            "Polaris", item.get("businessName") or item.get("doingBusinessAs"), address,
            item.get("city"), item.get("region"), item.get("country"),
            item.get("postalCode"), item.get("latitude"), item.get("longitude"),
            products=label_list(lines)))
    return na_only(rows), len(data)


AG_PRODUCT_TYPES = {
    "LAWN": "Lawn Mowers",
    "SNOW": "Snow Blowers",
    "ELECTRIC": "Electric Lawn Equipment",
    "SERVICE": "Service",
    "SERVICEALL": "Service (All Brands)",
}


def ariens_family_query(site: str, brand: str):
    def query(lat, lon, postal, country):
        url = f"https://www.{site}.com/api/dealerlocator/finddealers?" + urlencode(
            {"searchQuery": postal, "type": "0", "lookingFor": "0"})
        data = http_json(url)
        if not isinstance(data, list):
            data = []
        rows = []
        for item in data:
            if item.get("nationalRetailer") or item.get("distributor") \
                    or item.get("dealerClass") in {"NRT", "DST"}:
                continue
            address = ", ".join(p for p in (item.get("address1"), item.get("address2")) if p)
            products = [AG_PRODUCT_TYPES.get(str(t).upper(), str(t).title())
                        for t in (item.get("productTypes") or [])]
            rows.append(make_row(
                brand, item.get("name"), address, item.get("locality"),
                item.get("administrativeAreaLevel1"), item.get("country"),
                item.get("postalCode"), item.get("latitude"), item.get("longitude"),
                products=label_list(products)))
        return na_only(rows), len(data)
    return query


TORO_PRODUCT_SEARCHES = (
    {"productType": "3", "categoryName": "Homeowner", "productTypeName": "Lawn Mowers"},
    {"productType": "267", "categoryName": "Contractor", "productTypeName": "Mowers"},
)
TORO_CAP = 30


def toro_query_for(product: dict):
    def query(lat, lon, postal, country):
        code = {"United States": "US", "Canada": "CA"}[country]
        base = {
            "countryCode": code, "postalCode": postal, "serviceType": "Buy",
            "resultType": "Dealer", **product, "aceHardwareDisplay": "false",
            "tractorSupplyDisplay": "false", "lowesDisplay": "false",
            "searchRadius": "500", "findBuy": "find-location",
            "selectedRetailer": "Authorized",
        }
        records, pages_seen, queue = [], set(), [1]
        while queue:
            page_number = queue.pop(0)
            if page_number in pages_seen:
                continue
            pages_seen.add(page_number)
            params = dict(base)
            if page_number > 1:
                params["page"] = str(page_number)
                time.sleep(REQUEST_DELAY)
            page_records, page_numbers = parse_toro_page(
                http(TORO_PAGE + "?" + urlencode(params)))
            records.extend(page_records)
            queue.extend(p for p in page_numbers if p not in pages_seen)
        rows = []
        for source in records:
            if str(source.get("DealerType") or "Authorized") != "Authorized":
                continue
            address = source.get("Address") or {}
            street = ", ".join(str(address.get(k) or "").strip()
                               for k in ("AddressLine1", "AddressLine2", "AddressLine3")
                               if str(address.get(k) or "").strip())
            products = [c.get("Description") for c in (source.get("ProductCategories") or [])
                        if c.get("Sells") and c.get("Description")]
            rows.append(make_row(
                "Toro", source.get("Name"), street, address.get("City"),
                address.get("Region"), address.get("Country"), address.get("PostalCode"),
                source.get("Latitude"), source.get("Longitude"),
                products=label_list(products)))
        return na_only(rows), len(records)
    return query


TYM_FETCHES = 6


def tym_rows() -> tuple[list[dict], dict]:
    # The feed returned 400, 700 and 715 records on different calls, so several calls
    # are made and the records are combined by their source ID.
    by_id: dict[str, dict] = {}
    fetch_counts = []
    for attempt in range(TYM_FETCHES):
        if attempt:
            time.sleep(2)
        try:
            data = http_json(TYM_URL, data="{}", json_body=True, timeout=120)
        except (RuntimeError, ValueError) as error:
            log(f"TYM: fetch {attempt + 1} failed: {error}")
            fetch_counts.append(0)
            continue
        batch = data.get("data", []) if isinstance(data, dict) else []
        fetch_counts.append(len(batch))
        for record in batch:
            by_id.setdefault(str(record.get("id")), record)
    records = list(by_id.values())
    rows, type_counts = [], {}
    for record in records:
        props = record.get("properties") or {}
        country = core.country_name(props.get("country"))
        if country not in NA_COUNTRIES:
            continue
        dealer_type = str(props.get("dealer_type") or "")
        type_counts[dealer_type] = type_counts.get(dealer_type, 0) + 1
        lat = lon = None
        location = str(props.get("google_maps_location") or "")
        match = re.match(r"\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)", location)
        if match:
            lat, lon = float(match.group(1)), float(match.group(2))
        category = props.get("dealer_category")
        if isinstance(category, list):
            category = "; ".join(map(str, category))
        rows.append(make_row(
            "TYM", props.get("company"), props.get("address"), props.get("city"),
            props.get("state"), country, props.get("zip"), lat, lon,
            products=str(category or "").replace(",", ";")))
    return rows, {"records_returned": len(records), "fetch_counts": fetch_counts,
                  "na_dealer_types": type_counts}


# --------------------------------------------------------------------------
# Final clean-up (applied to fresh collections and to saved CSVs)
# --------------------------------------------------------------------------
# Labels that are dealer tiers or undocumented locator codes, not products.
NON_PRODUCT_LABELS = {
    "TYM": {"platinum", "gold", "silver", "bronze"},
    "LS Tractor": {"blue diamond dealer"},
    "Polaris": {"kol", "pra", "trt", "cmv", "bru"},
}
PRODUCT_RENAMES = {
    "Polaris": {"slg": "Slingshot"},
    "Gravely": {"vehicle": "Utility Vehicles", "loader": "Compact Loaders"},
    "Ariens": {"vehicle": "Utility Vehicles", "loader": "Compact Loaders"},
}
CANADIAN_PROVINCES = {
    core.STATE_NAMES[code] for code in
    ("AB", "BC", "MB", "NB", "NL", "NS", "NT", "NU", "ON", "PE", "QC", "SK", "YT")}
STATE_WITH_POSTAL = re.compile(
    r"^\s*([A-Za-z]{2})\s+([A-Za-z]\d[A-Za-z]\s?\d[A-Za-z]\d|\d{5}(?:-\d{4})?)\s*$")


def finalize_rows(brand: str, rows: list[dict]) -> list[dict]:
    drop = NON_PRODUCT_LABELS.get(brand, set())
    renames = PRODUCT_RENAMES.get(brand, {})
    for row in rows:
        labels = []
        for label in str(row.get("Products") or "").split(";"):
            label = label.strip()
            if not label or label.casefold() in drop:
                continue
            labels.append(renames.get(label.casefold(), label))
        row["Products"] = core.normalized_products("; ".join(labels))
        if row.get("Country") == "United States" and row.get("State/Province") in CANADIAN_PROVINCES:
            row["Country"] = "Canada"  # locator mislabelled a Canadian dealer's country
        if row.get("Country") == "Canada" and row.get("State/Province") == "Qb":
            row["State/Province"] = "Quebec"
        match = STATE_WITH_POSTAL.match(str(row.get("State/Province") or ""))
        if match:
            row["State/Province"] = core.normalized_region(match.group(1), row["Country"])
            if not row.get("ZIP/Postal Code"):
                row["ZIP/Postal Code"] = match.group(2).upper()
    return rows


# --------------------------------------------------------------------------
# Brand configuration
# --------------------------------------------------------------------------
US_CA = {"United States", "Canada"}
ALL_REGIONS = tuple(REGIONS)
US_CA_REGIONS = ("us48", "alaska", "hawaii", "canada")

SWEEPS = {
    "Kioti": dict(query=kioti_query, cap=10, radius_miles=500, needs_postal=False,
                  countries=set(NA_COUNTRIES), regions=ALL_REGIONS),
    "LS Tractor": dict(query=ls_query, cap=25, radius_miles=500, needs_postal=False,
                       countries=set(NA_COUNTRIES), regions=ALL_REGIONS),
    "Bad Boy": dict(query=badboy_query, cap=None, radius_miles=270, needs_postal=False,
                    countries=set(NA_COUNTRIES), regions=ALL_REGIONS),
    "Polaris": dict(query=polaris_query, cap=200, radius_miles=300, needs_postal=False,
                    countries=set(NA_COUNTRIES), regions=ALL_REGIONS),
    "Ariens": dict(query=ariens_family_query("ariens", "Ariens"), cap=30, radius_miles=None,
                   needs_postal=True, countries=US_CA, regions=US_CA_REGIONS),
    "Gravely": dict(query=ariens_family_query("gravely", "Gravely"), cap=30,
                    radius_miles=None, needs_postal=True, countries=US_CA,
                    regions=US_CA_REGIONS),
}
BRANDS = ("Kioti", "TYM", "LS Tractor", "Toro", "Bad Boy", "Polaris", "Ariens", "Gravely")
CSV_NAMES = {brand: brand.lower().replace(" ", "_") + ".csv" for brand in BRANDS}


def collect_brand(brand: str, pool: SeedPool, output_dir: Path) -> dict:
    log(f"{brand}: starting")
    issues: list[dict] = []
    meta: dict = {}
    if brand == "TYM":
        rows, meta = tym_rows()
    elif brand == "Toro":
        rows, meta = [], {"product_searches": {}}
        for product in TORO_PRODUCT_SEARCHES:
            sweep = Sweep(f"Toro {product['productTypeName']}", toro_query_for(product), pool,
                          cap=TORO_CAP, radius_miles=500, needs_postal=True,
                          countries=US_CA, regions=US_CA_REGIONS)
            rows.extend(sweep.run())
            issues.extend(sweep.issues)
            meta["product_searches"][f"{product['categoryName']}: {product['productTypeName']}"] = sweep.stats
    else:
        sweep = Sweep(brand, pool=pool, **SWEEPS[brand])
        rows = sweep.run()
        issues = sweep.issues
        meta = dict(sweep.stats)
    rows = finalize_rows(brand, deduplicate(rows))
    geocode_missing_rows(rows, issues, delay_seconds=0.25)
    rows.sort(key=lambda r: (r["Country"], r["State/Province"], r["City"], r["Dealer Name"]))
    write_csv(output_dir / CSV_NAMES[brand], rows, MAIN_COLUMNS)
    write_csv(output_dir / (CSV_NAMES[brand][:-4] + "_issues.csv"), issues,
              ["manufacturer", "stage", "search_seed", "error"])
    meta["locations"] = len(rows)
    meta["countries"] = {c: sum(r["Country"] == c for r in rows)
                         for c in sorted({r["Country"] for r in rows})}
    meta["issues"] = len(issues)
    log(f"{brand}: done, {len(rows)} locations, meta {json.dumps(meta)}")
    return meta


# --------------------------------------------------------------------------
# Notes and workbook
# --------------------------------------------------------------------------
def _countries(meta: dict) -> str:
    return ", ".join(f"{k} {v}" for k, v in (meta.get("countries") or {}).items()) or "none"


def _sweep_text(stats: dict, cap_text: str) -> str:
    text = (f"{stats.get('calls', 0)} searches, {stats.get('capped_calls', 0)} hit the "
            f"{cap_text}, {stats.get('capped_not_subdivided', 0)} capped searches were at the "
            f"finest cell size, {stats.get('errors', 0)} searches failed")
    if stats.get("retried_failed_searches"):
        text += (f" ({stats['retried_failed_searches']} searches that failed on network "
                 "errors were rerun once from the same seed and their results merged)")
    return text


ADAPTIVE = ("Adaptive grid sweep over cells that contain an existing workbook dealer "
            "location; cells were split until each search covered its whole cell. ")
COUNTY_TEXT = (" The locator does not supply county; County is filled afterwards from the "
               "coordinates by fill_counties.py (see the County Method sheet).")
TAIL = " Results are not a guaranteed census." + COUNTY_TEXT


def build_notes(meta: dict) -> list[dict]:
    m = {brand: meta.get(brand, {}) for brand in BRANDS}
    tym_types = m["TYM"].get("na_dealer_types", {})
    toro_parts = "; ".join(f"{name}: {_sweep_text(stats, '30-result (3-page) limit')}"
                           for name, stats in m["Toro"].get("product_searches", {}).items())
    return [
        {"Manufacturer": "Kioti", "Locations": m["Kioti"].get("locations", 0),
         "Collection Status": "Geographic search collection",
         "Coverage / Limitation": (
             ADAPTIVE + "The locator returns the 10 nearest dealers per search; "
             + _sweep_text(m["Kioti"], "10-result limit") + " (the failures are HTTP 404 "
             "responses, which this locator returns when no dealer is within 500 miles; "
             "they occurred only at remote points in southern Mexico, the Arctic and the "
             "Aleutians). Countries: "
             + _countries(m["Kioti"]) + ". Products are the locator's product-line flags "
             "(tractors, zero-turn mowers, utility vehicles, compact loaders)." + TAIL),
         "Official Locator": KIOTI_PAGE},
        {"Manufacturer": "TYM", "Locations": m["TYM"].get("locations", 0),
         "Collection Status": "Collected",
         "Coverage / Limitation": (
             "findatymdealer.com was blocked by this network's web filter (HTTP 503, "
             "'high-risk' category), so it was not accessed. The full dealer list was taken "
             "from the dealer feed behind TYM's official Find a Dealer page "
             f"({TYM_OFFICIAL_PAGE}) and filtered to North America. The feed returned a "
             "different number of records on repeated calls, so "
             f"{len(m['TYM'].get('fetch_counts', [])) or 1} calls (record counts "
             f"{m['TYM'].get('fetch_counts', [])}) were combined by record ID, giving "
             f"{m['TYM'].get('records_returned', 0)} worldwide records. Dealer types "
             f"in the NA records: {json.dumps(tym_types)}. Countries: " + _countries(m["TYM"])
             + ". Coordinates come from the feed's map location field; rows without one were "
             "geocoded. The feed has no product categories, so Products is blank."
             + COUNTY_TEXT),
         "Official Locator": TYM_PAGE},
        {"Manufacturer": "LS Tractor", "Locations": m["LS Tractor"].get("locations", 0),
         "Collection Status": "Geographic search collection",
         "Coverage / Limitation": (
             ADAPTIVE + "The locator returns at most 25 dealers within 500 miles per search; "
             + _sweep_text(m["LS Tractor"], "25-result limit") + ". Countries: "
             + _countries(m["LS Tractor"]) + ". The locator does not list product "
             "categories, so Products is blank." + TAIL),
         "Official Locator": LS_PAGE},
        {"Manufacturer": "Toro", "Locations": m["Toro"].get("locations", 0),
         "Collection Status": "Geographic search collection",
         "Coverage / Limitation": (
             ADAPTIVE + "Two Buy / Authorized dealer searches were swept: Homeowner Lawn "
             "Mowers and Contractor Mowers (500-mile radius, 30 results per search across 3 "
             "pages). Dealers that only appear under other Toro categories (for example "
             "irrigation or golf) are not included. " + toro_parts + ". Most failed searches "
             "are seeds where the locator returned no result page (remote Nunavut and Alaska "
             "postal codes and one rural Ontario code)"
             + (f"; {m['Toro']['retried_failed_searches']} searches that failed on network "
                "errors were rerun once and their results merged"
                if m["Toro"].get("retried_failed_searches") else "")
             + ". Countries: "
             + _countries(m["Toro"]) + ". Products are the product categories the dealer "
             "record says it sells. Big-box retailers are excluded by the Authorized filter."
             + TAIL),
         "Official Locator": TORO_PAGE},
        {"Manufacturer": "Bad Boy", "Locations": m["Bad Boy"].get("locations", 0),
         "Collection Status": "Geographic search collection",
         "Coverage / Limitation": (
             "Grid sweep of the official locator, which returns every dealer within about "
             "275 miles of a search point (no count limit observed); "
             + _sweep_text(m["Bad Boy"], "limit") + ". Countries: " + _countries(m["Bad Boy"])
             + ". Products are the locator's dealer-type flags (mowers, tractors, implements, "
             "off-road UTV, and so on)." + TAIL),
         "Official Locator": BADBOY_PAGE},
        {"Manufacturer": "Polaris", "Locations": m["Polaris"].get("locations", 0),
         "Collection Status": "Geographic search collection",
         "Coverage / Limitation": (
             ADAPTIVE + "Searches used the RANGER product line (Polaris's utility "
             "side-by-side line) with sales dealers only, 300-mile radius, up to 200 results; "
             + _sweep_text(m["Polaris"], "200-result limit") + ". Dealers that sell only "
             "other Polaris lines (for example snowmobiles or Indian Motorcycle) are not "
             "included. Countries: " + _countries(m["Polaris"]) + ". Products list the "
             "Polaris product lines on the dealer record; undocumented line codes (KOL, PRA, "
             "TRT, CMV, BRU) are omitted." + TAIL),
         "Official Locator": POLARIS_PAGE},
        {"Manufacturer": "Ariens", "Locations": m["Ariens"].get("locations", 0),
         "Collection Status": "Geographic search collection",
         "Coverage / Limitation": (
             ADAPTIVE + "The locator accepts only postal codes and returns the 30 nearest "
             "locations, so each cell was searched from the nearest existing workbook postal "
             "code; " + _sweep_text(m["Ariens"], "30-result limit") + ". National retailers "
             "(Home Depot, Lowe's and similar) and distributors are excluded; independent "
             "dealers and service dealers are kept. Countries: " + _countries(m["Ariens"])
             + ". Products are the locator's product types (lawn, snow, electric, service)."
             + TAIL),
         "Official Locator": ARIENS_PAGE},
        {"Manufacturer": "Gravely", "Locations": m["Gravely"].get("locations", 0),
         "Collection Status": "Geographic search collection",
         "Coverage / Limitation": (
             ADAPTIVE + "The locator accepts only postal codes and returns the 30 nearest "
             "locations, so each cell was searched from the nearest existing workbook postal "
             "code; " + _sweep_text(m["Gravely"], "30-result limit") + ". Distributors and "
             "national retailers are excluded. Countries: " + _countries(m["Gravely"])
             + ". Products are the locator's product types (lawn, snow, electric, service)."
             + TAIL),
         "Official Locator": GRAVELY_PAGE},
    ]


def brand_meta_file(output_dir: Path, brand: str) -> Path:
    return output_dir / (CSV_NAMES[brand][:-4] + "_meta.json")


def load_meta(output_dir: Path) -> dict:
    meta = json.loads(META_FILE.read_text(encoding="utf-8")) if META_FILE.exists() else {}
    for brand in BRANDS:
        path = brand_meta_file(output_dir, brand)
        if path.exists():
            meta[brand] = json.loads(path.read_text(encoding="utf-8"))
    return meta


def update_workbook(workbook_path: Path, output_dir: Path) -> dict:
    check_not_locked(workbook_path)
    meta = load_meta(output_dir)
    META_FILE.write_text(json.dumps(meta, indent=2), encoding="utf-8")
    missing = [brand for brand in BRANDS if not (output_dir / CSV_NAMES[brand]).exists()]
    if missing:
        raise RuntimeError(f"Missing collected CSVs for: {missing}")
    additions = {brand: finalize_rows(brand, read_csv_rows(output_dir / CSV_NAMES[brand]))
                 for brand in BRANDS}
    saved, backup = save_workbook(workbook_path, additions, build_notes(meta),
                                  notes_sheet_name=NOTES_SHEET,
                                  backup_tag="ground_maintenance")
    if saved != workbook_path:
        saved.unlink(missing_ok=True)
        raise RuntimeError(f"Workbook was locked during save; fallback copy removed: {saved}")
    return {"workbook": str(saved), "backup": str(backup),
            "counts": {brand: len(rows) for brand, rows in additions.items()}}


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--workbook", type=Path, default=WORKBOOK)
    parser.add_argument("--output-dir", type=Path, default=OUTPUT_DIR)
    parser.add_argument("--brands", nargs="+", choices=BRANDS, default=list(BRANDS))
    parser.add_argument("--skip-workbook", action="store_true")
    parser.add_argument("--workbook-only", action="store_true")
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)

    if not args.workbook_only:
        pool = SeedPool(load_existing_rows(args.workbook))
        log(f"Seed pool: {len(pool.points)} existing North American locations")
        def run(brand):
            try:
                result = collect_brand(brand, pool, args.output_dir)
            except Exception as error:  # noqa: BLE001
                log(f"{brand}: FAILED {error!r}")
                return
            brand_meta_file(args.output_dir, brand).write_text(
                json.dumps(result, indent=2), encoding="utf-8")

        with ThreadPoolExecutor(max_workers=len(args.brands)) as pool_executor:
            list(pool_executor.map(run, args.brands))

    if not args.skip_workbook and set(args.brands) == set(BRANDS):
        result = update_workbook(args.workbook, args.output_dir)
        log("Workbook updated: " + json.dumps(result))


if __name__ == "__main__":
    sys.exit(main())
